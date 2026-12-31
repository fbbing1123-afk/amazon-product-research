"""离线验证成品显示检查的结构、预览证据和真实调度接续。"""
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as SheetImage
from PIL import Image

from shared.cell_image_embedding import embed_final_images
from shared.display_check import inspect_report, crop_preview
from shared.research_workflow import new_run, Workflow, sha


def fake_render(report, folder, plan):
    """只在临时目录生成代用图，不访问桌面或 WPS。"""
    for part in plan['parts']:
        Image.new('RGB', (960, 440), '#266676').save(folder / (part['id']+'.png'))


def feedback(plan, passed=True):
    return {'check_id': plan['check_id'], 'sha256': plan['sha256'],
            'pages': {p['id']: {'status': 'pass' if passed else 'fail',
                                'note': '本地测试检查意见' if passed else '本地测试模拟图片遮挡'} for p in plan['parts']}}


class DisplayTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root/'source.xlsx'
        self.report = self.root/'embedded.xlsx'
        self.directory = self.root/'batch'
        self.out = self.root/'交付'
        photo = self.root/'pic.png'
        Image.new('RGB', (50, 50), 'blue').save(photo)
        book = Workbook()
        market = book.active
        market.title = '样品-市场调研'
        market['A3'] = 'B011111111'
        market['A14'] = '总结'
        market.merge_cells('A14:I14')
        market.add_image(SheetImage(str(photo)), 'B4')
        competitor = book.create_sheet('样品-竞品分析')
        competitor['A1'] = 'B022222222'
        competitor['H17'] = '说明'
        source = book.create_sheet('样品-数据源')
        source.append(['ASIN', '图片'])
        source.append(['B022222222', None])
        source.add_image(SheetImage(str(photo)), 'B2')
        book.save(self.source)
        book.close()
        self.manifest = embed_final_images(self.source, self.report)

    def flow(self):
        flow = new_run(self.source, self.directory, 'keywords')
        flow.state['delivery_dir'] = str(self.out)
        gate = patch('shared.quality_gates.validate_keyword_research')
        gate.start()
        self.addCleanup(gate.stop)
        flow.accept('keyword_research', {'workbook': str(self.source)})
        return flow

    def test_dynamic_ranges_do_not_render_source(self):
        for scope, ids in [('full', ['market', 'competitor']), ('market', ['market']),
                           ('reviews', ['competitor']), ('competitor', ['competitor']), ('keywords', ['market'])]:
            plan = inspect_report(self.report, self.source, scope, self.manifest)
            self.assertEqual([p['id'] for p in plan['parts']], ids)
            self.assertEqual(plan['sheets']['样品-数据源']['images'], 1)
            if scope == 'full':
                self.assertEqual([p['area'] for p in plan['parts']], ['A1:I14', 'A1:H17'])

    def test_changed_input_style_or_layout_is_rejected(self):
        book = load_workbook(self.source)
        book.active.row_dimensions[3].height = 55
        book.save(self.source)
        book.close()
        with self.assertRaises(ValueError):
            inspect_report(self.report, self.source, 'full', self.manifest)

    def test_input_image_hash_mismatch(self):
        self.manifest['images'][0]['sha256'] = '错误'
        with self.assertRaisesRegex(ValueError, '原图'):
            inspect_report(self.report, self.source, 'full', self.manifest)

    def test_blank_or_tiny_previews_are_rejected(self):
        path = self.root/'blank.png'
        for size, color in [((900, 400), 'white'), ((60, 100), 'black')]:
            Image.new('RGB', size, color).save(path)
            with self.assertRaisesRegex(ValueError, '缩放'):
                crop_preview(path)

    @patch('shared.display_check.render', side_effect=fake_render)
    def test_wait_resume_and_deliver_without_repeating_render(self, render):
        flow = self.flow()
        self.assertEqual(2, flow.drive())
        plan = flow.state['display_check']
        self.assertEqual(2, Workflow(self.directory).drive())
        self.assertFalse(self.out.exists())
        task = json.loads((self.directory/'next-task.json').read_text(encoding='utf-8'))
        self.assertEqual(task['stage'], 'display_check')
        self.assertEqual(0, Workflow(self.directory).drive(display_review=feedback(plan)))
        self.assertEqual(0, Workflow(self.directory).drive())
        self.assertEqual(render.call_count, 1)
        flow = Workflow(self.directory)
        self.assertEqual(sha(flow.state['current_workbook']), sha(flow.state['delivery']['workbook']))
        self.assertTrue(all(flow.timer.load()['steps']['display.'+key]['status']=='succeeded'
                            for key in ('structure', 'render', 'review')))
        flow.reset('final', '重验')
        self.assertNotIn('display_check', flow.state)
        self.assertNotIn('display.review', flow.timer.load()['steps'])

    @patch('shared.display_check.render', side_effect=fake_render)
    def test_wrong_batch_or_missing_page_or_replaced_image(self, render):
        flow = self.flow()
        self.assertEqual(2, flow.drive())
        plan = flow.state['display_check']
        for update in ({'pages': {}}, {'sha256': '错误'}, {'check_id': '过期'}):
            with self.assertRaises(ValueError):
                flow.drive(display_review={**feedback(plan), **update})
        Path(plan['parts'][0]['path']).write_bytes(b'changed')
        with self.assertRaisesRegex(ValueError, '预览图'):
            flow.drive(display_review=feedback(plan))
        self.assertFalse(self.out.exists())

    @patch('shared.display_check.render', side_effect=fake_render)
    def test_failed_visual_check_blocks_until_new_check(self, render):
        flow = self.flow()
        self.assertEqual(2, flow.drive())
        review = feedback(flow.state['display_check'], False)
        self.assertEqual(1, flow.drive(display_review=review))
        self.assertEqual(1, flow.drive())
        self.assertFalse(self.out.exists())
        self.assertEqual(2, flow.drive(retry=True))
        self.assertNotEqual(review['check_id'], flow.state['display_check']['check_id'])
        self.assertEqual(len(flow.state['stages']['final']['attempts']), 1)

    def test_failed_render_retries_no_business_steps(self):
        flow = self.flow()
        with patch('shared.display_check.render', side_effect=OSError('模拟没有独立实例')):
            self.assertEqual(1, flow.drive())
        self.assertEqual(flow.state['status'], 'display_failed')
        self.assertFalse(self.out.exists())
        with patch('shared.display_check.render', side_effect=fake_render):
            self.assertEqual(2, Workflow(self.directory).drive(retry=True))
        self.assertEqual(len(Workflow(self.directory).state['stages']['final']['attempts']), 1)
