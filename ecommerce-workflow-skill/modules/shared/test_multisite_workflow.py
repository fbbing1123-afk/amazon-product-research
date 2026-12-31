"""验证多站点从配置、调度、数据源到竞品和评论的传递，不访问真实网站。"""
from pathlib import Path
import tempfile
import unittest
import sys
import json
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook
from zipfile import ZipFile

from shared.marketplaces import MARKETPLACES, SITE_RULES, get_marketplace, parse_market_number, parse_amazon_rating, parse_amazon_review_count, amazon_postal_code_matches, ensure_amazon_postal_code
from shared.product_identity import product_url, product_asin, resolve_product_site
from shared.asin_collection_links import build_collection_url, normalize_site
from shared.research_workflow import new_run
from shared.excel_inspect import find_source_sheet
from competitor_analysis.collect_basic_facts import parse_plugin_panel, normalize_value, read_page_selling_points
from competitor_analysis import collect_basic_facts
from competitor_analysis.prefetch_basics import source_candidates
from competitor_analysis.populate_basics import fill_basic_fact_rows
from market_analysis.excel_market_report import infer_currency_symbol, compute_metrics
from product_research.scripts.populate_market_summary import normalize_source_currency, METRICS, refresh_summary
from product_research.scripts.fill_custom_template import build_leaf_category_url
from review_research.download_sellersprite_reviews import read_export
from keyword_trends.sellersprite_playwright_runner import extract_count_from_amazon_text

ASIN = 'B012345678'


class MultisiteWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)

    def workbook(self, site, price=1299):
        book = Workbook()
        self.addCleanup(book.close)
        market = book.active
        market.title = '测试-市场调研'
        market['A3'] = ASIN
        comparison = book.create_sheet('测试-竞品分析')
        comparison['A1'] = '4. 竞品分析-US：' + ASIN
        for row, value in enumerate(('详情页链接', '月销量', '价格($)', '上架时间'), 2):
            comparison.cell(row, 1, value)
        comparison['C2'] = product_url(ASIN, site)
        source = book.create_sheet('测试-数据源')
        symbol = get_marketplace(site).currency_symbol
        source.append(['ASIN', '商品详情页链接', f'价格({symbol})', f'月销售额({symbol})', '月销量', '上架时间', '产品卖点', '品牌'])
        source.append([ASIN, product_url(ASIN, site), price, 12990, 10, '2026-01-01', '本批原文卖点', '品牌A'])
        path = self.root / f'{site}.xlsx'
        book.save(path)
        return book, path

    def test_all_twelve_sites_share_aliases_and_domains(self):
        self.assertEqual(set(MARKETPLACES), {'US', 'JP', 'UK', 'DE', 'FR', 'IT', 'ES', 'CA', 'IN', 'MX', 'BR', 'AU'})
        for code, item in SITE_RULES.items():
            with self.subTest(site=code):
                for alias in (code.lower(), item['label'] + '站', item['domain'], *item['aliases']):
                    self.assertEqual(get_marketplace(alias).code, code)
                    self.assertEqual(normalize_site(alias), code)
                self.assertEqual(product_asin(product_url(ASIN, code)), ASIN)
                self.assertIn(item['domain'], build_collection_url([ASIN], code))

    def test_each_site_starts_and_passes_site_and_postal_to_both_review_recipes(self):
        for code in MARKETPLACES:
            with self.subTest(site=code):
                book, source = self.workbook(code)
                before = source.read_bytes()
                flow = new_run(source, self.root / f'run-{code}', 'competitor')
                self.assertEqual(flow.state['context']['site'], code)
                self.assertEqual(flow.state['postal_code'], get_marketplace(code).postal_code)
                for prefetch in (False, True):
                    if prefetch:
                        flow.state['stages']['category_layout'] = {}
                    recipe = flow.defaults('review_download', self.root / 'attempt')
                    argv = recipe['commands'][0]['argv']
                    self.assertEqual(argv[argv.index('--site') + 1], code)
                    self.assertEqual(argv[argv.index('--postal-code') + 1], get_marketplace(code).postal_code)
                self.assertEqual(source.read_bytes(), before)

    def test_source_to_competitor_and_market_keeps_each_currency(self):
        for code in MARKETPLACES:
            with self.subTest(site=code):
                book, source = self.workbook(code)
                candidates = source_candidates(source, [ASIN], code)
                self.assertEqual(candidates[ASIN]['price'][0]['value'], 1299)
                record = {'ASIN': ASIN, '商品详情页链接': product_url(ASIN, code), '月销量': 10, '上架时间': '2026-01-01', f'价格({get_marketplace(code).currency_symbol})': 1299}
                fill_basic_fact_rows(book['测试-竞品分析'], 3, record)
                self.assertEqual(book['测试-竞品分析']['A4'].value, f'价格({get_marketplace(code).currency_symbol})')
                self.assertEqual(book['测试-竞品分析']['C4'].value, 1299)
                rows, site = normalize_source_currency(book, [record])
                self.assertEqual(site, code)
                self.assertEqual(infer_currency_symbol(rows), get_marketplace(code).currency_symbol)
                self.assertEqual(compute_metrics(rows)['avg_price'], 1299)

    def test_source_only_cli_for_each_site_never_connects_browser(self):
        for code in MARKETPLACES:
            with self.subTest(site=code):
                _, source = self.workbook(code)
                output = self.root / f'{code}-facts.json'
                argv = ['collect_basic_facts', ASIN, '--workbook', str(source), '--output', str(output), '--source-only', '--fields', 'monthly_sales', 'price', 'listed_at']
                with patch.object(sys, 'argv', argv), patch.object(collect_basic_facts, 'get_cdp_url', side_effect=AssertionError('离线入口不应读取浏览器配置')), \
                     patch.object(collect_basic_facts, 'assert_project_browser', side_effect=AssertionError('离线入口不应连接浏览器')), patch('builtins.print'):
                    self.assertEqual(collect_basic_facts.main(), 0)
                payload = json.loads(output.read_text(encoding='utf-8'))
                self.assertEqual((payload['site'], payload['currency']), (code, get_marketplace(code).currency_code))

    def test_conflicting_currency_columns_are_not_silently_merged(self):
        book, _ = self.workbook('JP')
        with self.assertRaisesRegex(ValueError, '币种不唯一'):
            normalize_source_currency(book, [{'ASIN':ASIN, '价格($)':10, '价格(¥)':1299}])

    def test_explicit_japanese_site_with_unlabelled_prices(self):
        book, _ = self.workbook('JP')
        rows, site = normalize_source_currency(book, [{'ASIN':ASIN, '价格':'￥12,990'}], site='日本站')
        self.assertEqual(site, 'JP')
        self.assertEqual(rows[0]['价格(¥)'], 12990)

    def test_market_xml_currency_labels_preserve_other_zip_parts(self):
        book = Workbook()
        sheet = book.active
        sheet.title = '市场调研'
        for index, label in enumerate(METRICS):
            sheet.cell(14 + index // 3, 1 + index % 3 * 2, label)
        source = book.create_sheet('数据源')
        source.append(['ASIN', '月销量', '价格($)', '月销售额($)'])
        source.append([ASIN, 10, 12990, 129900])
        source_file, output = self.root/'old.xlsx', self.root/'new.xlsx'
        book.save(source_file)
        book.close()
        refresh_summary(source_file, output, self.root/'metrics', site='JP')
        checked = load_workbook(output)
        try:
            self.assertEqual(checked['市场调研']['C14'].value, '平均价格(¥)')
            self.assertEqual(checked['市场调研']['D14'].value, 12990)
        finally:
            checked.close()
        with ZipFile(source_file) as old, ZipFile(output) as new:
            self.assertEqual({n for n in old.namelist() if old.read(n) != new.read(n)}, {'xl/styles.xml', 'xl/worksheets/sheet1.xml'})

    def test_localized_prices_and_plugin_values(self):
        examples = {'US': ('$1,299.95',1299.95), 'JP': ('￥12,990',12990), 'UK': ('£19.99',19.99), 'DE': ('1.299,95 €',1299.95),
                    'FR': ('1\u202f299,95 €',1299.95), 'IT': ('€1.299,95',1299.95), 'ES': ('19,95 €',19.95),
                    'CA': ('CA$19.99',19.99), 'IN': ('₹1,29,999.00',129999), 'MX': ('MX$1,299.95',1299.95),
                    'BR': ('R$1.299,95',1299.95), 'AU': ('A$19.99',19.99)}
        for code, (price, expected) in examples.items():
            with self.subTest(site=code):
                self.assertEqual(parse_market_number(price, code), expected)
                panel = f'ASIN: {ASIN}\n近30天销量(父体): 1,299\n价格: {price}\n上架时间: 2026-01-01'
                fields = parse_plugin_panel(panel, ASIN, product_url(ASIN, code), site=code)['fields']
                self.assertEqual(fields['price']['value'], expected)
                self.assertEqual(fields['monthly_sales']['value'], 1299)
        for missing in ('--', 'N/A', '600+', '19-29', float('inf'), True):
            self.assertIsNone(normalize_value('price', missing))

    def test_japanese_review_keeps_all_original_countries_and_rejects_wrong_batch(self):
        path = self.root / f'{ASIN}-JP-Reviews-20261231.xlsx'
        book = Workbook()
        sheet = book.active
        sheet.title = f'{ASIN}-Reviews(2)'
        sheet.append(['ASIN', '标题', '内容', 'VP评论', 'Vine Voice评论', '星级', '评论链接', '评论时间', '赞同数'])
        for index, domain in enumerate(('amazon.co.jp', 'amazon.com'), 1):
            sheet.append([ASIN, '日本語タイトル', '使いやすいです', 'Y', '', 5, f'https://www.{domain}/gp/customer-reviews/R{index}', '2026-12-01', index])
        book.save(path)
        book.close()
        result = read_export(path, ASIN)
        self.assertEqual(result['site'], 'JP')
        self.assertEqual(result['review_count'], 2)
        self.assertEqual(result['reviews'][0]['body'], '使いやすいです')
        with self.assertRaisesRegex(ValueError, '站点'):
            read_export(path, ASIN, site='US')

    def test_mixed_input_sites_and_page_redirects_rejected(self):
        with self.assertRaises(ValueError):
            resolve_product_site([product_url(ASIN,'JP')], 'US')
        with self.assertRaises(ValueError):
            resolve_product_site([product_url(ASIN,'JP'), product_url(ASIN,'UK')])
        with self.assertRaises(ValueError):
            parse_plugin_panel(f'ASIN: {ASIN}', ASIN, product_url(ASIN,'US'), site='JP')
        self.assertEqual(resolve_product_site([product_url(ASIN,'JP')]), 'JP')

    def test_native_rating_and_review_counts(self):
        for text in ('4.5 out of 5 stars', '5つ星のうち4.5', '4,5 von 5 Sternen',
                     '4,5 sur 5 étoiles', '4,5 su 5 stelle', '4,5 de 5 estrellas', '4,5 de 5 estrelas'):
            with self.subTest(text=text):
                self.assertEqual(parse_amazon_rating(text), 4.5)
        for text in ('1,234 ratings', '1,234個の評価', '1.234 Sternebewertungen',
                     '1 234 évaluations', '1.234 valutazioni', '1,234 calificaciones', '1.234 avaliações', '(1,234)'):
            with self.subTest(text=text):
                self.assertEqual(parse_amazon_review_count(text), 1234)
        self.assertEqual(parse_amazon_review_count('1,23,456 ratings'), 123456)
        self.assertEqual(parse_amazon_review_count('0 ratings'), 0)
        self.assertEqual(parse_amazon_rating('0 out of 5 stars'), 0)
        for missing in ('', '123+', '1.2K ratings', '1-10 of 123', '12,34 ratings'):
            self.assertIsNone(parse_amazon_review_count(missing))
        self.assertIsNone(parse_amazon_rating('5つ星のうち5.5'))
        self.assertIsNone(parse_amazon_rating('10 out of 5 stars'))

    def test_native_search_counts(self):
        for text, count in [('検索結果 10,000 以上 のうち 1-48件',10000), ('検索結果 123件',123),
                            ('1-48 sur plus de 50 000 résultats pour chats',50000), ('1-48 di oltre 10.000 risultati per gatti',10000),
                            ('1-48 de más de 20.000 resultados para gatos',20000), ('1-48 de mais de 5.000 resultados para gatos',5000)]:
            with self.subTest(text=text):
                result = extract_count_from_amazon_text(text)
                self.assertEqual(result.get('count'), count)
        self.assertTrue(extract_count_from_amazon_text('検索結果 10,000 以上 のうち 1-48件')['isApproximate'])

    def test_japanese_bullets_do_not_need_english_heading(self):
        page = Mock(url=product_url(ASIN, 'JP'))
        root = page.locator.return_value
        root.count.return_value = 1
        root.is_visible.return_value = True
        root.inner_text.return_value = 'この商品について\n使いやすい'
        root.locator.return_value.all_inner_texts.return_value = ['使いやすい', '洗浄可能']
        page.get_by_role.return_value.count.return_value = 0
        self.assertEqual(read_page_selling_points(page, ASIN)['value'], '使いやすい\n洗浄可能')

    def test_japanese_split_postal_and_fullwidth_header(self):
        self.assertTrue(amazon_postal_code_matches('お届け先 １００－０００１', '100-0001'))
        first, second, entry, apply = Mock(), Mock(), Mock(), Mock()
        def selected(page, selector, **kwargs):
            if selector == '#GLUXZipUpdateInput_0': return first
            if selector == '#GLUXZipUpdateInput_1': return second
            if selector == '#nav-global-location-popover-link': return entry
            if selector == '#GLUXZipUpdate input.a-button-input, #GLUXZipUpdate button': return apply
            return None
        with patch('shared.marketplaces._first_visible_locator', side_effect=selected), patch('shared.marketplaces._first_visible_locator_matching',return_value=None), patch('shared.marketplaces.amazon_location_text',return_value='東京都'), \
             patch('shared.marketplaces._amazon_success_text',return_value=''), patch('shared.marketplaces._amazon_confirmation_button',return_value=None), \
             patch('shared.marketplaces._wait_for_amazon_postal_state',return_value=('header','100-0001')):
            result = ensure_amazon_postal_code(Mock(), '100-0001')
        self.assertEqual(result['status'], 'success')
        first.fill.assert_called_once_with('100', timeout=10000)
        second.fill.assert_called_once_with('0001', timeout=10000)

    def test_category_node_keeps_input_marketplace(self):
        self.assertEqual(build_leaf_category_url(None,'https://www.amazon.co.jp/b?node=123','Home & Kitchen'), 'https://www.amazon.co.jp/gp/bestsellers/123')

    def test_export_named_sheet_recognized_for_every_site(self):
        for code in MARKETPLACES:
            book = Workbook()
            book.active.title = code
            self.assertIs(find_source_sheet(book), book.active)
            book.close()


if __name__ == '__main__':
    unittest.main()
