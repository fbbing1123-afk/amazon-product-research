"""核验评论下载只按真实进展更新时间，不把重复心跳或其它下载算作进展。"""
from pathlib import Path
import unittest
from unittest.mock import Mock, patch

from review_research.download_sellersprite_reviews import (
    NamedDownload, check_review_export_failure, review_progress_text, NeedsUserAction,
)


class ExportProgressTests(unittest.TestCase):
    def test_progress_supports_unicode_ellipsis_and_phase_changes(self):
        for text, expected in [('下载中… 12％','下载中 12%'),('翻译中\n...\n40%','翻译中 40%'),
                               ('收集中 8%','收集中 8%'),('采集中⋯30%','采集中 30%'),('月销量占比30%','')]:
            self.assertEqual(review_progress_text(text),expected)

    def test_explicit_failure_is_distinct_from_missing_translation_or_no_reviews(self):
        check_review_export_failure('正在下载，翻译失败，可读取原文')
        with self.assertRaises(RuntimeError):
            check_review_export_failure('评论收集失败，请稍后再试')
        with self.assertRaises(NeedsUserAction):
            check_review_export_failure('评论收集失败，需要登录 Amazon')

    def test_only_matching_new_bytes_or_state_advance_activity(self):
        tracker = NamedDownload(Mock(),Path('.'))
        tracker.diagnostics = Mock()
        tracker.frame_id = 'current'
        with patch('review_research.download_sellersprite_reviews.time.monotonic',return_value=10) as clock:
            tracker.on_begin({'frameId':'current','guid':'one','suggestedFilename':'reviews.xlsx'})
            clock.return_value = 20
            tracker.on_progress({'guid':'one','state':'inProgress','receivedBytes':100})
            self.assertEqual(tracker.last_progress_at,20)
            clock.return_value = 30
            tracker.on_progress({'guid':'one','state':'inProgress','receivedBytes':100})
            tracker.on_progress({'guid':'foreign','state':'completed','receivedBytes':1000})
            self.assertEqual(tracker.last_progress_at,20)
            self.assertEqual(tracker.received_bytes,100)
            tracker.on_progress({'guid':'one','state':'inProgress','receivedBytes':120})
            self.assertEqual(tracker.last_progress_at,30)


if __name__ == '__main__':
    unittest.main()
