"""无入口正常继续、先完成账号校验，且不误触发评论导出。"""
import asyncio
from pathlib import Path
import tempfile
import unittest
from unittest.mock import AsyncMock, Mock, patch

from review_research.download_sellersprite_reviews import download_one, NeedsUserAction
from review_research.prefetch_sellersprite_reviews import prefetch_one


class SingleEntryTests(unittest.TestCase):
    def test_missing_entry_returns_without_waiting_or_exporting(self):
        with tempfile.TemporaryDirectory() as directory:
            button=Mock(count=Mock(return_value=0))
            page=Mock(url='https://www.amazon.com/dp/B012345678')
            page.locator.return_value.get_by_text.return_value=button
            with patch('review_research.download_sellersprite_reviews.pending_amazon_access_page',return_value=None), patch(
                    'review_research.download_sellersprite_reviews.goto_amazon'), patch(
                    'review_research.download_sellersprite_reviews.check_product'):
                result=download_one(page,'B012345678',Path(directory),180)
            self.assertEqual('no_download_entry',result['status'])
            button.wait_for.assert_not_called()
            button.click.assert_not_called()
            page.screenshot.assert_not_called()

    def test_login_failure_cannot_be_written_as_no_reviews(self):
        with tempfile.TemporaryDirectory() as directory:
            page=Mock(url='https://www.amazon.com/dp/B012345678')
            with patch('review_research.download_sellersprite_reviews.pending_amazon_access_page',return_value=None), patch(
                    'review_research.download_sellersprite_reviews.goto_amazon'), patch(
                    'review_research.download_sellersprite_reviews.check_product',side_effect=NeedsUserAction('登录失败')):
                with self.assertRaises(NeedsUserAction):download_one(page,'B012345678',Path(directory),180)
            self.assertEqual([],list(Path(directory).iterdir()))


class PrefetchEntryTests(unittest.IsolatedAsyncioTestCase):
    async def test_missing_entries_continue_and_keep_collecting_product_facts(self):
        with tempfile.TemporaryDirectory() as directory:
            blocked,started=asyncio.Event(),asyncio.Event()
            router=Mock(register=AsyncMock())
            facts=AsyncMock(return_value={'status':'complete','main_image':{'status':'ok'}})
            prepared=Mock()
            for asin in ('B012345678','B087654321'):
                page=Mock(url=f'https://www.amazon.com/dp/{asin}',bring_to_front=AsyncMock(),
                          is_closed=Mock(return_value=False),close=AsyncMock())
                button=Mock(count=AsyncMock(return_value=0),wait_for=AsyncMock(),click=AsyncMock())
                panel=Mock(get_by_text=Mock(return_value=button))
                with patch('review_research.prefetch_sellersprite_reviews.check_product',AsyncMock(return_value=panel)):
                    result=await prefetch_one(Mock(pages=[]),router,asin,Path(directory),asyncio.Lock(),
                                              started,blocked,Mock(),page=page,page_owned=True,
                                              collect_facts=facts,on_prepared=prepared)
                self.assertEqual('no_download_entry',result['status'])
                button.wait_for.assert_not_awaited()
                button.click.assert_not_awaited()
                page.close.assert_awaited_once()
            self.assertFalse(blocked.is_set())
            self.assertTrue(started.is_set())
            self.assertEqual(2,facts.await_count)
            self.assertEqual(2,prepared.call_count)
            router.register.assert_not_awaited()


if __name__=='__main__':
    unittest.main()
