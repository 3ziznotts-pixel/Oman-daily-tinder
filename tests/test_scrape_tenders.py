import unittest
from io import BytesIO
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch
from urllib.parse import parse_qs

from openpyxl import load_workbook

from scrape_tenders import (
    TELEGRAM_MESSAGE_LIMIT,
    _fetch_page_tenders,
    export_tenders_to_excel,
    main,
    merge_tenders,
    notify_new_tenders,
    parse_detail_html,
    parse_tenders,
)


class ParseTendersTests(unittest.TestCase):
    def test_extracts_tender_fields_and_hidden_description(self):
        html = """
        <table>
          <thead><tr>
            <th>رقم التسلسل</th><th>رقم المناقصة</th><th>إسم المناقصة</th>
            <th>الجهة/الوحدة الحكومية</th><th>[ الدرجة]فئة المشتريات</th>
            <th>نوع المناقصه[نوع الشركة]</th><th>التاريخ</th>
            <th>رسوم المناقصة</th><th>الضمان البنكي(%/value)</th><th>إجراء</th>
          </tr></thead>
          <tbody><tr>
            <td>1.</td><td>2026/123/و</td><td>عنوان المناقصة</td>
            <td>وزارة الصحة</td><td>التوريدات</td><td>عامة</td>
            <td>Sales EndDate:28-12-2026-Bid Closing Date:14-01-2027</td>
            <td>25</td><td>N/A</td>
            <td><a onclick="javascript:getNit('102537')">عرض</a></td>
            <input name="tendDesc1" value="وصف كامل">
          </tr></tbody>
        </table>
        """

        tenders = parse_tenders(html)

        self.assertEqual(len(tenders), 1)
        self.assertEqual(tenders[0]["tender_number"], "2026/123/و")
        self.assertEqual(tenders[0]["description"], "وصف كامل")
        self.assertEqual(tenders[0]["tender_txn_id"], "102537")
        self.assertEqual(tenders[0]["sales_end_date"], "28-12-2026")
        self.assertEqual(tenders[0]["bid_closing_date"], "14-01-2027")

    def test_retries_a_page_with_a_malformed_tender_row(self):
        valid_html = """
        <table><thead><tr>
          <th>رقم التسلسل</th><th>رقم المناقصة</th><th>إسم المناقصة</th>
          <th>الجهة/الوحدة الحكومية</th><th>فئة المشتريات</th>
          <th>نوع المناقصه</th><th>التاريخ</th><th>رسوم المناقصة</th>
          <th>الضمان البنكي</th>
        </tr></thead><tbody><tr>
          <td>1.</td><td>2026/123/و</td><td>عنوان المناقصة</td><td>وزارة الصحة</td>
          <td>التوريدات</td><td>عامة</td><td>Sales EndDate:28-12-2026</td>
          <td>25</td><td>N/A</td>
        </tr></tbody></table>
        """
        malformed_html = valid_html.replace("2026/123/و", "")
        page = Mock()
        page.evaluate.side_effect = [
            {"status": 200, "html": malformed_html},
            {"status": 200, "html": valid_html},
        ]

        with patch("scrape_tenders.time.sleep"):
            tenders = _fetch_page_tenders(page, 21)

        self.assertEqual(tenders[0]["tender_number"], "2026/123/و")
        self.assertEqual(page.evaluate.call_count, 2)


class TenderDetailTests(unittest.TestCase):
    def test_extracts_detail_fields_from_label_value_tables(self):
        html = """
        <html><body>
          <table>
            <tr><td>Entity Name</td><td>Ministry of Health</td></tr>
            <tr><td>Tender No</td><td>2026/123/و</td></tr>
            <tr><td>Tender Title</td><td>Medical supplies</td></tr>
            <tr><td>Procurement Category</td><td>Supplies</td></tr>
            <tr><td>Procurement Sub Category</td><td>Medical equipment</td></tr>
            <tr><td>Bid Submission Closing Date</td><td>14-01-2027</td></tr>
          </table>
          <p>Pre-Bid Clarification End: 10-01-2027</p>
        </body></html>
        """

        details = parse_detail_html(html, "https://example.test/tender")

        self.assertEqual(details["entity_name"], "Ministry of Health")
        self.assertEqual(details["tender_no"], "2026/123/و")
        self.assertEqual(details["procurement_sub_category"], "Medical equipment")
        self.assertEqual(
            details["deadlines"]["bid_submission_closing"],
            "14-01-2027",
        )
        self.assertEqual(
            details["deadlines"]["prebid_clarification_end"],
            "10-01-2027",
        )

    def test_exports_excel_for_new_tenders_only(self):
        tender = {
            "tender_number": "2026/123/و",
            "tender_no": "2026/123/و",
            "title": "=HYPERLINK(\"https://example.test\")",
            "entity": "Ministry of Health",
            "procurement_category": "Supplies",
            "procurement_sub_category": "Medical equipment",
            "deadlines": {"bid_submission_closing": "14-01-2027"},
            "detail_url": "https://example.test/tender",
            "scraped_at": "2026-12-07T06:00:00+00:00",
        }
        with TemporaryDirectory() as output_dir:
            path = export_tenders_to_excel([tender], output_dir, "2026-12-07")
            workbook = load_workbook(path, data_only=False)
            worksheet = workbook["New Tenders"]

            self.assertEqual(path.name, "tenders_2026-12-07.xlsx")
            self.assertEqual(worksheet.max_row, 2)
            self.assertEqual(
                worksheet["C2"].value,
                "'=HYPERLINK(\"https://example.test\")",
            )
            self.assertIsNone(export_tenders_to_excel([], output_dir, "2026-12-07"))


class MergeTendersTests(unittest.TestCase):
    def test_preserves_first_seen_and_adds_only_new_tenders(self):
        previous = [
            {
                "tender_number": "2026/123/و",
                "title": "Old title",
                "first_seen": "2026-01-01",
            }
        ]
        current = [
            {"tender_number": "2026/123/و", "title": "Updated title"},
            {"tender_number": "2026/456/و", "title": "New tender"},
        ]

        records, new_tenders = merge_tenders(previous, current, "2026-01-02")
        records_by_number = {record["tender_number"]: record for record in records}

        self.assertEqual(len(new_tenders), 1)
        self.assertEqual(new_tenders[0]["tender_number"], "2026/456/و")
        self.assertEqual(records_by_number["2026/123/و"]["first_seen"], "2026-01-01")
        self.assertEqual(records_by_number["2026/123/و"]["title"], "Updated title")
        self.assertEqual(records_by_number["2026/456/و"]["first_seen"], "2026-01-02")


class TelegramNotificationTests(unittest.TestCase):
    def test_sends_new_tenders_in_api_messages_within_telegram_limit(self):
        tenders = [
            {
                "tender_number": f"2026/{index}/و",
                "title": "عنوان" * 250,
                "entity": "وزارة الصحة",
                "bid_closing_date": "14-01-2027",
            }
            for index in range(8)
        ]
        with patch(
            "scrape_tenders.urlopen",
            side_effect=lambda *args, **kwargs: BytesIO(b'{"ok":true}'),
        ) as open_url, patch("scrape_tenders.time.sleep"):
            notify_new_tenders(tenders, "test-token", "test-chat")

        self.assertGreater(open_url.call_count, 1)
        for call in open_url.call_args_list:
            request = call.args[0]
            self.assertTrue(request.full_url.endswith("/sendMessage"))
            message = parse_qs(request.data.decode("utf-8"))["text"][0]
            self.assertLessEqual(len(message), TELEGRAM_MESSAGE_LIMIT)
        messages = [
            parse_qs(call.args[0].data.decode("utf-8"))["text"][0]
            for call in open_url.call_args_list
        ]
        for index in range(8):
            self.assertTrue(any(f"2026/{index}/و" in message for message in messages))

    def test_skips_notification_when_optional_credentials_are_missing(self):
        with patch.dict("os.environ", {}, clear=True), patch(
            "scrape_tenders.urlopen"
        ) as open_url:
            notify_new_tenders(
                [
                    {
                        "tender_number": "2026/123/و",
                        "title": "عنوان",
                        "entity": "وزارة",
                    }
                ]
            )

        open_url.assert_not_called()

    def test_requires_both_telegram_credentials_if_partially_configured(self):
        with patch.dict("os.environ", {"TELEGRAM_BOT_TOKEN": "test-token"}, clear=True):
            with self.assertRaisesRegex(ValueError, "Both TELEGRAM_BOT_TOKEN"):
                notify_new_tenders(
                    [{"tender_number": "2026/123/و", "title": "عنوان", "entity": "وزارة"}]
                )

    def test_does_not_save_history_if_notification_fails(self):
        with patch(
            "scrape_tenders.fetch_tenders",
            return_value=(
                [{"tender_number": "2026/123/و", "title": "عنوان"}],
                1,
            ),
        ), patch("scrape_tenders.load_seen_tenders", return_value=[]), patch(
            "scrape_tenders.notify_new_tenders",
            side_effect=ValueError("Telegram configuration is incomplete"),
        ), patch("scrape_tenders.export_tenders_to_excel", return_value=None), patch(
            "scrape_tenders.save_seen_tenders"
        ) as save:
            with self.assertRaisesRegex(ValueError, "configuration is incomplete"):
                main()

        save.assert_not_called()


if __name__ == "__main__":
    unittest.main()
