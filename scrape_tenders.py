import json
import os
import re
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import sync_playwright


LISTING_URL = (
    "https://etendering.tenderboard.gov.om/product/publicDash"
    "?viewFlag=NewTenders&switchLangFlag=1"
)
PAGE_URL = "https://etendering.tenderboard.gov.om/product/publicDash?viewFlag=NewTenders"
SEEN_TENDERS_FILE = Path(__file__).with_name("seen_tenders.json")
REQUEST_TIMEOUT_MS = 30_000
TELEGRAM_TIMEOUT_SECONDS = 15
TELEGRAM_MESSAGE_LIMIT = 4_000
DATE_PATTERN = re.compile(r"\b(\d{2}-\d{2}-\d{4})\b")
TRANSACTION_ID_PATTERN = re.compile(r"\bgetNit\s*\(\s*['\"]([^'\"]+)['\"]")
EXCEL_HEADERS = (
    "Tender ID",
    "Tender No",
    "Tender Title",
    "Entity Name",
    "Procurement Category",
    "Procurement Sub Category",
    "Document Sales End",
    "Pre-Bid Clarification End",
    "Bid Submission Closing",
    "Priced Bid Opening",
    "Detail URL",
    "Scraped At",
)
DEADLINE_FIELDS = {
    "document_sales_end": (
        "Tender Document Sales End Date",
        "Document Sales End Date",
        "تاريخ انتهاء بيع مستندات المناقصة",
    ),
    "prebid_clarification_end": (
        "PreBid Clarification End",
        "Pre-Bid Clarification End",
        "Clarification End Date",
        "تاريخ انتهاء الاستفسارات",
    ),
    "bid_submission_closing": (
        "Bid Submission Closing",
        "Bid Submission Closing Date",
        "Submission Closing Date",
        "تاريخ إغلاق تقديم العطاءات",
    ),
    "priced_bid_opening": (
        "Priced Bid Opening",
        "Priced Bid Opening Date",
        "Bid Opening Date",
        "تاريخ فتح العطاءات",
    ),
}


def _cell_text(cell):
    return " ".join(cell.get_text(" ", strip=True).split())


def _column_index(headers, label):
    return next(
        (index for index, header in enumerate(headers) if label in header),
        None,
    )


def _tender_table(soup):
    required_headers = (
        "رقم المناقصة",
        "إسم المناقصة",
        "الجهة/الوحدة الحكومية",
        "فئة المشتريات",
        "نوع المناقصه",
        "التاريخ",
        "رسوم المناقصة",
        "الضمان البنكي",
    )
    for table in soup.find_all("table"):
        header_row = table.find("thead")
        if header_row is None:
            continue
        headers = [_cell_text(header) for header in header_row.find_all("th")]
        if all(_column_index(headers, label) is not None for label in required_headers):
            return table, headers
    raise ValueError("Could not find the Tender Board listing table in the response")


def parse_tenders(html):
    soup = BeautifulSoup(html, "html.parser")
    table, headers = _tender_table(soup)
    indexes = {
        "tender_number": _column_index(headers, "رقم المناقصة"),
        "title": _column_index(headers, "إسم المناقصة"),
        "entity": _column_index(headers, "الجهة/الوحدة الحكومية"),
        "procurement_category": _column_index(headers, "فئة المشتريات"),
        "tender_type": _column_index(headers, "نوع المناقصه"),
        "schedule": _column_index(headers, "التاريخ"),
        "fee": _column_index(headers, "رسوم المناقصة"),
        "bank_guarantee": _column_index(headers, "الضمان البنكي"),
    }

    tbody = table.find("tbody")
    if tbody is None:
        raise ValueError("Tender Board listing table has no results section")

    tenders = []
    for row in tbody.find_all("tr", recursive=False):
        cells = row.find_all("td", recursive=False)
        if not cells or not _cell_text(cells[0]).rstrip(".").isdigit():
            continue
        if max(indexes.values()) >= len(cells):
            raise ValueError("Tender Board returned a row with an unexpected format")

        tender_number = _cell_text(cells[indexes["tender_number"]])
        if not tender_number:
            sequence = _cell_text(cells[0]).rstrip(".")
            raise ValueError(
                f"Tender Board row {sequence} has no tender number"
            )

        detail_link = row.find(
            "a",
            onclick=TRANSACTION_ID_PATTERN,
        )
        transaction_match = (
            TRANSACTION_ID_PATTERN.search(detail_link.get("onclick", ""))
            if detail_link
            else None
        )
        schedule = _cell_text(cells[indexes["schedule"]])
        dates = DATE_PATTERN.findall(schedule)
        sequence = _cell_text(cells[0]).rstrip(".")
        description_input = row.find(
            "input",
            {"name": f"tendDesc{sequence}"},
        )
        description = (
            description_input.get("value", "").strip()
            if description_input is not None
            else ""
        )

        tenders.append(
            {
                "tender_number": tender_number,
                "tender_txn_id": (
                    transaction_match.group(1) if transaction_match else None
                ),
                "title": _cell_text(cells[indexes["title"]]),
                "description": description,
                "entity": _cell_text(cells[indexes["entity"]]),
                "procurement_category": _cell_text(
                    cells[indexes["procurement_category"]]
                ),
                "tender_type": _cell_text(cells[indexes["tender_type"]]),
                "schedule": schedule,
                "sales_end_date": dates[0] if dates else None,
                "bid_closing_date": dates[1] if len(dates) > 1 else None,
                "fee": _cell_text(cells[indexes["fee"]]),
                "bank_guarantee": _cell_text(cells[indexes["bank_guarantee"]]),
                "source_url": LISTING_URL,
            }
        )

    if not tenders:
        raise ValueError("Tender Board listing contained no tender rows")
    return tenders


def _total_pages(html):
    soup = BeautifulSoup(html, "html.parser")
    control = soup.find("input", {"name": "hidMax"})
    if control is None:
        raise ValueError("Tender Board response did not include its page count")
    try:
        page_count = int(control.get("value", ""))
    except ValueError as error:
        raise ValueError("Tender Board returned an invalid page count") from error
    if page_count < 1:
        raise ValueError(f"Tender Board returned an invalid page count: {page_count}")
    return page_count


PAGINATION_FETCH_SCRIPT = """
async ({pageUrl, pageNumber, timeoutMs}) => {
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), timeoutMs);
    try {
        const response = await fetch(pageUrl, {
            method: "POST",
            credentials: "same-origin",
            headers: {"Content-Type": "application/x-www-form-urlencoded"},
            body: new URLSearchParams({
                pageNo: String(pageNumber),
                callvalue: "",
                viewFlag: "NewTenders",
                securityFlag: "1",
                randomno: "fixedrandomno",
                CTRL_STRDIRECTION: "RTL"
            }),
            signal: controller.signal
        });
        return {status: response.status, html: await response.text()};
    } finally {
        clearTimeout(timeout);
    }
}
"""


def _fetch_page_tenders(page, page_number):
    def request_page():
        result = page.evaluate(
            PAGINATION_FETCH_SCRIPT,
            {
                "pageUrl": PAGE_URL,
                "pageNumber": page_number,
                "timeoutMs": REQUEST_TIMEOUT_MS,
            },
        )
        if result["status"] < 200 or result["status"] >= 300:
            raise ValueError(
                f"Tender Board page {page_number} returned HTTP {result['status']}"
            )
        return result["html"]

    try:
        return parse_tenders(request_page())
    except ValueError:
        time.sleep(1)
        try:
            tenders = parse_tenders(request_page())
        except ValueError as error:
            raise ValueError(
                f"Tender Board page {page_number} remained invalid after retry: {error}"
            ) from error
        print(
            f"Tender Board page {page_number} parsed successfully after a retry.",
            file=sys.stderr,
        )
        return tenders


def fetch_tenders(seen_tender_numbers=None):
    seen_tender_numbers = seen_tender_numbers or set()
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch()
        try:
            context = browser.new_context(
                user_agent="OmanDailyTenderScraper/1.0 (public tender listings)"
            )
            page = context.new_page()
            response = page.goto(
                LISTING_URL,
                wait_until="domcontentloaded",
                timeout=REQUEST_TIMEOUT_MS,
            )
            if response is None:
                raise ValueError("Tender Board navigation returned no response")
            if not response.ok:
                raise ValueError(
                    f"Tender Board listing returned HTTP {response.status}"
                )

            first_page_html = page.content()
            page_count = _total_pages(first_page_html)
            tenders = parse_tenders(first_page_html)

            for page_number in range(2, page_count + 1):
                time.sleep(0.25)
                page_tenders = _fetch_page_tenders(page, page_number)
                tenders.extend(page_tenders)
                print(
                    f"Fetched page {page_number}/{page_count}: "
                    f"{len(page_tenders)} tenders",
                    flush=True,
                )

            unique_tenders = {}
            for tender in tenders:
                unique_tenders[tender["tender_number"]] = tender

            for tender in unique_tenders.values():
                if tender["tender_number"] in seen_tender_numbers:
                    continue
                details = _fetch_tender_details(page, tender)
                tender.update(
                    {
                        "tender_no": details.get("tender_no"),
                        "entity": details.get("entity_name") or tender["entity"],
                        "title": details.get("tender_title") or tender["title"],
                        "procurement_category": (
                            details.get("procurement_category")
                            or tender["procurement_category"]
                        ),
                        "procurement_sub_category": details.get(
                            "procurement_sub_category"
                        ),
                        "detail_url": details.get("detail_url"),
                        "deadlines": details.get("deadlines", {}),
                    }
                )
                if tender["bid_closing_date"]:
                    tender["deadlines"].setdefault(
                        "bid_submission_closing",
                        tender["bid_closing_date"],
                    )

        finally:
            browser.close()

    return list(unique_tenders.values()), page_count


def _normalize_label(value):
    return " ".join(value.split()).strip(" :-–|").casefold()


def _extract_labeled_value(line, label):
    match = re.match(
        rf"^\s*{re.escape(label)}(?=\s*[:\-–|]|\s*$)\s*[:\-–|]?\s*(.*?)\s*$",
        line,
        flags=re.IGNORECASE,
    )
    if not match:
        return None
    value = re.split(r"\s+\|\s+|\s{2,}", match.group(1), maxsplit=1)[0].strip()
    return value or None


def parse_detail_html(html, detail_url):
    soup = BeautifulSoup(html, "html.parser")
    if soup.body is None:
        raise ValueError("Tender detail page has no body")
    lines = [
        line.strip()
        for line in soup.body.get_text("\n").splitlines()
        if line.strip()
    ]

    table_values = {}
    for row in soup.select("table tr"):
        cells = [cell.get_text(" ", strip=True) for cell in row.select("th, td")]
        for index in range(len(cells) - 1):
            key = _normalize_label(cells[index])
            value = cells[index + 1].strip()
            if key and value:
                table_values.setdefault(key, value)

    def lookup(labels):
        for label in labels:
            value = table_values.get(_normalize_label(label))
            if value:
                return value
            for line in lines:
                value = _extract_labeled_value(line, label)
                if value:
                    return value
        return None

    deadlines = {key: lookup(labels) for key, labels in DEADLINE_FIELDS.items()}
    return {
        "detail_url": detail_url,
        "entity_name": lookup(("Entity Name", "الجهة")),
        "tender_no": lookup(("Tender No", "Tender Number", "رقم المناقصة")),
        "tender_title": lookup(("Tender Title", "اسم المناقصة")),
        "procurement_category": lookup(
            ("Procurement Category", "فئة المشتريات")
        ),
        "procurement_sub_category": lookup(
            (
                "Procurement Sub Category Names",
                "Procurement Sub Category",
                "الفئة الفرعية للمشتريات",
            )
        ),
        "deadlines": deadlines,
    }


def _fetch_tender_details(page, tender):
    transaction_id = tender.get("tender_txn_id")
    if not transaction_id:
        print(
            f"No detail link found for tender {tender['tender_number']}; "
            "using listing fields only.",
            file=sys.stderr,
        )
        return {}

    try:
        with page.expect_popup(timeout=REQUEST_TIMEOUT_MS) as popup_info:
            page.evaluate("(transactionId) => getNit(transactionId)", transaction_id)
        detail_page = popup_info.value
        try:
            detail_page.wait_for_load_state(
                "domcontentloaded",
                timeout=REQUEST_TIMEOUT_MS,
            )
            if "Security Page" in (detail_page.title() or ""):
                raise ValueError(
                    f"Tender detail page denied access for {tender['tender_number']}"
                )
            return parse_detail_html(detail_page.content(), detail_page.url)
        finally:
            detail_page.close()
    except PlaywrightError as error:
        raise RuntimeError(
            f"Could not open detail page for tender {tender['tender_number']}"
        ) from error


def load_seen_tenders(path=SEEN_TENDERS_FILE):
    if not path.exists():
        return []
    try:
        records = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        raise ValueError(f"{path} contains invalid JSON") from error
    if not isinstance(records, list):
        raise ValueError(f"{path} must contain a JSON array")

    tender_numbers = set()
    for record in records:
        if (
            not isinstance(record, dict)
            or not isinstance(record.get("tender_number"), str)
            or not record["tender_number"].strip()
        ):
            raise ValueError(f"{path} contains an invalid tender record")
        if record["tender_number"] in tender_numbers:
            raise ValueError(
                f"{path} contains duplicate tender number "
                f"{record['tender_number']!r}"
            )
        tender_numbers.add(record["tender_number"])
    return records


def merge_tenders(seen_tenders, current_tenders, today):
    records_by_number = {record["tender_number"]: record for record in seen_tenders}
    new_tenders = []

    for tender in current_tenders:
        tender_number = tender["tender_number"]
        previous = records_by_number.get(tender_number)
        if previous is None:
            new_tenders.append(tender)
            records_by_number[tender_number] = {
                **tender,
                "first_seen": today,
            }
        else:
            records_by_number[tender_number] = {
                **previous,
                **tender,
                "first_seen": previous.get("first_seen", today),
            }

    records = sorted(
        records_by_number.values(),
        key=lambda record: record["tender_number"],
    )
    return records, new_tenders


def save_seen_tenders(records, path=SEEN_TENDERS_FILE):
    path.write_text(
        json.dumps(records, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def export_tenders_to_excel(tenders, output_dir=None, today=None):
    if not tenders:
        return None

    output_dir = Path(output_dir) if output_dir else Path(__file__).parent
    date_string = today or datetime.now().strftime("%Y-%m-%d")
    output_path = output_dir / f"tenders_{date_string}.xlsx"

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "New Tenders"
    worksheet.append(EXCEL_HEADERS)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(
        start_color="1F4E78",
        end_color="1F4E78",
        fill_type="solid",
    )
    for cell in worksheet[1]:
        cell.font = header_font
        cell.fill = header_fill

    for tender in tenders:
        deadlines = tender.get("deadlines") or {}
        values = [
            tender.get("tender_number"),
            tender.get("tender_no"),
            tender.get("title"),
            tender.get("entity"),
            tender.get("procurement_category"),
            tender.get("procurement_sub_category"),
            deadlines.get("document_sales_end"),
            deadlines.get("prebid_clarification_end"),
            deadlines.get("bid_submission_closing"),
            deadlines.get("priced_bid_opening"),
            tender.get("detail_url"),
            tender.get("scraped_at"),
        ]
        worksheet.append(
            [
                f"'{value}"
                if isinstance(value, str) and value.startswith(("=", "+", "-", "@"))
                else value
                for value in values
            ]
        )

    for column_index, column_cells in enumerate(worksheet.columns, start=1):
        max_length = max(
            (len(str(cell.value or "")) for cell in column_cells),
            default=10,
        )
        worksheet.column_dimensions[get_column_letter(column_index)].width = min(
            max_length + 4,
            60,
        )

    workbook.save(output_path)
    return output_path


def _telegram_messages(tenders):
    entries = []
    for tender in tenders:
        title = tender["title"][:500]
        entity = tender["entity"][:300]
        closing_date = tender.get("bid_closing_date") or "Not listed"
        entries.append(
            "\n".join(
                (
                    f"- Tender: {tender['tender_number']}",
                    f"  Title: {title}",
                    f"  Entity: {entity}",
                    f"  Bid closing: {closing_date}",
                )
            )
        )

    messages = []
    current_entries = []
    header = f"New Oman tenders ({len(tenders)} total)"
    for entry in entries:
        if len(header) + 2 + len(entry) > TELEGRAM_MESSAGE_LIMIT:
            raise ValueError("A tender entry exceeds Telegram's message limit")
        candidate = "\n\n".join(current_entries + [entry])
        if current_entries and len(header) + 2 + len(candidate) > TELEGRAM_MESSAGE_LIMIT:
            messages.append(f"{header}\n\n" + "\n\n".join(current_entries))
            current_entries = [entry]
        else:
            current_entries.append(entry)

    if current_entries:
        messages.append(f"{header}\n\n" + "\n\n".join(current_entries))
    return messages


def _send_telegram_message(bot_token, chat_id, message):
    request = Request(
        f"https://api.telegram.org/bot{bot_token}/sendMessage",
        data=urlencode({"chat_id": chat_id, "text": message}).encode("utf-8"),
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    try:
        with urlopen(request, timeout=TELEGRAM_TIMEOUT_SECONDS) as response:
            result = json.loads(response.read().decode("utf-8"))
    except HTTPError as error:
        raise RuntimeError(
            f"Telegram notification failed with HTTP {error.code}"
        ) from None
    except URLError:
        raise RuntimeError(
            "Telegram notification failed due to a network error"
        ) from None
    except json.JSONDecodeError:
        raise RuntimeError("Telegram returned an invalid notification response") from None

    if not isinstance(result, dict) or result.get("ok") is not True:
        raise RuntimeError("Telegram rejected a tender notification")


def notify_new_tenders(tenders, bot_token=None, chat_id=None):
    bot_token = bot_token or os.getenv("TELEGRAM_BOT_TOKEN")
    chat_id = chat_id or os.getenv("TELEGRAM_CHAT_ID")
    if not bot_token and not chat_id:
        print(
            "Telegram notifications skipped; configure TELEGRAM_BOT_TOKEN and "
            "TELEGRAM_CHAT_ID to enable them.",
            file=sys.stderr,
        )
        return
    if not bot_token or not chat_id:
        raise ValueError(
            "Both TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID must be configured"
        )

    messages = _telegram_messages(tenders)
    for index, message in enumerate(messages):
        if index:
            time.sleep(1)
        _send_telegram_message(bot_token, chat_id, message)
    print(f"Sent Telegram notifications in {len(messages)} message(s).")


def main():
    seen_tenders = load_seen_tenders()
    seen_numbers = {record["tender_number"] for record in seen_tenders}
    tenders, page_count = fetch_tenders(seen_numbers)
    today = datetime.now(timezone.utc).date().isoformat()
    updated_records, new_tenders = merge_tenders(seen_tenders, tenders, today)

    print(f"Fetched {len(tenders)} tenders across {page_count} pages.")
    if new_tenders:
        scraped_at = datetime.now(timezone.utc).isoformat()
        new_numbers = {tender["tender_number"] for tender in new_tenders}
        for tender in new_tenders:
            tender["scraped_at"] = scraped_at
        for record in updated_records:
            if record["tender_number"] in new_numbers:
                record["scraped_at"] = scraped_at

        print(f"Found {len(new_tenders)} new tender(s):")
        for tender in new_tenders:
            print(f"- {tender['tender_number']}: {tender['title']}")
        excel_path = export_tenders_to_excel(new_tenders)
        if excel_path:
            print(f"Exported new tenders to {excel_path}")
        notify_new_tenders(new_tenders)
    else:
        print("No new tenders found.")

    if updated_records != seen_tenders:
        save_seen_tenders(updated_records)


if __name__ == "__main__":
    try:
        main()
    except (PlaywrightError, ValueError, OSError, RuntimeError) as error:
        print(f"Tender scrape failed: {error}", file=sys.stderr)
        raise
