import os
import sys
import time
import re
import argparse
from datetime import datetime
from playwright.sync_api import sync_playwright
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_URL = "https://bidplus.gem.gov.in/all-bids"

def clean_text(text):
    if not text:
        return ""
    text = text.replace('\xa0', ' ').strip()
    return re.sub(r'[ \t]+', ' ', text)

def scrape_gem_bids(search_term="dantewada", max_pages=None, headless=True, progress_callback=None, log_callback=None):
    """
    Scrapes bids from GeM portal for a given search term across all pages.
    """
    records = []

    def log(msg):
        formatted = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
        print(formatted)
        if log_callback:
            log_callback(formatted)

    log(f"Starting GeM Bid Scraper for search term: '{search_term}'...")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            viewport={"width": 1366, "height": 768}
        )
        page = context.new_page()

        log(f"Opening {BASE_URL} ...")
        page.goto(BASE_URL, wait_until="networkidle", timeout=60000)
        time.sleep(2)

        # Fill search box
        log(f"Searching for: '{search_term}'...")
        page.fill("#searchBid", search_term)
        
        try:
            with page.expect_response(lambda r: "all-bids-data" in r.url, timeout=20000):
                page.press("#searchBid", "Enter")
        except Exception:
            page.press("#searchBid", "Enter")
            time.sleep(4)

        time.sleep(2)

        # Detect total records
        total_records = 0
        total_pages = 1
        page_text = page.evaluate("() => document.body.innerText")
        match = re.search(r'records of (\d+) records', page_text)
        if match:
            total_records = int(match.group(1))
            total_pages = (total_records + 9) // 10
            log(f"Found {total_records} total records across ~{total_pages} page(s).")
        else:
            log("Could not detect exact total records count from text, paginating until end.")

        current_page = 1

        while True:
            log(f"Scraping Page {current_page} of ~{total_pages}...")

            # Extract cards on current page
            page_cards = page.evaluate(r"""() => {
                const cards = Array.from(document.querySelectorAll('.card'));
                return cards.map(card => {
                    const bid_link_el = card.querySelector('.bid_no_hover');
                    const items_container = card.querySelector('.col-md-4 .row:first-child');
                    const popover = items_container ? items_container.querySelector('a[data-toggle="popover"]') : null;
                    const qty_el = card.querySelector('.col-md-4 .row:nth-child(2)');
                    const dept_el = card.querySelector('.col-md-5');
                    const start_el = card.querySelector('.start_date');
                    const end_el = card.querySelector('.end_date');

                    // Extract Department
                    let dept_text = '';
                    if (dept_el) {
                        const rows = dept_el.querySelectorAll('.row');
                        if (rows.length > 1) {
                            dept_text = rows[1].innerText.trim();
                        } else {
                            dept_text = dept_el.innerText.replace('Department Name And Address:', '').trim();
                        }
                    }

                    // Extract full item name from hover/popover data-content
                    let full_item_name = '';
                    if (popover && popover.getAttribute('data-content')) {
                        full_item_name = popover.getAttribute('data-content').trim();
                    } else if (items_container) {
                        full_item_name = items_container.innerText.replace(/^Items:\s*/i, '').trim();
                    }

                    // Extract quantity
                    let quantity = '';
                    if (qty_el) {
                        quantity = qty_el.innerText.replace(/^Quantity:\s*/i, '').trim();
                    }

                    let bid_no = bid_link_el ? bid_link_el.innerText.trim() : '';
                    let bid_href = bid_link_el ? bid_link_el.getAttribute('href') : '';
                    if (bid_href && !bid_href.startsWith('http')) {
                        bid_href = 'https://bidplus.gem.gov.in' + bid_href;
                    }

                    return {
                        bid_no: bid_no,
                        bid_url: bid_href,
                        items: full_item_name,
                        quantity: quantity,
                        department: dept_text,
                        start_date: start_el ? start_el.innerText.trim() : '',
                        end_date: end_el ? end_el.innerText.trim() : ''
                    };
                });
            }""")

            if not page_cards:
                log(f"No cards found on page {current_page}. Scrape complete.")
                break

            for c in page_cards:
                c["bid_no"] = clean_text(c.get("bid_no", ""))
                c["items"] = clean_text(c.get("items", ""))
                c["quantity"] = clean_text(c.get("quantity", ""))
                c["department"] = clean_text(c.get("department", ""))
                c["start_date"] = clean_text(c.get("start_date", ""))
                c["end_date"] = clean_text(c.get("end_date", ""))
                records.append(c)

            log(f"Page {current_page}: Extracted {len(page_cards)} bids. (Total so far: {len(records)})")

            if progress_callback:
                progress_callback(current_page, total_pages, len(records))

            if max_pages and current_page >= max_pages:
                log(f"Reached page limit ({max_pages}).")
                break

            # Check next link
            is_disabled = page.evaluate("""() => {
                const n = document.querySelector('#light-pagination .page-link.next');
                return !n || n.classList.contains('disabled') || n.style.display === 'none';
            }""")

            if is_disabled:
                log("End of pagination reached.")
                break

            next_link = page.query_selector("#light-pagination .page-link.next")
            if not next_link:
                break

            try:
                with page.expect_response(lambda r: "all-bids-data" in r.url, timeout=15000):
                    next_link.click()
                time.sleep(1.5)
            except Exception as e:
                time.sleep(2.5)

            current_page += 1

        browser.close()

    log(f"Finished scraping! Total bids gathered: {len(records)}")
    return records

def export_to_excel(records, output_filepath, search_term=""):
    """
    Exports scraped records to a beautifully styled Excel workbook with clickable links.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GeM Bids"
    ws.sheet_properties.tabColor = "1F497D"

    # Title header
    ws.merge_cells("A1:G1")
    title_cell = ws["A1"]
    title_cell.value = f"GeM Portal Bids - Search: '{search_term.upper()}' (Total: {len(records)} Bids | Generated: {datetime.now().strftime('%d-%b-%Y %I:%M %p')})"
    title_cell.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    headers = [
        "S.No",
        "Bid Number",
        "Items / Categories (Full Name)",
        "Quantity",
        "Department Name & Address",
        "Start Date",
        "End Date"
    ]

    ws.row_dimensions[2].height = 24
    header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    border_thin = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col_idx)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_thin

    row_idx = 3
    alt_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")

    for i, r in enumerate(records, 1):
        ws.row_dimensions[row_idx].height = 36

        # S.No
        c_sno = ws.cell(row=row_idx, column=1, value=i)
        c_sno.alignment = Alignment(horizontal="center", vertical="center")

        # Bid Number (Hyperlink)
        c_bid = ws.cell(row=row_idx, column=2, value=r.get("bid_no", ""))
        c_bid.alignment = Alignment(horizontal="center", vertical="center")
        if r.get("bid_url"):
            c_bid.hyperlink = r["bid_url"]
            c_bid.font = Font(name="Calibri", size=11, color="0563C1", underline="single")
        else:
            c_bid.font = Font(name="Calibri", size=11)

        # Full Items Name
        c_items = ws.cell(row=row_idx, column=3, value=r.get("items", ""))
        c_items.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        # Quantity
        c_qty = ws.cell(row=row_idx, column=4, value=r.get("quantity", ""))
        c_qty.alignment = Alignment(horizontal="center", vertical="center")

        # Department
        c_dept = ws.cell(row=row_idx, column=5, value=r.get("department", ""))
        c_dept.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        # Dates
        c_start = ws.cell(row=row_idx, column=6, value=r.get("start_date", ""))
        c_start.alignment = Alignment(horizontal="center", vertical="center")

        c_end = ws.cell(row=row_idx, column=7, value=r.get("end_date", ""))
        c_end.alignment = Alignment(horizontal="center", vertical="center")

        for col_idx in range(1, 8):
            c = ws.cell(row=row_idx, column=col_idx)
            c.border = border_thin
            if i % 2 == 0:
                c.fill = alt_fill

        row_idx += 1

    column_widths = {
        1: 8,
        2: 24,
        3: 50,
        4: 14,
        5: 45,
        6: 22,
        7: 22
    }

    for col_idx, width in column_widths.items():
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    ws.freeze_panes = "A3"

    wb.save(output_filepath)
    print(f"Excel file successfully saved: {output_filepath}")

def main():
    parser = argparse.ArgumentParser(description="GeM Portal Bid Scraper to Excel")
    parser.add_argument("--search", "-s", type=str, default=None, help="District or keyword to search (e.g. dantewada)")
    parser.add_argument("--pages", "-p", type=str, default="all", help="Max pages to scrape or 'all'")
    parser.add_argument("--output", "-o", type=str, default=None, help="Output Excel file path (.xlsx)")
    parser.add_argument("--headless", action="store_true", default=True, help="Run browser in headless mode")
    parser.add_argument("--show-browser", action="store_false", dest="headless", help="Show browser UI during scraping")

    args = parser.parse_args()

    search_term = args.search
    if not search_term:
        try:
            print("==================================================")
            print("           GeM PORTAL BID SCRAPER BOT             ")
            print("==================================================")
            entered = input("Enter District / Search Keyword [default: dantewada]: ").strip()
            search_term = entered if entered else "dantewada"
        except (EOFError, KeyboardInterrupt):
            search_term = "dantewada"

    max_pages = None
    if args.pages and args.pages.lower() != "all":
        try:
            max_pages = int(args.pages)
        except ValueError:
            max_pages = None

    if not args.output:
        safe_name = re.sub(r'[^a-zA-Z0-9_\-]', '_', search_term.lower())
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        args.output = f"gem_bids_{safe_name}_{timestamp}.xlsx"

    records = scrape_gem_bids(
        search_term=search_term,
        max_pages=max_pages,
        headless=args.headless
    )

    if records:
        export_to_excel(records, args.output, search_term=search_term)
        print(f"\nSUCCESS! Scraped {len(records)} bids and exported to '{args.output}'.")
    else:
        print(f"\nNo bids found for search term '{search_term}'.")

if __name__ == "__main__":
    main()
