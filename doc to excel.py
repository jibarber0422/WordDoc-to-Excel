from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from openpyxl import Workbook
from openpyxl.styles import Border, Side, Font, Alignment, numbers
import re

def iter_block_items(parent):
    for child in parent.element.body.iterchildren():
        if child.tag.endswith('p'):
            yield Paragraph(child, parent)
        elif child.tag.endswith('tbl'):
            yield Table(child, parent)

def auto_adjust_column_widths(ws):
    for col in ws.columns:
        max_length = 0
        col_letter = None
        for cell in col:
            if hasattr(cell, 'column_letter'):
                col_letter = cell.column_letter
                break
        if not col_letter:
            continue
        for cell in col:
            if cell.value:
                try:
                    max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
        ws.column_dimensions[col_letter].width = max_length + 2

def convert_word_to_excel_single_sheet(docx_path, excel_path, add_borders=True):
    doc = Document(docx_path)
    wb = Workbook()
    ws = wb.active
    ws.title = "Main"

    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    bold_font = Font(bold=True)
    center_alignment = Alignment(horizontal='center')

    keyword_pattern = re.compile(r'^(total|ending|beginning)', re.IGNORECASE)
    amount_pattern = re.compile(r'^-?\$?[\d,]+\.\d{2}$')
    date_pattern = re.compile(r'^\d{2}/\d{2}/\d{4}$')

    special_bold_texts = {
        "Donation Detail:", "Grant Detail:", "Voucher Detail:",
        "Fund Activity", "Receipts", "Distributions"
    }

    def clean_text(text):
        return text.strip().replace('\xa0', ' ')

    paragraphs = [clean_text(p.text) for p in doc.paragraphs if clean_text(p.text)]

    # Title and Date
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    cell = ws.cell(row=1, column=1, value=paragraphs[0])
    cell.font = bold_font
    cell.alignment = center_alignment

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=3)
    cell = ws.cell(row=2, column=1, value=paragraphs[1])
    cell.font = bold_font
    cell.alignment = center_alignment

    current_row = 3
    anchor_rows = {}

    pending_headers = {
        "Receipts": None,
        "Distributions": None,
        "Donation Detail:": None,
        "Grant Detail:": None,
        "Voucher Detail:": None
    }

    i = 2
    while i < len(paragraphs):
        text = paragraphs[i]
        if text in special_bold_texts:
            pending_headers[text] = text
        i += 1

    for block in iter_block_items(doc):
        if isinstance(block, Table):
            for row in block.rows:
                cells = [clean_text(cell.text) for cell in row.cells]
                if not any(cells):
                    continue

                label = cells[0]
                amount = cells[-1] if len(cells) > 1 else ''

                label_lower = label.lower()
                is_total_or_balance = keyword_pattern.match(label_lower)

                if label_lower == 'beginning balance':
                    anchor_rows['Beginning Balance'] = current_row
                elif label_lower == 'total receipts':
                    anchor_rows['Total Receipts'] = current_row
                elif label_lower == 'ending balance':
                    anchor_rows['Ending Balance'] = current_row
                elif label_lower == 'total donations':
                    anchor_rows['Total Donations'] = current_row
                elif label_lower == 'total grants':
                    anchor_rows['Total Grants'] = current_row

                if is_total_or_balance:
                    cell_label = ws.cell(row=current_row, column=2, value=label)
                    cell_label.font = bold_font
                    cell_amt = ws.cell(row=current_row, column=3, value=amount)
                    cell_amt.font = bold_font
                elif date_pattern.match(label):
                    ws.cell(row=current_row, column=1, value=label)
                    if len(cells) > 1:
                        ws.cell(row=current_row, column=2, value=cells[1])
                    if len(cells) > 2:
                        ws.cell(row=current_row, column=3, value=cells[2])
                else:
                    move_to_col_a = {
                        "donations",
                        "interest & dividends",
                        "pledge income",
                        "unrealized gain (loss)",
                        "administrative fees",
                        "consulting fees",
                        "interfund transfer",
                        "investment fees",
                        "other program expenses",
                        "social media",
                        "video",
                        "other income",
                        "insurance",
                        "legal fees",
                        "miscellaneous expense",
                        "website",
                        "promotional materials"
                    }

                    target_col = 1 if label.strip().lower() in move_to_col_a else 2
                    ws.cell(row=current_row, column=target_col, value=label)

                    if amount_pattern.match(amount.replace(',', '').replace('$', '')):
                        ws.cell(row=current_row, column=3, value=amount)

                if add_borders:
                    for col in range(1, 4):
                        ws.cell(row=current_row, column=col).border = thin_border

                current_row += 1

    def insert_header(label, after_row, col=1):
        target_row = after_row + 1
        ws.insert_rows(target_row)
        cell = ws.cell(row=target_row, column=col, value=label)
        cell.font = bold_font
        if add_borders:
            for c in range(1, 4):
                ws.cell(row=target_row, column=c).border = thin_border
        for key in anchor_rows:
            if anchor_rows[key] >= target_row:
                anchor_rows[key] += 1

    if anchor_rows.get("Beginning Balance"):
        insert_header("Receipts", anchor_rows["Beginning Balance"])

    if anchor_rows.get("Total Receipts"):
        insert_header("Distributions", anchor_rows["Total Receipts"])

    if anchor_rows.get("Ending Balance") and pending_headers.get("Donation Detail:"):
        insert_header("Donation Detail:", anchor_rows["Ending Balance"])

    if anchor_rows.get("Total Donations") and pending_headers.get("Grant Detail:"):
        insert_header("Grant Detail:", anchor_rows["Total Donations"])

    if anchor_rows.get("Total Grants") and pending_headers.get("Voucher Detail:"):
        insert_header("Voucher Detail:", anchor_rows["Total Grants"])

    auto_adjust_column_widths(ws)

    # [Currency Formatting] Apply currency format to all values in Column C
    for row in ws.iter_rows(min_row=3, min_col=3, max_col=3):
        for cell in row:
            if isinstance(cell.value, (int, float, str)):
                try:
                    cell.value = float(str(cell.value).replace('$', '').replace(',', ''))
                    cell.number_format = numbers.FORMAT_CURRENCY_USD_SIMPLE
                except:
                    pass

    wb.save(excel_path)
    print(f"✅ Saved: {excel_path}")

# Example usage
input_docx = "test.docx"
output_excel = "output.xlsx"
convert_word_to_excel_single_sheet(input_docx, output_excel)
