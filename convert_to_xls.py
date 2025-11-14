#!/usr/bin/env python3
"""
Convert the German frequency dictionary .docx to .xlsx format
"""
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
import re

def parse_document(doc):
    """Parse the document and extract structured data"""
    entries = []
    current_entry = {}

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        # Check if it's a frequency index (just a number)
        if re.match(r'^\d+$', text):
            # Save previous entry if exists
            if current_entry:
                entries.append(current_entry)
            # Start new entry
            current_entry = {
                'frequency_index': text,
                'word': '',
                'part_of_speech': '',
                'english': '',
                'example_german': '',
                'example_english': '',
                'statistics': '',
                'all_text': []
            }
        elif current_entry:
            current_entry['all_text'].append(text)

    # Add last entry
    if current_entry:
        entries.append(current_entry)

    # Process entries to extract structured information
    processed_entries = []
    for entry in entries:
        if not entry.get('all_text'):
            continue

        processed = {
            'Frequency Index': entry.get('frequency_index', ''),
            'Content': '\n'.join(entry['all_text'])
        }

        # Try to parse the first line as word + pos + translation
        if entry['all_text']:
            first_line = entry['all_text'][0]
            # Pattern: word pos translation
            parts = first_line.split(' ', 2)
            if len(parts) >= 3:
                processed['German Word'] = parts[0]
                processed['Part of Speech'] = parts[1]
                processed['English Translation'] = parts[2]
            elif len(parts) == 2:
                processed['German Word'] = parts[0]
                processed['Part of Speech'] = parts[1]
                processed['English Translation'] = ''
            else:
                processed['German Word'] = first_line
                processed['Part of Speech'] = ''
                processed['English Translation'] = ''

        processed_entries.append(processed)

    return processed_entries

def create_simple_format(doc, wb):
    """Create a simple tabular format with all content"""
    ws = wb.active
    ws.title = "Frequency Dictionary"

    # Headers
    headers = ['Index', 'Content']
    ws.append(headers)

    # Style headers
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)

    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Add all paragraphs with numbering
    row_num = 2
    for i, para in enumerate(doc.paragraphs, 1):
        text = para.text.strip()
        if text:
            ws.append([i, text])
            # Wrap text
            ws.cell(row=row_num, column=2).alignment = Alignment(wrap_text=True, vertical="top")
            row_num += 1

    # Adjust column widths
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 100

    return ws

def create_structured_format(doc, wb):
    """Create structured format with parsed data"""
    ws = wb.create_sheet("Structured Data")

    # Parse document
    entries = parse_document(doc)

    # Headers
    headers = ['Frequency Index', 'German Word', 'Part of Speech', 'English Translation', 'Content']
    ws.append(headers)

    # Style headers
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)

    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Add data
    for entry in entries:
        ws.append([
            entry.get('Frequency Index', ''),
            entry.get('German Word', ''),
            entry.get('Part of Speech', ''),
            entry.get('English Translation', ''),
            entry.get('Content', '')
        ])

    # Adjust column widths
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 30
    ws.column_dimensions['E'].width = 80

    # Wrap text in content column
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=5).alignment = Alignment(wrap_text=True, vertical="top")

    return ws

def create_tables_sheet(doc, wb):
    """Extract tables from the document into separate sheet"""
    if not doc.tables:
        return None

    ws = wb.create_sheet("Tables")

    # Style for table headers
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)

    current_row = 1

    for table_idx, table in enumerate(doc.tables, 1):
        # Add table title
        ws.cell(row=current_row, column=1).value = f"Table {table_idx}"
        ws.cell(row=current_row, column=1).font = Font(bold=True, size=14)
        current_row += 1

        # Add table data
        for row in table.rows:
            cells_text = [cell.text.strip() for cell in row.cells]
            ws.append(cells_text)

            # Style first row of each table as header
            if current_row == 2 or ws.cell(row=current_row - 1, column=1).value.startswith("Table"):
                for col in range(1, len(cells_text) + 1):
                    cell = ws.cell(row=current_row, column=col)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")

            current_row += 1

        # Add spacing between tables
        current_row += 2

    # Adjust column widths
    for col in range(1, 10):
        ws.column_dimensions[get_column_letter(col)].width = 25

    return ws

def main():
    print("Loading document...")
    doc = Document('a-frequency-dictionary-of-german-core-vocabulary-for-learners-second-edition_1.docx')

    print(f"Found {len(doc.paragraphs)} paragraphs and {len(doc.tables)} tables")

    # Create workbook
    wb = Workbook()

    print("Creating simple format sheet...")
    create_simple_format(doc, wb)

    print("Creating structured format sheet...")
    create_structured_format(doc, wb)

    print("Creating tables sheet...")
    create_tables_sheet(doc, wb)

    # Save the workbook
    output_file = 'frequency-dictionary-of-german.xlsx'
    print(f"Saving to {output_file}...")
    wb.save(output_file)

    print(f"Successfully created {output_file}")
    print(f"The file contains {wb.sheetnames} sheets")

if __name__ == '__main__':
    main()
