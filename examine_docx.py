#!/usr/bin/env python3
"""
Examine the structure of the .docx file
"""
from docx import Document

# Load the document
doc = Document('a-frequency-dictionary-of-german-core-vocabulary-for-learners-second-edition_1.docx')

print("=" * 80)
print("DOCUMENT STRUCTURE ANALYSIS")
print("=" * 80)

# Check if there are tables
print(f"\nNumber of tables: {len(doc.tables)}")
print(f"Number of paragraphs: {len(doc.paragraphs)}")

# Show first few paragraphs
print("\n" + "=" * 80)
print("FIRST 20 PARAGRAPHS:")
print("=" * 80)
for i, para in enumerate(doc.paragraphs[:20]):
    if para.text.strip():
        print(f"[{i}] {para.text[:100]}")

# If there are tables, show their structure
if doc.tables:
    print("\n" + "=" * 80)
    print("TABLE STRUCTURES:")
    print("=" * 80)
    for i, table in enumerate(doc.tables[:3]):  # Show first 3 tables
        print(f"\nTable {i+1}:")
        print(f"  Rows: {len(table.rows)}")
        print(f"  Columns: {len(table.columns)}")

        # Show first few rows
        print(f"  First few rows:")
        for j, row in enumerate(table.rows[:5]):
            cells_text = [cell.text.strip() for cell in row.cells]
            print(f"    Row {j+1}: {cells_text}")
