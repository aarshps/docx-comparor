#!/usr/bin/env python3
"""
Debug script to examine DOCX file contents
"""

from docx import Document

def examine_docx(file_path):
    print(f"Examining {file_path}:")
    doc = Document(file_path)
    
    print("Paragraphs:")
    for i, paragraph in enumerate(doc.paragraphs):
        print(f"  {i}: '{paragraph.text}' (style: {paragraph.style.name if paragraph.style else 'None'})")
    
    print("\nTables:")
    for i, table in enumerate(doc.tables):
        print(f"  Table {i}:")
        for j, row in enumerate(table.rows):
            for k, cell in enumerate(row.cells):
                print(f"    Cell ({j},{k}): '{cell.text}'")

if __name__ == "__main__":
    examine_docx("sample1.docx")
    print("\n" + "="*50 + "\n")
    examine_docx("sample2.docx")