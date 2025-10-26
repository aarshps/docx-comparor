#!/usr/bin/env python3
"""
Create identical sample DOCX files for testing the comparator
"""

from docx import Document

def create_identical_files():
    # Create first document
    doc1 = Document()
    doc1.add_heading('Sample Document', 0)
    doc1.add_paragraph('This is the first paragraph in document 1.')
    doc1.add_paragraph('This is the second paragraph with some text.')
    
    table1 = doc1.add_table(rows=2, cols=2)
    table1.cell(0, 0).text = 'Cell 1'
    table1.cell(0, 1).text = 'Cell 2'
    table1.cell(1, 0).text = 'Cell 3'
    table1.cell(1, 1).text = 'Cell 4'
    
    doc1.add_paragraph('This paragraph exists in both documents.')
    doc1.save('identical1.docx')
    
    # Create second identical document
    doc2 = Document()
    doc2.add_heading('Sample Document', 0)
    doc2.add_paragraph('This is the first paragraph in document 1.')
    doc2.add_paragraph('This is the second paragraph with some text.')
    
    table2 = doc2.add_table(rows=2, cols=2)
    table2.cell(0, 0).text = 'Cell 1'
    table2.cell(0, 1).text = 'Cell 2'
    table2.cell(1, 0).text = 'Cell 3'
    table2.cell(1, 1).text = 'Cell 4'
    
    doc2.add_paragraph('This paragraph exists in both documents.')
    doc2.save('identical2.docx')
    
    print("Identical DOCX files created:")
    print("  - identical1.docx")
    print("  - identical2.docx")

if __name__ == "__main__":
    create_identical_files()