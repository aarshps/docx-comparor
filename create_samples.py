#!/usr/bin/env python3
"""
Create sample DOCX files for testing the comparator
"""

from docx import Document

def create_sample_files():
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
    
    doc1.add_paragraph('This paragraph exists only in document 1.')
    doc1.save('sample1.docx')
    
    # Create second document (similar to first but with extra content)
    doc2 = Document()
    doc2.add_heading('Sample Document', 0)
    doc2.add_paragraph('This is the first paragraph in document 1.')  # Same as doc1
    doc2.add_paragraph('This is the second paragraph with some text.')  # Same as doc1
    
    table2 = doc2.add_table(rows=2, cols=2)
    table2.cell(0, 0).text = 'Cell 1'  # Same as doc1
    table2.cell(0, 1).text = 'Cell 2'  # Same as doc1
    table2.cell(1, 0).text = 'Cell 3'  # Same as doc1
    table2.cell(1, 1).text = 'Cell 4'  # Same as doc1
    
    doc2.add_paragraph('This paragraph exists only in document 1.')  # Same as doc1
    doc2.add_paragraph('This is an extra paragraph that only exists in document 2.')
    doc2.save('sample2.docx')
    
    print("Sample DOCX files created:")
    print("  - sample1.docx")
    print("  - sample2.docx")

if __name__ == "__main__":
    create_sample_files()