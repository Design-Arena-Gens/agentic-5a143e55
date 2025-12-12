#!/usr/bin/env python3
"""
Script to create sample Word documents for testing the Word Counter tool
"""

import os
from docx import Document

def create_sample_documents():
    # Create test folder
    test_folder = "test_documents"
    os.makedirs(test_folder, exist_ok=True)

    # Create subfolder
    sub_folder = os.path.join(test_folder, "subfolder")
    os.makedirs(sub_folder, exist_ok=True)

    # Sample 1 - Short document
    doc1 = Document()
    doc1.add_heading('Sample Document 1', 0)
    doc1.add_paragraph('This is a short test document.')
    doc1.add_paragraph('It has a few paragraphs.')
    doc1.add_paragraph('We can count the words and characters.')
    doc1.save(os.path.join(test_folder, 'sample1.docx'))

    # Sample 2 - Medium document
    doc2 = Document()
    doc2.add_heading('Sample Document 2', 0)
    for i in range(10):
        doc2.add_paragraph(f'This is paragraph {i+1}. ' * 10)
    doc2.save(os.path.join(test_folder, 'sample2.docx'))

    # Sample 3 - Document in subfolder
    doc3 = Document()
    doc3.add_heading('Sample Document 3', 0)
    doc3.add_paragraph('This document is in a subfolder.')
    for i in range(5):
        doc3.add_paragraph('Test content. ' * 20)
    doc3.save(os.path.join(sub_folder, 'sample3.docx'))

    print(f"Created sample documents in '{test_folder}' folder")
    print("You can now test the Word Counter tool with this folder!")

if __name__ == "__main__":
    create_sample_documents()
