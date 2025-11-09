#!/usr/bin/env python3
"""
Script to extract content from DOCX file and generate MCQs for each point
"""

from docx import Document
import json

def extract_text_from_docx(docx_path):
    """Extract all text from a DOCX file"""
    doc = Document(docx_path)
    full_text = []
    
    for para in doc.paragraphs:
        if para.text.strip():
            full_text.append(para.text.strip())
    
    # Also extract text from tables if any
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    full_text.append(cell.text.strip())
    
    return full_text

def main():
    docx_path = "/vercel/sandbox/uploads/MUSCLES OF PECTORAL REGION.docx"
    
    print("Extracting content from DOCX file...")
    content = extract_text_from_docx(docx_path)
    
    print("\n" + "="*80)
    print("EXTRACTED CONTENT:")
    print("="*80)
    
    for i, line in enumerate(content, 1):
        print(f"{i}. {line}")
    
    print("\n" + "="*80)
    print(f"Total lines extracted: {len(content)}")
    print("="*80)
    
    # Save to a text file for reference
    with open("/vercel/sandbox/extracted_content.txt", "w", encoding="utf-8") as f:
        for line in content:
            f.write(line + "\n")
    
    print("\nContent saved to: extracted_content.txt")

if __name__ == "__main__":
    main()
