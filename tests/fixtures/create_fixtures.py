#!/usr/bin/env python3
import pymupdf
from pptx import Presentation
from pptx.util import Inches
import docx
import openpyxl
from pathlib import Path


def create_pdf_fixture():
    doc = pymupdf.open()

    page1 = doc.new_page()
    page1.insert_text(
        (72, 72), "Sample PDF Document\n\nThis is page 1 content.\nWith multiple lines."
    )

    page2 = doc.new_page()
    page2.insert_text(
        (72, 72), "Page 2 Header\n\nThis is the second page.\nIt has different content."
    )

    doc.save("sample.pdf")
    doc.close()
    print("Created sample.pdf")


def create_pptx_fixture():
    prs = Presentation()

    slide1 = prs.slides.add_slide(prs.slide_layouts[0])
    slide1.shapes.title.text = "Sample Presentation"
    slide1.placeholders[1].text = "This is the subtitle"

    slide2 = prs.slides.add_slide(prs.slide_layouts[1])
    slide2.shapes.title.text = "Second Slide"
    content = slide2.placeholders[1]
    content.text = "Bullet point 1\nBullet point 2\nBullet point 3"

    slide3 = prs.slides.add_slide(prs.slide_layouts[5])
    slide3.shapes.title.text = "Table Slide"
    rows, cols = 3, 3
    left = Inches(1.5)
    top = Inches(2)
    width = Inches(5)
    height = Inches(2)
    table = slide3.shapes.add_table(rows, cols, left, top, width, height).table

    table.cell(0, 0).text = "Header 1"
    table.cell(0, 1).text = "Header 2"
    table.cell(0, 2).text = "Header 3"
    table.cell(1, 0).text = "Row 1 Col 1"
    table.cell(1, 1).text = "Row 1 Col 2"
    table.cell(1, 2).text = "Row 1 Col 3"
    table.cell(2, 0).text = "Row 2 Col 1"
    table.cell(2, 1).text = "Row 2 Col 2"
    table.cell(2, 2).text = "Row 2 Col 3"

    prs.save("sample.pptx")
    print("Created sample.pptx")


def create_docx_fixture():
    doc = docx.Document()

    doc.add_heading("Sample Document", 0)
    doc.add_paragraph("This is a sample Word document.")
    doc.add_paragraph("It contains multiple paragraphs.")

    doc.add_heading("Section 2", 1)
    doc.add_paragraph("This is the second section with more content.")

    table = doc.add_table(rows=3, cols=3)
    table.cell(0, 0).text = "Cell 1,1"
    table.cell(0, 1).text = "Cell 1,2"
    table.cell(0, 2).text = "Cell 1,3"
    table.cell(1, 0).text = "Cell 2,1"
    table.cell(1, 1).text = "Cell 2,2"
    table.cell(1, 2).text = "Cell 2,3"
    table.cell(2, 0).text = "Cell 3,1"
    table.cell(2, 1).text = "Cell 3,2"
    table.cell(2, 2).text = "Cell 3,3"

    doc.add_paragraph("\nFinal paragraph after the table.")

    doc.save("sample.docx")
    print("Created sample.docx")


def create_excel_fixture():
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Sheet1"
    ws1["A1"] = "Name"
    ws1["B1"] = "Age"
    ws1["C1"] = "City"
    ws1["A2"] = "Alice"
    ws1["B2"] = 30
    ws1["C2"] = "New York"
    ws1["A3"] = "Bob"
    ws1["B3"] = 25
    ws1["C3"] = "Los Angeles"
    ws1["A4"] = "Charlie"
    ws1["B4"] = 35
    ws1["C4"] = "Chicago"

    ws2 = wb.create_sheet("Sheet2")
    ws2["A1"] = "Product"
    ws2["B1"] = "Price"
    ws2["C1"] = "Quantity"
    ws2["A2"] = "Apple"
    ws2["B2"] = 1.50
    ws2["C2"] = 100
    ws2["A3"] = "Banana"
    ws2["B3"] = 0.75
    ws2["C3"] = 150

    wb.save("sample.xlsx")
    print("Created sample.xlsx")


if __name__ == "__main__":
    fixture_dir = Path(__file__).parent
    import os

    os.chdir(fixture_dir)

    create_pdf_fixture()
    create_pptx_fixture()
    create_docx_fixture()
    create_excel_fixture()

    print("\nAll fixtures created successfully!")
