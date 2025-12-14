import pdfplumber
from openpyxl import Workbook

def pdf_tables_to_excel(pdf_path, excel_path):
    wb = Workbook()
    # Remove default empty sheet
    wb.remove(wb.active)

    with pdfplumber.open(pdf_path) as pdf:
        sheet_count = 1
        for i, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables()

            for table in tables:
                # Add a new sheet per table
                ws = wb.create_sheet(title=f"Table_{sheet_count}_P{page.page_number}")
                for row in table:
                    ws.append(row)
                sheet_count += 1

    wb.save(excel_path)


if __name__ == "__main__":
    pdf_file = "sample-tables.pdf"      # Path to your PDF
    excel_file = "output.xlsx"   # Path to save Excel
    pdf_tables_to_excel(pdf_file, excel_file)
    print("Done! Tables extracted into multiple sheets:", excel_file)
