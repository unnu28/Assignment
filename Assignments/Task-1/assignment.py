import fitz
import openpyxl
from openpyxl.styles import Font, Alignment

pdf_path = "0000-SC-A-57854_2.pdf"
output_excel = "extracted_tags.xlsx"

doc = fitz.open(pdf_path)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Detected Tags"

headers = ["Seq No", "Page No", "Tag Text"]
ws.append(headers)


header_font = Font(bold=True, color="000000")  
header_align = Alignment(horizontal="center", vertical="center")

for cell in ws[1]:

    cell.font = header_font
    cell.alignment = header_align

seq_no = 1

for page_index, page in enumerate(doc, start=1):
    drawings = page.get_drawings()
    text_blocks = page.get_text("blocks")

    for d in drawings:
        for item in d["items"]:
            if item[0] == "re":  
                rect = fitz.Rect(item[1])
                text_inside = []
                for b in text_blocks:
                    text_rect = fitz.Rect(b[:4])
                    if rect.contains(text_rect):
                        text_inside.append(b[4].strip())

                if text_inside:
                    tag_text = " ".join(text_inside)
                    ws.append([seq_no, page_index, tag_text])
                    seq_no += 1

for col in ws.columns:
    max_length = 0
    col_letter = col[0].column_letter
    for cell in col:
        if cell.value:
            max_length = max(max_length, len(str(cell.value)))
    ws.column_dimensions[col_letter].width = max_length + 3

wb.save(output_excel)
print(f" Extraction complete. Tags saved to '{output_excel}' with highlighted headers.")
