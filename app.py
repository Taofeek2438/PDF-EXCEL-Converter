
from flask import Flask, request, send_file
import pdfplumber
import pytesseract
from pdf2image import convert_from_path
import openpyxl
import os
from io import BytesIO

app = Flask(__name__)
pytesseract.pytesseract.tesseract_cmd = r'C:\Users\Bolaji.Adekola\AppData\Local\Programs\Tesseract-OCR\tesseract.exe'  # Adjust this path

@app.route('/convert', methods=['POST'])
def upload():
    file = request.files['file']
    pdf_path = f'temp_{file.filename}'
    file.save(pdf_path)

    wb = openpyxl.Workbook()
    ws = wb.active

    try:
        tables_extracted = False
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                table = page.extract_table()
                if table:
                    for row in table:
                        ws.append(row)
                    tables_extracted = True

        # If no tables found, fallback to OCR
        if not tables_extracted:
            images = convert_from_path(pdf_path)
            row = 1
            for img in images:
                text = pytesseract.image_to_string(img)
                lines = text.split('\n')
                for line in lines:
                    if line.strip():
                        ws.cell(row=row, column=1, value=line.strip())
                        row += 1

        # Save Excel to memory
        output = BytesIO()
        wb.save(output)
        output.seek(0)

        os.remove(pdf_path)
        return send_file(output, download_name='output.xlsx', as_attachment=True)
    except Exception as e:
        os.remove(pdf_path)
        return {"error": str(e)}, 500

if __name__ == '__main__':
    app.run(debug=True, port=5000)

