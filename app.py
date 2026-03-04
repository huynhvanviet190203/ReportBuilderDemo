from flask import Flask, render_template, request, send_file
import pandas as pd
import os
import zipfile
from docx import Document
from datetime import datetime

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "output"
TEMPLATE_FOLDER = "word_mau"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

def replace_text(doc, data):
    for paragraph in doc.paragraphs:
        for key, value in data.items():
            placeholder = f"###{key}###"
            if placeholder in paragraph.text:
                paragraph.text = paragraph.text.replace(placeholder, str(value))
    return doc

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        dinh_huong_file = request.files["dinh_huong"]
        nhap_lieu_file = request.files["nhap_lieu"]

        dinh_huong_path = os.path.join(UPLOAD_FOLDER, dinh_huong_file.filename)
        nhap_lieu_path = os.path.join(UPLOAD_FOLDER, nhap_lieu_file.filename)

        dinh_huong_file.save(dinh_huong_path)
        nhap_lieu_file.save(nhap_lieu_path)

        df_dinh_huong = pd.read_excel(dinh_huong_path)
        df_nhap_lieu = pd.read_excel(nhap_lieu_path)

        templates = ["file1.docx", "file2.docx"]

        for index, row in df_nhap_lieu.iterrows():
            data = row.to_dict()
            hoso = row["mahoso"]

            for template_name in templates:
                template_path = os.path.join(TEMPLATE_FOLDER, template_name)
                doc = Document(template_path)

                doc = replace_text(doc, data)

                output_filename = f"{template_name.split('.')[0]} - {hoso}.docx"
                output_path = os.path.join(OUTPUT_FOLDER, output_filename)

                doc.save(output_path)

        # Tạo file zip
        zip_path = os.path.join(OUTPUT_FOLDER, "ket_qua.zip")
        with zipfile.ZipFile(zip_path, "w") as zipf:
            for file in os.listdir(OUTPUT_FOLDER):
                if file.endswith(".docx"):
                    zipf.write(os.path.join(OUTPUT_FOLDER, file), file)
                    
        

        return send_file(zip_path, as_attachment=True)

        
        
        

    return render_template("index.html")
@app.route("/dashboard")
def dashboard():
    # Tìm file nhập liệu mới nhất trong uploads
    files = os.listdir(UPLOAD_FOLDER)
    excel_files = [f for f in files if f.endswith(".xlsx")]

    if not excel_files:
        return "Chưa có file Excel nào được upload."

    latest_file = max(
        [os.path.join(UPLOAD_FOLDER, f) for f in excel_files],
        key=os.path.getctime
    )

    df = pd.read_excel(latest_file)

    tong_hoso = len(df)
    so_template = len(os.listdir(TEMPLATE_FOLDER))
    tong_file_du_kien = tong_hoso * so_template

    diachi_counts = df["diachi"].value_counts().to_dict()

    return render_template(
        "dashboard.html",
        tong_hoso=tong_hoso,
        so_template=so_template,
        tong_file_du_kien=tong_file_du_kien,
        diachi_labels=list(diachi_counts.keys()),
        diachi_values=list(diachi_counts.values())
    )
if __name__ == "__main__":
    # app.run(debug=True)
    app.run(host="0.0.0.0", port=10000)