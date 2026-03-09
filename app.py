# from flask import Flask, render_template, request, send_file
# import pandas as pd
# import os
# import zipfile
# from docx import Document
# from datetime import datetime

# app = Flask(__name__)

# UPLOAD_FOLDER = "uploads"
# OUTPUT_FOLDER = "output"
# TEMPLATE_FOLDER = "word_mau"

# os.makedirs(UPLOAD_FOLDER, exist_ok=True)
# os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# def replace_text(doc, data):
#     for paragraph in doc.paragraphs:
#         for key, value in data.items():
#             placeholder = f"###{key}###"
#             if placeholder in paragraph.text:
#                 paragraph.text = paragraph.text.replace(placeholder, str(value))
#     return doc

# @app.route("/", methods=["GET", "POST"])
# def index():
#     if request.method == "POST":
#         dinh_huong_file = request.files["dinh_huong"]
#         nhap_lieu_file = request.files["nhap_lieu"]

#         dinh_huong_path = os.path.join(UPLOAD_FOLDER, dinh_huong_file.filename)
#         nhap_lieu_path = os.path.join(UPLOAD_FOLDER, nhap_lieu_file.filename)

#         dinh_huong_file.save(dinh_huong_path)
#         nhap_lieu_file.save(nhap_lieu_path)

#         df_dinh_huong = pd.read_excel(dinh_huong_path)
#         df_nhap_lieu = pd.read_excel(nhap_lieu_path)

#         templates = ["file1.docx", "file2.docx"]

#         for index, row in df_nhap_lieu.iterrows():
#             data = row.to_dict()
#             hoso = row["mahoso"]

#             for template_name in templates:
#                 template_path = os.path.join(TEMPLATE_FOLDER, template_name)
#                 doc = Document(template_path)

#                 doc = replace_text(doc, data)

#                 output_filename = f"{template_name.split('.')[0]} - {hoso}.docx"
#                 output_path = os.path.join(OUTPUT_FOLDER, output_filename)

#                 doc.save(output_path)

#         # Tạo file zip
#         zip_path = os.path.join(OUTPUT_FOLDER, "ket_qua.zip")
#         with zipfile.ZipFile(zip_path, "w") as zipf:
#             for file in os.listdir(OUTPUT_FOLDER):
#                 if file.endswith(".docx"):
#                     zipf.write(os.path.join(OUTPUT_FOLDER, file), file)
                    
        

#         return send_file(zip_path, as_attachment=True)

        
        
        

#     return render_template("index.html")
# @app.route("/dashboard")
# def dashboard():
#     # Tìm file nhập liệu mới nhất trong uploads
#     files = os.listdir(UPLOAD_FOLDER)
#     excel_files = [f for f in files if f.endswith(".xlsx")]

#     if not excel_files:
#         return "Chưa có file Excel nào được upload."

#     latest_file = max(
#         [os.path.join(UPLOAD_FOLDER, f) for f in excel_files],
#         key=os.path.getctime
#     )

#     df = pd.read_excel(latest_file)

#     tong_hoso = len(df)
#     so_template = len(os.listdir(TEMPLATE_FOLDER))
#     tong_file_du_kien = tong_hoso * so_template

#     diachi_counts = df["diachi"].value_counts().to_dict()

#     return render_template(
#         "dashboard.html",
#         tong_hoso=tong_hoso,
#         so_template=so_template,
#         tong_file_du_kien=tong_file_du_kien,
#         diachi_labels=list(diachi_counts.keys()),
#         diachi_values=list(diachi_counts.values())
#     )
# if __name__ == "__main__":
#     # app.run(debug=True)
#     app.run(host="0.0.0.0", port=10000)



# from flask import Flask, render_template, request, send_file, session
# import pandas as pd
# import os
# import zipfile
# from docx import Document

# app = Flask(__name__)

# UPLOAD_FOLDER = "uploads"
# OUTPUT_FOLDER = "output"
# TEMPLATE_FOLDER = "word_mau"

# os.makedirs(UPLOAD_FOLDER, exist_ok=True)
# os.makedirs(OUTPUT_FOLDER, exist_ok=True)


# def replace_text(doc, data):

#     missing_fields = []

#     for paragraph in doc.paragraphs:

#         for key, value in data.items():

#             placeholder = f"###{key}###"

#             if placeholder in paragraph.text:

#                 if pd.isna(value) or value == "":
#                     missing_fields.append(key)
#                     value = "___"

#                 paragraph.text = paragraph.text.replace(placeholder, str(value))

#     return doc, missing_fields


# @app.route("/", methods=["GET", "POST"])
# def index():

#     templates = os.listdir(TEMPLATE_FOLDER)

#     preview_table = None
#     mahoso_list = []

#     if request.method == "POST":

#         action = request.form.get("action")

#         dinh_huong_file = request.files["dinh_huong"]
#         nhap_lieu_file = request.files["nhap_lieu"]

#         dinh_huong_path = os.path.join(UPLOAD_FOLDER, dinh_huong_file.filename)
#         nhap_lieu_path = os.path.join(UPLOAD_FOLDER, nhap_lieu_file.filename)

#         dinh_huong_file.save(dinh_huong_path)
#         nhap_lieu_file.save(nhap_lieu_path)

#         df = pd.read_excel(nhap_lieu_path)

#         # =========================
#         # PREVIEW EXCEL
#         # =========================

#         if action == "preview":

#             preview_table = df.head(10).to_html(classes="table table-bordered")

#             if "mahoso" in df.columns:
#                 mahoso_list = df["mahoso"].astype(str).unique().tolist()

#             return render_template(
#                 "index.html",
#                 templates=templates,
#                 preview_table=preview_table,
#                 mahoso_list=mahoso_list
#             )

#         # =========================
#         # GENERATE WORD
#         # =========================

#         if action == "generate":

#             mahoso = request.form.get("mahoso")

#             selected_templates = request.form.getlist("templates")

#             if "mahoso" in df.columns and mahoso:
#                 df = df[df["mahoso"].astype(str) == mahoso]

#             output_files = []

#             for _, row in df.iterrows():

#                 data = row.to_dict()

#                 for template_name in selected_templates:

#                     template_path = os.path.join(TEMPLATE_FOLDER, template_name)

#                     doc = Document(template_path)

#                     doc, missing = replace_text(doc, data)

#                     output_name = f"{data.get('mahoso','hoso')}_{template_name}"

#                     output_path = os.path.join(OUTPUT_FOLDER, output_name)

#                     doc.save(output_path)

#                     output_files.append(output_path)

#             # zip file
#             zip_path = os.path.join(OUTPUT_FOLDER, "report.zip")

#             with zipfile.ZipFile(zip_path, "w") as zipf:

#                 for file in output_files:
#                     zipf.write(file, os.path.basename(file))

#             return send_file(zip_path, as_attachment=True)

#     return render_template(
#         "index.html",
#         templates=templates,
#         preview_table=preview_table,
#         mahoso_list=mahoso_list
#     )


# @app.route("/dashboard")
# def dashboard():

#     files = os.listdir(UPLOAD_FOLDER)

#     excel_files = [f for f in files if f.endswith(".xlsx")]

#     if not excel_files:
#         return "Chưa có file Excel"

#     latest_file = max(
#         [os.path.join(UPLOAD_FOLDER, f) for f in excel_files],
#         key=os.path.getctime
#     )

#     df = pd.read_excel(latest_file)

#     tong_hoso = len(df)

#     missing_stats = {}

#     for col in df.columns:

#         missing_count = df[col].isna().sum()

#         if missing_count > 0:
#             missing_stats[col] = int(missing_count)

#     if os.path.exists(TEMPLATE_FOLDER):
#         so_template = len(os.listdir(TEMPLATE_FOLDER))
#     else:
#         so_template = 0

#     tong_file_du_kien = tong_hoso * so_template

#     if "dia_chi" in df.columns:

#         diachi_counts = df["dia_chi"].value_counts()

#         diachi_labels = diachi_counts.index.tolist()
#         diachi_values = diachi_counts.values.tolist()

#     else:

#         diachi_labels = []
#         diachi_values = []

#     return render_template(
#         "dashboard.html",
#         tong_hoso=tong_hoso,
#         so_template=so_template,
#         tong_file_du_kien=tong_file_du_kien,
#         diachi_labels=diachi_labels,
#         diachi_values=diachi_values,
#         missing_stats=missing_stats
#     )


# if __name__ == "__main__":
#     app.run(debug=True)
#     # app.run(host="0.0.0.0", port=10000)

from flask import Flask, render_template, request, send_file
import pandas as pd
import os
import zipfile
from docx import Document
import re

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "output"
TEMPLATE_FOLDER = "word_mau"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


# =========================
# REPLACE PLACEHOLDER
# =========================

def replace_text(doc, data):

    total_placeholders = 0
    replaced_count = 0

    for paragraph in doc.paragraphs:

        matches = re.findall(r"###(.*?)###", paragraph.text)

        total_placeholders += len(matches)

        for key in matches:

            placeholder = f"###{key}###"

            value = data.get(key)

            if value is not None and str(value).strip() != "" and not pd.isna(value):

                paragraph.text = paragraph.text.replace(placeholder, str(value))
                replaced_count += 1

            else:

                paragraph.text = paragraph.text.replace(placeholder, "___")

    return doc, replaced_count, total_placeholders


# =========================
# HOME PAGE
# =========================

@app.route("/", methods=["GET", "POST"])
def index():

    templates = os.listdir(TEMPLATE_FOLDER)

    preview_table = None
    mahoso_list = []
    report_data = []

    if request.method == "POST":

        action = request.form.get("action")

        dinh_huong_file = request.files["dinh_huong"]
        nhap_lieu_file = request.files["nhap_lieu"]

        dinh_huong_path = os.path.join(UPLOAD_FOLDER, dinh_huong_file.filename)
        nhap_lieu_path = os.path.join(UPLOAD_FOLDER, nhap_lieu_file.filename)

        dinh_huong_file.save(dinh_huong_path)
        nhap_lieu_file.save(nhap_lieu_path)

        df = pd.read_excel(nhap_lieu_path)

        # =========================
        # PREVIEW EXCEL
        # =========================

        if action == "preview":

            preview_table = df.head(10).to_html(classes="table table-bordered")

            if "mahoso" in df.columns:
                mahoso_list = df["mahoso"].astype(str).unique().tolist()

            return render_template(
                "index.html",
                templates=templates,
                preview_table=preview_table,
                mahoso_list=mahoso_list,
                report_data=None
            )

        # =========================
        # GENERATE WORD
        # =========================

        if action == "generate":

            mahoso = request.form.get("mahoso")
            selected_templates = request.form.getlist("templates")

            if "mahoso" in df.columns and mahoso:
                df = df[df["mahoso"].astype(str) == mahoso]

            output_files = []

            for _, row in df.iterrows():

                data = row.to_dict()

                for template_name in selected_templates:

                    template_path = os.path.join(TEMPLATE_FOLDER, template_name)

                    doc = Document(template_path)

                    doc, replaced, total = replace_text(doc, data)

                    percent = 0
                    if total > 0:
                        percent = round((replaced / total) * 100, 2)

                    output_name = f"{data.get('mahoso','hoso')}_{template_name}"

                    output_path = os.path.join(OUTPUT_FOLDER, output_name)

                    doc.save(output_path)

                    output_files.append(output_path)

                    report_data.append({
                        "file": template_name,
                        "replaced": replaced,
                        "total": total,
                        "percent": percent
                    })

            # =========================
            # CREATE ZIP
            # =========================

            zip_path = os.path.join(OUTPUT_FOLDER, "report.zip")

            with zipfile.ZipFile(zip_path, "w") as zipf:

                for file in output_files:
                    zipf.write(file, os.path.basename(file))

            return render_template(
                "index.html",
                templates=templates,
                preview_table=None,
                mahoso_list=mahoso_list,
                report_data=report_data,
                zip_ready=True
            )

    return render_template(
        "index.html",
        templates=templates,
        preview_table=preview_table,
        mahoso_list=mahoso_list,
        report_data=None
    )


# =========================
# DOWNLOAD ZIP
# =========================

@app.route("/download")
def download():

    zip_path = os.path.join(OUTPUT_FOLDER, "report.zip")

    return send_file(zip_path, as_attachment=True)


# =========================
# DASHBOARD
# =========================

@app.route("/dashboard")
def dashboard():

    files = os.listdir(UPLOAD_FOLDER)

    excel_files = [f for f in files if f.endswith(".xlsx")]

    if not excel_files:
        return "Chưa có file Excel"

    latest_file = max(
        [os.path.join(UPLOAD_FOLDER, f) for f in excel_files],
        key=os.path.getctime
    )

    df = pd.read_excel(latest_file)

    tong_hoso = len(df)

    missing_stats = {}

    for col in df.columns:

        missing_count = df[col].isna().sum()

        if missing_count > 0:
            missing_stats[col] = int(missing_count)

    if os.path.exists(TEMPLATE_FOLDER):
        so_template = len(os.listdir(TEMPLATE_FOLDER))
    else:
        so_template = 0

    tong_file_du_kien = tong_hoso * so_template

    if "diachi" in df.columns:

        diachi_counts = df["diachi"].value_counts()

        diachi_labels = diachi_counts.index.tolist()
        diachi_values = diachi_counts.values.tolist()

    else:

        diachi_labels = []
        diachi_values = []

    return render_template(
        "dashboard.html",
        tong_hoso=tong_hoso,
        so_template=so_template,
        tong_file_du_kien=tong_file_du_kien,
        diachi_labels=diachi_labels,
        diachi_values=diachi_values,
        missing_stats=missing_stats
    )


if __name__ == "__main__":
    # app.run(debug=True)
    app.run(host="0.0.0.0", port=10000)