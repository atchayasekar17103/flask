from flask import Flask, jsonify, request, send_file, send_from_directory
from flask_cors import CORS
import pandas as pd
import io
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import os

# ---------- Flask Setup ----------
app = Flask(__name__)
CORS(app)

# Adjust file path for Vercel deployment
FILE_PATH = os.path.join(os.path.dirname(__file__), "..", "Smart_Procurement_Products.xlsx")

# ---------- Load Excel ----------
def load_all_sheets():
    try:
        all_sheets = pd.read_excel(FILE_PATH, sheet_name=None)
        df_list = []
        for name, sheet in all_sheets.items():
            sheet["Category"] = name
            df_list.append(sheet)
        df = pd.concat(df_list, ignore_index=True)
        df = df.fillna("")
        return df
    except Exception as e:
        print("Error loading Excel:", e)
        return pd.DataFrame()

df = load_all_sheets()

# ---------- Serve Frontend ----------
@app.route("/")
def serve_home():
    # Loads your frontend HTML file
    return send_from_directory(os.path.join(os.path.dirname(__file__), "..", "frontend"), "index.html")

# ---------- Search ----------
@app.route("/search", methods=["GET"])
def search():
    query = request.args.get("query", "").strip().lower()
    if not query:
        return jsonify([])

    try:
        results = df[df.apply(lambda row: row.astype(str).str.lower().str.contains(query).any(), axis=1)]
        if results.empty:
            return jsonify([])

        # Sort by Smart Score descending (if available)
        if "Smart Score (1-10)" in results.columns:
            results["Smart Score (1-10)"] = pd.to_numeric(results["Smart Score (1-10)"], errors="coerce").fillna(0)
            results = results.sort_values(by="Smart Score (1-10)", ascending=False)

        return jsonify(results.to_dict(orient="records"))
    except Exception as e:
        print("Search error:", e)
        return jsonify({"error": str(e)}), 500


# ---------- Helper Functions ----------
def set_table_borders(table):
    tbl = table._element
    tblBorders = OxmlElement("w:tblBorders")
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        border_el = OxmlElement("w:" + border_name)
        border_el.set(qn("w:val"), "single")
        border_el.set(qn("w:sz"), "6")
        border_el.set(qn("w:space"), "0")
        border_el.set(qn("w:color"), "000000")
        tblBorders.append(border_el)
    tbl.tblPr.append(tblBorders)


def shade_header(cell, color="E6E6E6"):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), color)
    cell._tc.get_or_add_tcPr().append(shading)


# ---------- Report ----------
@app.route("/report", methods=["POST"])
def report():
    data = request.get_json(force=True)
    if not data or not isinstance(data, list):
        return jsonify({"error": "No valid data received"}), 400

    df_data = pd.DataFrame(data).fillna("")
    

    # Remove empty rows
    if "Product Name" in df_data.columns:
        df_data = df_data[df_data["Product Name"].astype(str).str.strip() != ""]
    if df_data.empty:
        return jsonify({"error": "No valid product data"}), 400

    # Detect category
    category = df_data.iloc[0].get("Category", "").strip()
    if not category:
        category = df_data.iloc[0].get("Product Name", "Smart Procurement").split()[0]
    report_name = f"{category}_Report.docx"

    # Sort & rank
    if "Smart Score (1-10)" in df_data.columns:
        df_data["Smart Score (1-10)"] = pd.to_numeric(df_data["Smart Score (1-10)"], errors="coerce").fillna(0)
    df_data = df_data.sort_values(by="Smart Score (1-10)", ascending=False).reset_index(drop=True)
    df_data["Rank"] = range(1, len(df_data) + 1)

    best = df_data.iloc[0].to_dict()

    # ---------- Create Word Report ----------
    doc = Document()
    doc.add_heading(f"{category} Comparison Report", level=0)
    doc.add_paragraph()

    # 1️⃣ Best Product
    doc.add_heading(f"1. Best {category}", level=1)
    bold_fields = [
        ("Product Name:", best.get("Product Name", "N/A")),
        ("Vendor:", best.get("Vendor / Enterprise", "N/A")),
        ("Brand:", best.get("Brand", "N/A")),
        ("Delivery Time (Days):", best.get("Delivery Time (Days)", "N/A")),
        ("IT3 Compliant:", best.get("IT3 Compliant", "N/A")),
        ("Specs:", best.get("Main Specs", "N/A")),
        ("Score:", best.get("Smart Score (1-10)", "N/A")),
    ]
    for label, value in bold_fields:
        p = doc.add_paragraph()
        run_label = p.add_run(label + " ")
        run_label.bold = True
        p.add_run(str(value))
    doc.add_paragraph()

    # 2️⃣ Reasons
    doc.add_heading("2. Reasons for Selection", level=1)
    doc.add_paragraph("1. Highest Smart Score among compared products.")
    doc.add_paragraph("2. Competitive price for given specifications.")
    doc.add_paragraph("3. Reliable brand and favorable delivery time.")
    doc.add_paragraph()

    # 3️⃣ All Products
    doc.add_heading("3. All Matched Products", level=1)
    columns = ["Product Name", "Vendor / Enterprise", "Main Specs", "Smart Score (1-10)", "Rank"]
    columns = [c for c in columns if c in df_data.columns]

    table = doc.add_table(rows=1, cols=len(columns))
    set_table_borders(table)

    # Header row
    hdr_cells = table.rows[0].cells
    for i, col in enumerate(columns):
        shade_header(hdr_cells[i])
        p = hdr_cells[i].paragraphs[0]
        run = p.add_run(col)
        run.bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Add data rows
    for _, row in df_data.iterrows():
        cells = table.add_row().cells
        for i, col in enumerate(columns):
            val = str(row.get(col, "")).strip()
            p = cells[i].paragraphs[0]
            p.add_run(val)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # 4️⃣ Summary
    doc.add_heading("4. Summary", level=1)
    doc.add_paragraph(f"Total Products Compared: {len(df_data)}")
    doc.add_paragraph("Report generated automatically by Smart Procurement System.")

    # ---------- Save ----------
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    return send_file(
        buf,
        as_attachment=True,
        download_name=report_name,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


if __name__ == "__main__":
    app.run(debug=True)
