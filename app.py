from flask import Flask, render_template, request, jsonify
from openpyxl import Workbook, load_workbook
import os

app = Flask(name)

EXCEL_FILE = "student_ijara.xlsx"

HEADERS = [
    "Passport_ID", "FISH", "Telefon", "Yonalish",
    "Ijara_turi", "Kvartira_odam_soni",
    "Uy_egasi_FISH", "Uy_egasi_telefon",
    "Isitish_tozalangan_sana", "Isitish_turi",
    "Yotoqxona_xona", "Manzil",
    "Latitude", "Longitude"
]

def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.append(HEADERS)
        wb.save(EXCEL_FILE)

def id_exists(passport_id):
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == passport_id:
            return True
    return False

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/submit", methods=["POST"])
def submit():
    init_excel()
    data = request.json

    passport_id = data.get("passport_id")
    if id_exists(passport_id):
        return jsonify({"status": "error", "message": "Bu ID bilan oldin to‘ldirilgan"})

    wb = load_workbook(EXCEL_FILE)
    ws = wb.active

    ws.append([
        passport_id,
        data.get("fish"),
        data.get("telefon"),
        data.get("yonalish"),
        data.get("ijara_turi"),
        data.get("kv_odam"),
        data.get("uy_egasi"),
        data.get("uy_egasi_tel"),
        data.get("isitish_sana"),
        data.get("isitish_turi"),
        data.get("xona"),
        data.get("manzil"),
        data.get("lat"),
        data.get("lon")
    ])

    wb.save(EXCEL_FILE)

    return jsonify({"status": "ok"})

if name == "main":
    init_excel()
    app.run(host="0.0.0.0", port=5000)