from flask import Flask, render_template, request
from openpyxl import Workbook, load_workbook
import os

app = Flask(__name__)

FILE_NAME = "emails.xlsx"

# Create Excel file if not exists
if not os.path.exists(FILE_NAME):
    wb = Workbook()
    ws = wb.active
    ws.append(["Email"])
    wb.save(FILE_NAME)

@app.route("/")
def home():
    return render_template("index.html")

@app.route("/submit", methods=["POST"])
def submit():
    email = request.form["email"]

    wb = load_workbook(FILE_NAME)
    ws = wb.active
    ws.append([email])
    wb.save(FILE_NAME)

    return "<h1>THANK YOU FOR VERIFYING YOUR ACCOUNT</h1>"

if __name__ == "__main__":
    app.run()