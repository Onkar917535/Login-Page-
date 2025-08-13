from flask import Flask, render_template, request
import openpyxl
import os

app = Flask(__name__)

# Excel file name
excel_file = "onkar.xlsx"

# Create Excel file if not exists
if not os.path.exists(excel_file):
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.append(["Name", "Email", "Password"])
    wb.save(excel_file)

@app.route("/", methods=["GET", "POST"])
def signin():
    if request.method == "POST":
        name = request.form["name"]
        email = request.form["email"]
        password = request.form["password"]

        # Save to Excel
        wb = openpyxl.load_workbook(excel_file)
        sheet = wb.active
        sheet.append([name, email, password])
        wb.save(excel_file)

        return "✅ Information saved to Excel!"
    return render_template("signin.html")

if __name__ == "__main__":
    app.run(debug=True)
