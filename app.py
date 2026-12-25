from flask import Flask, request, send_file
from openpyxl import load_workbook, Workbook
from io import BytesIO
app = Flask(__name__)

@app.route("/")
def home():
    return """
    <h1>Excel Report</h1>
    <form action="/upload" method="post" enctype="multipart/form-data">
        <input type="file" name="file">
        <button type="submit">Create Report</button>
    </form>
    """
@app.route("/upload", methods=["POST"])
def upload():
    file = request.files["file"]
    wb = load_workbook(file)
    ws = wb.active
    total = 0
    products = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        amount = row[1] * row[2]
        total += amount
        products[row[0]] = products.get(row[0], 0) + amount
    top = max(products, key=products.get)
    global REPORT
    REPORT = (total, top, products[top])
    link = "<br><a href='/download'>Download Excel Report</a>"
    return link + "<h1>Report</h1>" + "<h2>Total: " + str(total) + "</h2>" + "<h2>Top: " + top + " ("+ str(products[top]) + ")</h2>" + '<a href="/">Back</a>'

@app.route("/download")
def download():
 total, top, top_amount = REPORT
 wb = Workbook()
 ws = wb.active
 ws.append(["Total", total])
 ws.append(["Top Product", top])
 ws.append(["Top Amount", top_amount])
 file = BytesIO()
 wb.save(file)
 file.seek(0)
 return send_file(file, as_attachment=True, download_name="report.xlsx")
app.run(debug=True)

