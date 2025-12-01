import os
import tempfile

from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename

# Import your existing function
from Warranty import generate_warranty

app = Flask(__name__)

# Simple HTML template (no separate templates folder needed)
FORM_HTML = """
<!doctype html>
<html>
<head>
  <title>Sunlectric Warranty Generator</title>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <style>
    body { font-family: Arial, sans-serif; max-width: 600px; margin: 20px auto; }
    h1 { font-size: 1.4rem; }
    label { display:block; margin-top: 1rem; }
    button { margin-top: 1.5rem; padding: 0.6rem 1.2rem; font-size: 1rem; }
  </style>
</head>
<body>
  <h1>Sunlectric Warranty PDF Generator</h1>
  <form method="post" enctype="multipart/form-data">
    <label>
      Invoice PDF:
      <input type="file" name="invoice" accept="application/pdf" required>
    </label>
    <label>
      Serials File (Excel / CSV):
      <input type="file" name="serials"
             accept=".xlsx,.xls,.csv,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,text/csv"
             required>
    </label>
    <button type="submit">Generate Warranty PDF</button>
  </form>
</body>
</html>
"""


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "GET":
        # Show upload form
        return FORM_HTML

    # Handle form submit (POST)
    if "invoice" not in request.files or "serials" not in request.files:
        return "Missing files", 400

    invoice_file = request.files["invoice"]
    serials_file = request.files["serials"]

    if invoice_file.filename == "" or serials_file.filename == "":
        return "Please select both files.", 400

    # Use a temporary directory for this request
    tmpdir = tempfile.mkdtemp(prefix="sunlectric_")

    # Save uploaded files to temp paths
    invoice_path = os.path.join(tmpdir, secure_filename(invoice_file.filename))
    serials_path = os.path.join(tmpdir, secure_filename(serials_file.filename))

    invoice_file.save(invoice_path)
    serials_file.save(serials_path)

    # Call your existing function, but tell it to use tmpdir for the output
    try:
        out_path = generate_warranty(invoice_path, serials_path, output_dir=tmpdir)
    except Exception as e:
        # In a real app you might log this
        return f"Error generating warranty: {e}", 500

    # Send the resulting PDF as a download
    return send_file(
        out_path,
        as_attachment=True,
        download_name=os.path.basename(out_path),
        mimetype="application/pdf",
    )


if __name__ == "__main__":
    # Local development only. For production, a proper WSGI server will be used.
    app.run(host="0.0.0.0", port=5000, debug=True)
