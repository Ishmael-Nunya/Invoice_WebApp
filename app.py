# app.py
import json
import os
from flask import Flask, render_template, request, send_file, redirect, url_for
import os
from invoice_processor import process_invoice
TRACKER_FILE = "invoice_tracker.json"

def load_invoice_tracker():
    if not os.path.exists(TRACKER_FILE):
        return {"last_prefix": "JE/INV/2025/01", "last_number": 0}
    with open(TRACKER_FILE, "r") as f:
        return json.load(f)

def save_invoice_tracker(data):
    with open(TRACKER_FILE, "w") as f:
        json.dump(data, f, indent=4)

app = Flask(__name__, static_folder='static', template_folder='templates')
UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "output"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

@app.route("/", methods=["GET", "POST"])
def index():
    message = None
    if request.method == "POST":
        uploaded_file = request.files.get("file")
        uploader = request.form.get("uploader", "Anonymous")
        prefix = request.form.get("prefix", "").strip()  # new line to capture custom prefix
        tracker = load_invoice_tracker()
        suggested_prefix = tracker.get("last_prefix", "")
        next_number = str(tracker.get("last_number", 0) + 1).zfill(4)
        return render_template("index.html", suggested_prefix=suggested_prefix, next_number=next_number)

        output_file, log_info = process_invoice(
            save_path,
            uploader_name=uploader,
            output_base_dir=OUTPUT_FOLDER,
            custom_prefix=prefix  # pass the prefix to the processor
        )
        # Update tracker after successful invoice generation
        tracker = load_invoice_tracker()
        tracker["last_prefix"] = prefix if prefix else log_info.get("invoice_prefix", tracker["last_prefix"])
        tracker["last_number"] = log_info.get("last_invoice_number", tracker["last_number"])
        save_invoice_tracker(tracker)


        if not uploaded_file or uploaded_file.filename == "":
            message = "❌ No file selected. Please choose your DDR File.xlsx file."
            return render_template("index.html", message=message)
        # Save uploaded
        save_path = os.path.join(UPLOAD_FOLDER, uploaded_file.filename)
        uploaded_file.save(save_path)
        try:
            output_file, log_info = process_invoice(save_path, uploader_name=uploader, output_base_dir=OUTPUT_FOLDER)
            # render results with download link
            return render_template("result.html", file_path=output_file, log_info=log_info)
        except Exception as e:
            message = f"⚠️ Error processing file: {e}"
            return render_template("index.html", message=message)

    return render_template("index.html", message=message)

@app.route("/download")
def download():
    # filename is passed as query param ?path=
    path = request.args.get('path')
    if path and os.path.exists(path):
        return send_file(path, as_attachment=True)
    return redirect(url_for('index'))

if __name__ == "__main__":
    # debug True for local testing (turn off in production)
    app.run(host='127.0.0.1', port=5000, debug=True)
