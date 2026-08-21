from flask import Flask, render_template, request, send_file, jsonify
import pandas as pd
import os
import uuid
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100 MB total request

UPLOAD_DIR = "uploads"
OUTPUT_DIR = "outputs"
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

ALLOWED_EXTENSIONS = {"xlsx", "xls"}

def allowed(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS

def normalize_column(col):
    """Normalize headers for matching while preserving original display names."""
    return " ".join(str(col).strip().lower().replace("_", " ").replace("-", " ").split())

def read_excel(path):
    ext = path.rsplit(".", 1)[1].lower()
    return pd.read_excel(path, engine="openpyxl" if ext == "xlsx" else "xlrd")

def consolidate(files):
    frames = []
    all_display_cols = []
    normalized_map = {}

    for path, original_name in files:
        df = read_excel(path)
        df = df.dropna(how="all")
        df.columns = [str(c).strip() for c in df.columns]

        # Build normalized-column mapping.
        rename_map = {}
        for c in df.columns:
            n = normalize_column(c)
            if n not in normalized_map:
                normalized_map[n] = c
                all_display_cols.append(c)
            rename_map[c] = n

        df = df.rename(columns=rename_map)
        df["_source_file"] = original_name
        frames.append(df)

    master = pd.concat(frames, ignore_index=True, sort=False)

    # Convert normalized headers back to representative display headers.
    final_map = {k: v for k, v in normalized_map.items()}
    final_map["_source_file"] = "Source File"
    master = master.rename(columns=final_map)

    # Put Source File at the end.
    cols = [c for c in master.columns if c != "Source File"] + ["Source File"]
    master = master[cols]

    # Remove fully empty columns.
    master = master.dropna(axis=1, how="all")

    # Duplicate detection: exact duplicate rows excluding Source File.
    data_cols = [c for c in master.columns if c != "Source File"]
    duplicate_mask = master.duplicated(subset=data_cols, keep="first") if data_cols else pd.Series(False, index=master.index)

    return master, int(duplicate_mask.sum())

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/merge", methods=["POST"])
def merge():
    uploaded = request.files.getlist("files")

    if len(uploaded) < 2:
        return jsonify({"error": "Please upload at least 2 Excel files."}), 400

    valid = [f for f in uploaded if f and f.filename and allowed(f.filename)]
    if len(valid) < 2:
        return jsonify({"error": "Please upload at least 2 valid .xlsx or .xls files."}), 400

    job_id = uuid.uuid4().hex
    job_dir = os.path.join(UPLOAD_DIR, job_id)
    os.makedirs(job_dir, exist_ok=True)

    saved = []
    try:
        for f in valid:
            safe = secure_filename(f.filename)
            path = os.path.join(job_dir, safe)
            f.save(path)
            saved.append((path, f.filename))

        master, duplicates = consolidate(saved)

        output_path = os.path.join(OUTPUT_DIR, f"Master_Data_{job_id}.xlsx")
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            master.to_excel(writer, index=False, sheet_name="Master Data")

            # Add a file summary sheet.
            summary = (
                master.groupby("Source File", dropna=False)
                .size()
                .reset_index(name="Records")
                .sort_values("Records", ascending=False)
            )
            summary.to_excel(writer, index=False, sheet_name="File Summary")

        preview = master.head(100).fillna("").astype(str).to_dict(orient="records")
        columns = list(master.columns)

        return jsonify({
            "success": True,
            "job_id": job_id,
            "files": len(valid),
            "records": len(master),
            "columns": len(columns),
            "duplicates": duplicates,
            "columns_list": columns,
            "preview": preview,
            "download": f"/download/{job_id}"
        })
    except Exception as e:
        return jsonify({"error": f"Could not process the files: {str(e)}"}), 500

@app.route("/download/<job_id>")
def download(job_id):
    path = os.path.join(OUTPUT_DIR, f"Master_Data_{job_id}.xlsx")
    if not os.path.exists(path):
        return "File not found", 404
    return send_file(path, as_attachment=True, download_name="Master_Data.xlsx")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
