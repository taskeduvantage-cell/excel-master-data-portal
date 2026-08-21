# Excel Master Data Consolidator

A login-free online portal that accepts 2 or more Excel files and consolidates them into one Master Excel file.

## Features
- Multiple `.xlsx` / `.xls` uploads
- Drag & drop UI
- Automatic column matching (case/space/underscore/hyphen tolerant)
- Handles different column order
- Adds missing columns as blank
- Keeps extra columns
- Adds `Source File`
- Exact duplicate detection
- Master Data preview
- File Summary worksheet
- Download Master Excel
- No login required

## Run locally

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
python app.py
```

Open `http://localhost:5000`.

## Deploy online

This project includes `render.yaml` for Render.

1. Create a GitHub repository and upload all project files.
2. Create a new Web Service on Render and connect the repository.
3. Render will use `render.yaml` or the build/start commands above.
4. Open the generated public URL.

## Important production note

The current version uses local temporary storage on the web server. For a production deployment where uploaded files must persist reliably across restarts or multiple server instances, replace local storage with object storage such as S3-compatible storage and add automatic cleanup/retention.
