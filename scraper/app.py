from pathlib import Path
from typing import List

import pandas as pd
from flask import Flask, render_template, request, send_file, abort

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"

app = Flask(__name__)


def list_excels() -> List[Path]:
    if not OUTPUT_DIR.exists():
        return []
    return sorted(OUTPUT_DIR.glob("*.xlsx"))


@app.get("/")
def index():
    files = [f.name for f in list_excels()]
    return render_template("index.html", files=files)


@app.get("/file/<filename>")
def view_file(filename: str):
    file_path = OUTPUT_DIR / filename
    if not file_path.exists() or file_path.suffix.lower() != ".xlsx":
        abort(404)
    try:
        excel = pd.ExcelFile(file_path)
        sheets = excel.sheet_names
    except Exception:
        abort(500)
    return render_template("file.html", filename=filename, sheets=sheets)


@app.get("/file/<filename>/<sheet>")
def view_sheet(filename: str, sheet: str):
    file_path = OUTPUT_DIR / filename
    if not file_path.exists() or file_path.suffix.lower() != ".xlsx":
        abort(404)
    # pagination
    try:
        page = int(request.args.get("page", "1"))
        per_page = int(request.args.get("per_page", "50"))
    except ValueError:
        page, per_page = 1, 50
    start = (page - 1) * per_page
    end = start + per_page
    try:
        df = pd.read_excel(file_path, sheet_name=sheet)
    except Exception:
        abort(404)
    total_rows = len(df)
    data = df.iloc[start:end].to_dict(orient="records")
    columns = list(df.columns)
    return render_template(
        "sheet.html",
        filename=filename,
        sheet=sheet,
        columns=columns,
        rows=data,
        page=page,
        per_page=per_page,
        total_rows=total_rows,
    )


@app.get("/download/<filename>/<sheet>.csv")
def download_sheet_csv(filename: str, sheet: str):
    file_path = OUTPUT_DIR / filename
    if not file_path.exists() or file_path.suffix.lower() != ".xlsx":
        abort(404)
    try:
        df = pd.read_excel(file_path, sheet_name=sheet)
    except Exception:
        abort(404)
    tmp_csv = OUTPUT_DIR / f"{file_path.stem}_{sheet}.csv"
    df.to_csv(tmp_csv, index=False)
    return send_file(tmp_csv, as_attachment=True, download_name=tmp_csv.name)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)


