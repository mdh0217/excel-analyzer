import os
import uuid
import threading
from flask import Flask, request, jsonify, render_template, send_file
from dotenv import load_dotenv
from io import BytesIO
import analyzer

load_dotenv()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

ALLOWED_EXTENSIONS = {".xlsx", ".xls", ".csv"}
_cache: dict = {}


def _allowed(filename: str) -> bool:
    return os.path.splitext(filename)[1].lower() in ALLOWED_EXTENSIONS


def _delete_later(path: str, delay: int = 600):
    def _run():
        import time; time.sleep(delay)
        try: os.remove(path)
        except FileNotFoundError: pass
    threading.Thread(target=_run, daemon=True).start()


def _friendly_error(e: Exception) -> str:
    msg = str(e).lower()
    if "encoding" in msg or "codec" in msg:
        return "파일 인코딩 문제입니다. UTF-8 또는 한글(CP949) 형식으로 저장된 파일을 업로드해주세요."
    if "empty" in msg or "비어있" in msg:
        return "파일에 데이터가 없습니다. 내용이 있는 시트를 선택하거나, 데이터가 있는 파일을 업로드해주세요."
    if "no sheet" in msg or "sheet" in msg:
        return "시트를 불러올 수 없습니다. 올바른 엑셀 파일인지 확인해주세요."
    if "지원하지 않는" in msg:
        return str(e)
    return f"분석 중 오류가 발생했습니다. 파일 형식과 데이터를 확인해주세요. ({str(e)[:120]})"


@app.route("/")
def index():
    return render_template("index.html")


# ── 1단계: 파일 업로드 → 시트 목록 반환 ─────────────────────────────

@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"success": False, "error": "파일이 없습니다."}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"success": False, "error": "파일명이 없습니다."}), 400
    if not _allowed(file.filename):
        return jsonify({"success": False, "error": "xlsx, xls, csv 파일만 업로드 가능합니다."}), 400

    ext = os.path.splitext(file.filename)[1].lower()
    file_id = str(uuid.uuid4())
    save_path = os.path.join(UPLOAD_FOLDER, f"{file_id}{ext}")

    try:
        file.save(save_path)
        info = analyzer.get_file_info(save_path)
        _cache[file_id] = {"path": save_path, "result": None}
        _delete_later(save_path)
        return jsonify({
            "success": True,
            "file_id": file_id,
            "sheets": info["sheets"],
            "is_multi_sheet": info["is_multi_sheet"],
        })
    except Exception as e:
        try: os.remove(save_path)
        except FileNotFoundError: pass
        return jsonify({"success": False, "error": _friendly_error(e)}), 500


# ── 2단계: 시트 선택 → 컬럼 감지 결과 반환 ──────────────────────────

@app.route("/columns", methods=["POST"])
def columns():
    data = request.get_json()
    file_id    = data.get("file_id")
    sheet_name = data.get("sheet_name")

    cached = _cache.get(file_id)
    if not cached:
        return jsonify({"success": False, "error": "파일을 찾을 수 없습니다. 다시 업로드해주세요."}), 404

    try:
        df = analyzer.load_sheet(cached["path"], sheet_name)
        df = analyzer._preprocess_df(df)

        if not len(df):
            return jsonify({"success": False,
                            "error": "이 시트에는 데이터가 없습니다. 다른 시트를 선택해주세요."}), 400

        col_info = analyzer.detect_column_types_with_confidence(df)
        return jsonify({
            "success": True,
            "rows": len(df),
            "columns": [
                {
                    "name":       col,
                    "type":       info["type"],
                    "confidence": info["confidence"],
                    "samples":    info["samples"],
                }
                for col, info in col_info.items()
            ],
        })
    except Exception as e:
        return jsonify({"success": False, "error": _friendly_error(e)}), 500


# ── 3단계: 컬럼 확인 후 분석 실행 ────────────────────────────────────

@app.route("/analyze", methods=["POST"])
def analyze():
    data = request.get_json()
    file_id        = data.get("file_id")
    sheet_name     = data.get("sheet_name")
    column_mapping = data.get("column_mapping", {})  # {col_name: type_string}

    cached = _cache.get(file_id)
    if not cached:
        return jsonify({"success": False, "error": "파일을 찾을 수 없습니다. 다시 업로드해주세요."}), 404

    try:
        result = analyzer.analyze_data(cached["path"], sheet_name, column_mapping or None)
        _cache[file_id]["result"] = result
        result["file_id"] = file_id
        return jsonify(result)
    except Exception as e:
        return jsonify({"success": False, "error": _friendly_error(e)}), 500


# ── 차트 상세 데이터 (기간·날짜 필터) ─────────────────────────────────

@app.route("/chart-data/<file_id>")
def chart_data(file_id: str):
    cached = _cache.get(file_id)
    if not cached or not cached.get("result"):
        return jsonify({"error": "분석 결과를 찾을 수 없습니다."}), 404
    chart_key  = request.args.get("chart_key", "")
    period     = request.args.get("period", "day")
    start_date = request.args.get("start_date") or None
    end_date   = request.args.get("end_date") or None
    try:
        result = analyzer.get_chart_data(
            cached["path"], cached["result"]["detected"],
            chart_key, period, start_date, end_date,
        )
        return jsonify(result)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── 차트 엑셀 내보내기 ───────────────────────────────────────────────

@app.route("/chart-export/<file_id>", methods=["POST"])
def chart_export(file_id: str):
    if not _cache.get(file_id):
        return jsonify({"error": "분석 결과를 찾을 수 없습니다."}), 404
    body   = request.get_json(silent=True) or {}
    labels = body.get("labels", [])
    data   = body.get("data", [])
    title  = body.get("title", "차트 데이터")
    try:
        excel_bytes = analyzer.export_chart_to_excel(labels, data, title)
        return send_file(
            BytesIO(excel_bytes),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=f"{title}.xlsx",
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── 분석 결과 다운로드 ───────────────────────────────────────────────

@app.route("/download/<file_id>")
def download(file_id: str):
    cached = _cache.get(file_id)
    if not cached or not cached.get("result"):
        return jsonify({"error": "분석 결과를 찾을 수 없습니다. 다시 업로드하고 분석해주세요."}), 404

    try:
        excel_bytes = analyzer.export_to_excel(cached["result"], cached["path"])
        return send_file(
            BytesIO(excel_bytes),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="분석결과.xlsx",
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("경고: ANTHROPIC_API_KEY가 설정되지 않았습니다.")
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
