import os
import uuid
import threading
from flask import Flask, request, jsonify, render_template, send_file
from dotenv import load_dotenv
from io import BytesIO
import analyzer

load_dotenv()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB

UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

ALLOWED_EXTENSIONS = {".xlsx", ".xls", ".csv"}
_analysis_cache: dict = {}


def allowed_file(filename: str) -> bool:
    return os.path.splitext(filename)[1].lower() in ALLOWED_EXTENSIONS


def delete_file_later(path: str, delay: int = 300):
    def _delete():
        import time
        time.sleep(delay)
        try:
            os.remove(path)
        except FileNotFoundError:
            pass
    threading.Thread(target=_delete, daemon=True).start()


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"success": False, "error": "파일이 없습니다."}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"success": False, "error": "파일명이 없습니다."}), 400

    if not allowed_file(file.filename):
        return jsonify({"success": False, "error": "xlsx, xls, csv 파일만 업로드 가능합니다."}), 400

    ext = os.path.splitext(file.filename)[1].lower()
    file_id = str(uuid.uuid4())
    save_path = os.path.join(UPLOAD_FOLDER, f"{file_id}{ext}")

    try:
        file.save(save_path)
        result = analyzer.analyze_data(save_path)
        _analysis_cache[file_id] = {"result": result, "path": save_path}
        result["file_id"] = file_id
        delete_file_later(save_path, delay=600)
        return jsonify(result)
    except Exception as e:
        try:
            os.remove(save_path)
        except FileNotFoundError:
            pass
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/download/<file_id>")
def download(file_id: str):
    cached = _analysis_cache.get(file_id)
    if not cached:
        return jsonify({"error": "분석 결과를 찾을 수 없습니다. 다시 업로드해주세요."}), 404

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
        print("경고: ANTHROPIC_API_KEY가 설정되지 않았습니다. .env 파일을 확인하세요.")
    app.run(debug=True, port=5000)
