"""
PPT/PPTX 转 PDF Web 服务
通过 macOS PowerPoint + AppleScript 进行原生转换
"""

import os
import subprocess
import tempfile
import uuid

from flask import Flask, request, jsonify, send_file, render_template

app = Flask(__name__)

UPLOAD_DIR = os.path.join(tempfile.gettempdir(), "ppt2pdf_uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)


def convert_ppt_to_pdf(input_path: str, output_path: str) -> str:
    safe_input = input_path.replace("\\", "\\\\").replace('"', '\\"')
    safe_output = output_path.replace("\\", "\\\\").replace('"', '\\"')

    script = f'''
set inputFile to POSIX file "{safe_input}"
set outputFile to POSIX file "{safe_output}"

tell application "Microsoft PowerPoint"
    launch
    open inputFile
    delay 1
    if exists active presentation then
        set activePres to active presentation
        save activePres in outputFile as save as PDF
        close activePres saving no
    else
        error "无法打开演示文稿"
    end if
end tell
'''

    result = subprocess.run(
        ["osascript", "-e", script],
        capture_output=True, text=True, timeout=120,
    )

    if result.returncode != 0:
        raise RuntimeError(f"PowerPoint 转换失败：{result.stderr.strip()}")

    if not os.path.exists(output_path):
        raise RuntimeError("转换完成但未生成 PDF 文件，请确认 PowerPoint 已安装。")

    return output_path


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/convert", methods=["POST"])
def convert():
    if "file" not in request.files:
        return jsonify({"error": "未选择文件"}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"error": "未选择文件"}), 400

    ext = file.filename.rsplit(".", 1)[-1].lower()
    if ext not in ("ppt", "pptx"):
        return jsonify({"error": "仅支持 .ppt / .pptx 文件"}), 400

    uid = uuid.uuid4().hex[:8]
    safe_name = f"{uid}_{file.filename}"
    input_path = os.path.join(UPLOAD_DIR, safe_name)
    output_path = os.path.join(UPLOAD_DIR, safe_name.rsplit(".", 1)[0] + ".pdf")
    pdf_download_name = file.filename.rsplit(".", 1)[0] + ".pdf"

    file.save(input_path)

    try:
        convert_ppt_to_pdf(input_path, output_path)
        return send_file(
            output_path,
            mimetype="application/pdf",
            as_attachment=True,
            download_name=pdf_download_name,
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        for p in (input_path, output_path):
            try:
                if os.path.exists(p):
                    os.remove(p)
            except OSError:
                pass


if __name__ == "__main__":
    print("🚀 PPT 转 PDF 服务已启动：http://127.0.0.1:5000")
    app.run(host="127.0.0.1", port=5000, debug=True)
