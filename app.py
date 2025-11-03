import os
from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
from generate import create_ppt_from_txt

app = Flask(__name__)
CORS(app)

UPLOAD_FOLDER = "uploads"
GENERATED_FOLDER = "generated"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(GENERATED_FOLDER, exist_ok=True)


@app.route("/upload", methods=["POST"])
def upload_files():
    """Uploads multiple .txt files to the uploads folder"""
    if 'files' not in request.files:
        return jsonify({"error": "No files uploaded"}), 400

    files = request.files.getlist("files")
    uploaded_files = []

    for file in files:
        if file.filename.endswith(".txt"):
            save_path = os.path.join(UPLOAD_FOLDER, file.filename)
            file.save(save_path)
            uploaded_files.append(file.filename)
        else:
            return jsonify({"error": "Only .txt files are allowed"}), 400

    return jsonify({
        "message": "Files uploaded successfully",
        "files": uploaded_files
    }), 200


@app.route("/generate", methods=["POST"])
def generate_ppt():
    """Generate PowerPoint presentation from uploaded .txt files"""
    try:
        pptx_filename = os.path.join(GENERATED_FOLDER, "slides_generated.pptx")
        create_ppt_from_txt(UPLOAD_FOLDER, pptx_filename)
        return jsonify({
            "message": "Presentation generated successfully",
            "file_path": pptx_filename
        }), 200
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download", methods=["GET"])
def download_ppt():
    """Optional endpoint to download generated PPT"""
    pptx_filename = os.path.join(GENERATED_FOLDER, "slides_generated.pptx")
    if not os.path.exists(pptx_filename):
        return jsonify({"error": "File not found. Please generate first."}), 404
    return send_file(pptx_filename, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True)
