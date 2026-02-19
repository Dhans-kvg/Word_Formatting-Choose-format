# app.py (Flask)

from flask import Flask, render_template, request, send_from_directory, jsonify, url_for
from werkzeug.utils import secure_filename
from backend.formatter import format_word_document
from docx import Document  # for output validation
import os
import logging

app = Flask(__name__)

UPLOAD_FOLDER = os.path.join(app.root_path, 'uploads')
FORMATTED_FOLDER = os.path.join(app.root_path, 'formatted')

app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024  # 32 MB
ALLOWED_EXTENSIONS = {'docx'}

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(FORMATTED_FOLDER, exist_ok=True)

logging.basicConfig(level=logging.INFO)

def allowed_file(filename: str) -> bool:
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'No file uploaded'}), 400

        file = request.files['file']
        if not file or file.filename == '':
            return jsonify({'error': 'No file selected'}), 400

        if not allowed_file(file.filename):
            return jsonify({'error': 'Unsupported file type. Only .docx is allowed.'}), 400

        # Read font selections (optional in your current HTML; add inputs if needed)
        font_name = request.form.get('fontName') or 'Calibri'
        font_size_str = request.form.get('fontSize') or '12'
        try:
            base_font_size = float(font_size_str)
        except ValueError:
            return jsonify({'error': 'Invalid font size.'}), 400

        filename = secure_filename(file.filename)
        input_path = os.path.join(UPLOAD_FOLDER, filename)
        file.save(input_path)

        # Use a consistent output name to avoid overwriting and to be predictable
        output_filename = f"{os.path.splitext(filename)[0]}_formatted.docx"
        output_path = os.path.join(FORMATTED_FOLDER, output_filename)

        # Run formatter; let it raise exceptions on failure
        message = format_word_document(
            input_path=input_path,
            output_path=output_path,
            base_font_name=font_name,
            base_font_size=base_font_size
        )

        # Validate output exists and is readable
        if not os.path.exists(output_path):
            return jsonify({'error': 'Formatting completed but output file not found.'}), 500

        try:
            # Try to open the saved docx to ensure it’s not corrupted
            Document(output_path)
        except Exception as e:
            app.logger.exception('Output file is not a valid .docx')
            # Clean up invalid file
            try:
                os.remove(output_path)
            except Exception:
                pass
            return jsonify({'error': f'Formatted file is invalid: {str(e)}'}), 500

        download_url = url_for('download_file', filename=output_filename)
        return jsonify({
            'message': message or 'Document formatted successfully!',
            'downloadPath': download_url
        }), 200

    except Exception as e:
        app.logger.exception('Unhandled server error during upload/format')
        return jsonify({'error': f'Formatting failed: {str(e)}'}), 500

@app.route('/download/<path:filename>', methods=['GET'])
def download_file(filename):
    full_path = os.path.join(FORMATTED_FOLDER, filename)
    if not os.path.exists(full_path):
        return jsonify({'error': 'File not found'}), 404
    return send_from_directory(FORMATTED_FOLDER, filename, as_attachment=True)

if __name__ == '__main__':
    # Optional: disable reloader to avoid double execution on some environments
    app.run(debug=True, use_reloader=False)
