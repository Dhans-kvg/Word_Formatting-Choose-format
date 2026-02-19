# app.py (Flask)

from flask import Flask, render_template, request, send_from_directory, jsonify, url_for
from werkzeug.utils import secure_filename
from backend.update import format_word_document as format_multilevel
from backend.formatter import format_word_document as format_standard
from docx import Document  # for output validation
import os
import logging
import shutil  # NEW: for directory cleanup
from threading import Lock  # OPTIONAL: for concurrency safety

app = Flask(__name__)

UPLOAD_FOLDER = os.path.join(app.root_path, 'uploads')
FORMATTED_FOLDER = os.path.join(app.root_path, 'formatted')

app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024  # 32 MB
ALLOWED_EXTENSIONS = {'docx'}

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(FORMATTED_FOLDER, exist_ok=True)

logging.basicConfig(level=logging.INFO)

# OPTIONAL: prevent race conditions if multiple uploads happen at the same time
cleanup_lock = Lock()

def allowed_file(filename: str) -> bool:
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def clear_folder(path: str) -> None:
    """
    Delete all files and subdirectories inside 'path' without deleting 'path' itself.
    """
    try:
        if not os.path.isdir(path):
            app.logger.warning(f"Cleanup skipped; not a directory: {path}")
            return
        for entry in os.listdir(path):
            full_path = os.path.join(path, entry)
            try:
                if os.path.isfile(full_path) or os.path.islink(full_path):
                    os.remove(full_path)
                elif os.path.isdir(full_path):
                    shutil.rmtree(full_path)
            except Exception:
                app.logger.warning(f"Failed to delete: {full_path}", exc_info=True)
        app.logger.info(f"Cleared folder: {path}")
    except Exception:
        app.logger.exception(f"Unexpected error while clearing folder: {path}")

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

        # Read font selections
        font_name = request.form.get('fontName') or 'Calibri'
        font_size_str = request.form.get('fontSize') or '12'
        try:
            base_font_size = float(font_size_str)
        except ValueError:
            return jsonify({'error': 'Invalid font size.'}), 400

        # Read format type (standard or multilevel)
        format_type = request.form.get('formatType', 'standard').lower()
        if format_type not in ['standard', 'multilevel']:
            return jsonify({'error': 'Invalid format type. Choose "standard" or "multilevel".'}), 400

        filename = secure_filename(file.filename)
        input_path = os.path.join(UPLOAD_FOLDER, filename)

        # --- Cleanup step: clear 'uploads' and 'formatted' before saving new file ---
        # Wrap in a lock to avoid conflicts if multiple uploads occur simultaneously.
        with cleanup_lock:
            clear_folder(UPLOAD_FOLDER)
            clear_folder(FORMATTED_FOLDER)

            # Now save the new file
            file.save(input_path)

        # Use a consistent output name
        output_filename = f"{os.path.splitext(filename)[0]}_formatted_{format_type}.docx"
        output_path = os.path.join(FORMATTED_FOLDER, output_filename)

        # Select formatter
        formatter_function = format_standard if format_type == 'standard' else format_multilevel

        # Run formatter
        message = formatter_function(
            input_path=input_path,
            output_path=output_path,
            base_font_name=font_name,
            base_font_size=base_font_size
        )

        # Validate output exists and is readable
        if not os.path.exists(output_path):
            return jsonify({'error': 'Formatting completed but output file not found.'}), 500

        try:
            Document(output_path)
        except Exception as e:
            app.logger.exception('Output file is not a valid .docx')
            try:
                os.remove(output_path)
            except Exception:
                pass
            return jsonify({'error': f'Formatted file is invalid: {str(e)}'}), 500

        download_url = url_for('download_file', filename=output_filename)
        return jsonify({
            'message': message or f'Document formatted successfully using {format_type} format!',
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
    app.run(debug=True, use_reloader=False)