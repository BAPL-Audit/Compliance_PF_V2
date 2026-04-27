"""Flask Web App for Compliance Document Extractor"""
import os, uuid, shutil
from datetime import datetime
from flask import Flask, request, render_template, send_file, jsonify
from werkzeug.utils import secure_filename
from compliance_extractor import extract_pdf, generate_excel, process_pdfs, fmt_date

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'outputs'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_files():
    if 'files[]' not in request.files:
        return jsonify({'error': 'No files uploaded'}), 400
    files = request.files.getlist('files[]')
    if not files or all(f.filename == '' for f in files):
        return jsonify({'error': 'No files selected'}), 400

    sid = str(uuid.uuid4())
    sfolder = os.path.join(app.config['UPLOAD_FOLDER'], sid)
    os.makedirs(sfolder, exist_ok=True)

    pdf_paths, fnames = [], []
    for f in files:
        if f and f.filename.lower().endswith('.pdf'):
            fn = secure_filename(f.filename)
            fp = os.path.join(sfolder, fn)
            f.save(fp)
            pdf_paths.append(fp)
            fnames.append(fn)

    if not pdf_paths:
        return jsonify({'error': 'No valid PDF files'}), 400

    out_fn = f"Compliance_Extract_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    out_path = os.path.join(app.config['OUTPUT_FOLDER'], out_fn)

    results, errors = [], []
    for i, p in enumerate(pdf_paths):
        try:
            data = extract_pdf(p)
            results.append(data)
        except Exception as e:
            errors.append({'file': fnames[i], 'error': str(e)})

    if results:
        generate_excel(results, out_path)

    shutil.rmtree(sfolder, ignore_errors=True)

    # Serialize dates for JSON
    serialized = []
    for r in results:
        sr = {}
        for k, v in r.items():
            if isinstance(v, datetime):
                sr[k] = v.strftime('%d-%b-%Y')
            else:
                sr[k] = v
        serialized.append(sr)

    resp = {
        'success': len(results) > 0,
        'total_files': len(pdf_paths),
        'processed': len(results),
        'failed': len(errors),
        'results': serialized,
        'errors': errors
    }
    if results:
        resp['download_url'] = f'/download/{out_fn}'
        resp['output_file'] = out_fn
    return jsonify(resp)

@app.route('/download/<filename>')
def download_file(filename):
    fp = os.path.join(app.config['OUTPUT_FOLDER'], filename)
    if os.path.exists(fp):
        return send_file(fp, as_attachment=True)
    return jsonify({'error': 'File not found'}), 404

if __name__ == '__main__':
    print("=" * 50)
    print("Compliance Extractor — http://localhost:5000")
    print("=" * 50)
    app.run(host='0.0.0.0', port=5000, debug=True)
