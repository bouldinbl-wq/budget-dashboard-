"""
app.py
======
Flask web server for the ZHBC Budget Analysis Dashboard.
"""

import os
import time
import uuid
import tempfile

from flask import Flask, request, jsonify, send_file, render_template

from budget_analysis import (
    parse_pdf,
    build_analysis_result,
    generate_docx_report,
    auto_detect_period,
    get_period_label,
    MONTH_NAMES,
)

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 64 * 1024 * 1024  # 64 MB upload limit

# ── Temporary report store ────────────────────────────────────────────────────
# Maps token -> {'path': str, 'expires': float, 'filename': str}
_reports: dict = {}


def _cleanup():
    """Remove expired temp report files."""
    now = time.time()
    stale = [k for k, v in _reports.items() if v['expires'] < now]
    for k in stale:
        try:
            os.unlink(_reports[k]['path'])
        except OSError:
            pass
        _reports.pop(k, None)


# ── Routes ────────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    periods      = auto_detect_period()
    period_label = get_period_label(periods)
    month_name   = MONTH_NAMES[periods - 1]
    return render_template('index.html',
                           periods=periods,
                           period_label=period_label,
                           month_name=month_name)


@app.route('/analyze', methods=['POST'])
def analyze():
    """
    Accepts a multipart PDF upload.
    Returns JSON with analysis data + a download token for the .docx report.
    """
    if 'pdf' not in request.files:
        return jsonify({'error': 'No file uploaded.'}), 400

    pdf_file = request.files['pdf']
    if not pdf_file.filename.lower().endswith('.pdf'):
        return jsonify({'error': 'Please upload a PDF file.'}), 400

    # Save uploaded PDF to a temp file
    tmp_fd, pdf_path = tempfile.mkstemp(suffix='.pdf')
    os.close(tmp_fd)
    try:
        pdf_file.save(pdf_path)
    except Exception as e:
        os.unlink(pdf_path)
        return jsonify({'error': f'Could not save file: {e}'}), 500

    try:
        periods     = auto_detect_period()
        departments = parse_pdf(pdf_path)

        if not departments:
            return jsonify({
                'error': 'No budget data found. Make sure you uploaded the correct Detail Ledger PDF.'
            }), 400

        # Build JSON result for the dashboard
        result = build_analysis_result(departments, periods)

        # Generate .docx and keep it for download
        _cleanup()
        docx_fd, docx_path = tempfile.mkstemp(suffix='.docx')
        os.close(docx_fd)
        generate_docx_report(departments, periods, docx_path)

        token = str(uuid.uuid4())
        month_name = MONTH_NAMES[periods - 1]
        _reports[token] = {
            'path':     docx_path,
            'expires':  time.time() + 3600,  # available for 1 hour
            'filename': f'Budget_Analysis_Report_{month_name}2026.docx',
        }

        result['download_token'] = token
        return jsonify(result)

    except Exception as e:
        return jsonify({'error': str(e)}), 500

    finally:
        try:
            os.unlink(pdf_path)
        except OSError:
            pass


@app.route('/download/<token>')
def download(token):
    """Download the pre-generated .docx by token."""
    _cleanup()
    report = _reports.get(token)
    if not report or not os.path.exists(report['path']):
        return jsonify({'error': 'Report not found or expired. Please re-upload your PDF.'}), 404

    return send_file(
        report['path'],
        as_attachment=True,
        download_name=report['filename'],
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    )


# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
