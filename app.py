import os
import zipfile
from io import BytesIO

from flask import Flask, render_template, request, send_file

from converter import build_workbook_from_programs, load_programs_from_zip

app = Flask(__name__)


@app.get('/')
def index():
    return render_template('index.html')


@app.post('/convert')
def convert():
    if 'zip_file' not in request.files:
        return 'No file uploaded', 400

    files = request.files.getlist('zip_file')
    if not files or all(not file.filename for file in files):
        return 'No file selected', 400

    programs = []
    base_name = 'programs'
    language = (request.form.get('language') or 'sl').strip().lower()

    for uploaded in files:
        if not uploaded.filename:
            continue
        name = uploaded.filename.lower()
        if name.endswith('.zip'):
            uploaded.stream.seek(0)
            programs.extend(load_programs_from_zip(uploaded.stream))
            base_name = os.path.splitext(uploaded.filename)[0] or base_name
        elif name.endswith('.j'):
            uploaded.stream.seek(0)
            content = uploaded.stream.read().decode('utf-8')
            import json
            programs.append(json.loads(content))
            base_name = os.path.splitext(uploaded.filename)[0] or base_name
        else:
            return 'Please upload .zip or .j files', 400

    if not programs:
        return 'No valid program files found', 400

    output = BytesIO()
    build_workbook_from_programs(programs, output=output, base_name=base_name, language=language)
    output.seek(0)
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'{base_name}.xlsx',
    )


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
