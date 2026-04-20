"""
Interface web para o processador de lições ADP Escola Dominical.
Upload de .txt ou .docx → gera e retorna o .docx formatado.
"""

import os
import io
import tempfile
from flask import Flask, request, send_file, render_template, jsonify
from werkzeug.utils import secure_filename
from processar import parse_file, build_document

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  # 10 MB

ALLOWED_EXTENSIONS = {'txt', 'docx'}


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/modelo')
def baixar_modelo():
    modelo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '01_ENTRADA', 'MODELO-LICAO.txt')
    return send_file(modelo_path, as_attachment=True, download_name='MODELO-LICAO.txt', mimetype='text/plain')


@app.route('/processar', methods=['POST'])
def processar():
    if 'arquivo' not in request.files:
        return jsonify({'erro': 'Nenhum arquivo enviado.'}), 400

    arquivo = request.files['arquivo']

    if arquivo.filename == '':
        return jsonify({'erro': 'Nenhum arquivo selecionado.'}), 400

    if not allowed_file(arquivo.filename):
        return jsonify({'erro': 'Formato inválido. Envie um arquivo .txt ou .docx.'}), 400

    filename = secure_filename(arquivo.filename)

    with tempfile.TemporaryDirectory() as tmpdir:
        input_path = os.path.join(tmpdir, filename)
        arquivo.save(input_path)

        nome_saida = os.path.splitext(filename)[0] + '_FORMATADO.docx'
        output_path = os.path.join(tmpdir, nome_saida)

        try:
            lesson = parse_file(input_path)
            build_document(lesson, output_path)
        except Exception as e:
            return jsonify({'erro': f'Erro ao processar: {str(e)}'}), 500

        with open(output_path, 'rb') as f:
            data = f.read()

    return send_file(
        io.BytesIO(data),
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        as_attachment=True,
        download_name=nome_saida,
    )


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
