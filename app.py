from flask import Flask, render_template, request, redirect, url_for, send_file, flash, session, after_this_request
import pandas as pd
from datetime import datetime
from difflib import get_close_matches
import os
import io
import tempfile
import uuid

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "dev-secret-key")

EXPECTED_COLUMNS = {
    'DT Final': None,
    'Hora Final': None,
    'Ord.Producao': None,
    'Des.Operacao': None,
    'Nome Funcion': None
}


def read_csv_safely(file_stream):
    try:
        return pd.read_csv(file_stream, sep=';', encoding='utf-8')
    except Exception:
        file_stream.seek(0)
        return pd.read_csv(file_stream, sep=';', encoding='latin-1')


def process_csv(file_stream):
    try:
        df = read_csv_safely(file_stream)
        df.columns = df.columns.str.strip().str.replace('\xa0', ' ', regex=False)
    except Exception as e:
        raise ValueError(f"Erro ao carregar arquivo: {e}")

    matched_columns = {key: None for key in EXPECTED_COLUMNS.keys()}

    for expected in matched_columns:
        possible = get_close_matches(expected, df.columns, n=1, cutoff=0.6)
        if possible:
            matched_columns[expected] = possible[0]
        else:
            raise ValueError(f"Não foi possível localizar uma coluna semelhante a '{expected}'")

    try:
        dt_col = matched_columns['DT Final']
        hr_col = matched_columns['Hora Final']
        df['Timestamp Final'] = pd.to_datetime(
            df[dt_col].astype(str) + ' ' + df[hr_col].astype(str),
            errors='coerce',
            format='%d/%m/%Y %H:%M'
        )
    except Exception as e:
        raise ValueError(f"Erro ao converter data/hora: {e}")

    df = df.dropna(subset=['Timestamp Final'])

    df_sorted = df.sort_values(
        by=[matched_columns['Ord.Producao'], 'Timestamp Final']
    )

    last_appointments = df_sorted.groupby(matched_columns['Ord.Producao']).last().reset_index()

    cols_output = [
        matched_columns['Ord.Producao'],
        matched_columns['Des.Operacao'],
        matched_columns['Nome Funcion'],
        matched_columns['DT Final'],
        matched_columns['Hora Final']
    ]

    result = last_appointments[cols_output]

    # Prepare details for display
    details = []
    for _, row in result.iterrows():
        details.append({
            'ordem_producao': row[matched_columns['Ord.Producao']],
            'operacao': row[matched_columns['Des.Operacao']],
            'funcionario': row[matched_columns['Nome Funcion']],
            'data_final': row[matched_columns['DT Final']],
            'hora_final': row[matched_columns['Hora Final']]
        })

    return result, details, matched_columns


@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('Nenhum arquivo enviado.')
            return redirect(url_for('index'))
        file = request.files['file']
        if file.filename == '':
            flash('Nenhum arquivo selecionado.')
            return redirect(url_for('index'))
        try:
            result_df, details, matched_columns = process_csv(file)
            # Save to a temporary file and store path in session
            tmp_fd, tmp_path = tempfile.mkstemp(suffix='.xlsx')
            os.close(tmp_fd)
            result_df.to_excel(tmp_path, index=False)
            session['excel_path'] = tmp_path
            session['download_name'] = (os.path.splitext(file.filename)[0] or 'resultado') + '_ultimo_apontamento.xlsx'
            return render_template(
                'result.html',
                details=details,
                columns=[
                    matched_columns['Ord.Producao'],
                    matched_columns['Des.Operacao'],
                    matched_columns['Nome Funcion'],
                    matched_columns['DT Final'],
                    matched_columns['Hora Final']
                ],
                rows=result_df.values.tolist(),
            )
        except Exception as e:
            flash(str(e))
            return redirect(url_for('index'))

    return render_template('index.html')


@app.route('/download', methods=['GET'])
def download():
    excel_path = session.get('excel_path')
    download_name = session.get('download_name', 'resultado_ultimo_apontamento.xlsx')
    if not excel_path or not os.path.exists(excel_path):
        flash('Nenhum resultado para baixar. Envie um arquivo primeiro.')
        return redirect(url_for('index'))

    @after_this_request
    def cleanup(response):
        try:
            if os.path.exists(excel_path):
                os.remove(excel_path)
        except Exception:
            pass
        session.pop('excel_path', None)
        session.pop('download_name', None)
        return response

    return send_file(
        excel_path,
        as_attachment=True,
        download_name=download_name,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=True)