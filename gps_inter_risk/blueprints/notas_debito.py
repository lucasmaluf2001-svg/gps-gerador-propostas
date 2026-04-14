import os
import math
import shutil
import tempfile
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
import pandas as pd
from flask import Blueprint, render_template, request, redirect, url_for, flash, send_file, current_app

bp = Blueprint('notas_debito', __name__)


# ====================== FUNÇÕES AUXILIARES ====================================

def norm(x):
    if x is None:
        return ""
    if isinstance(x, float) and math.isnan(x):
        return ""
    if isinstance(x, pd.Timestamp):
        return x.to_pydatetime()
    try:
        import numpy as np
        if isinstance(x, np.generic):
            return x.item()
    except Exception:
        pass
    s = str(x)
    if s.strip().lower() in ("nan", "nat", "none"):
        return ""
    return x


def is_blank(x):
    x = norm(x)
    return x is None or str(x).strip() == ""


def formatar_moeda_notas_de_debito(valor: float, moeda: str) -> str:
    if moeda == "USD":
        return f"US$ {valor:,.2f}"
    elif moeda == "BRL":
        return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    else:
        return f"{moeda} {valor:,.2f}"


def gerar_pdf_com_excel(modelo_path: str, valores: dict, esconder_linha20: bool) -> BytesIO:
    """
    Abre o modelo ORIGINAL no Excel, preenche as células via COM e exporta PDF.
    Isso preserva logo/imagens/shapes do template.
    """
    import pythoncom
    import win32com.client as win32

    tmpdir = tempfile.mkdtemp()
    excel = None
    try:
        pythoncom.CoInitialize()

        xlsx_temp = os.path.abspath(os.path.join(tmpdir, "modelo_temp.xlsx"))
        shutil.copy2(str(modelo_path), xlsx_temp)

        pdf_path = os.path.abspath(os.path.join(tmpdir, "temp.pdf"))

        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb_excel = excel.Workbooks.Open(xlsx_temp)
        ws_excel = wb_excel.Worksheets("MODELO PT")

        ws_excel.Range("C7").Value = valores["ressegurador"]
        ws_excel.Range("D12").Value = valores["seguradora"]
        ws_excel.Range("D13").Value = valores["segurado"]
        ws_excel.Range("D15").Value = valores["tipo"]
        ws_excel.Range("C23").Value = valores["tipo"]
        ws_excel.Range("D16").Value = valores["ref_lider"]

        if esconder_linha20:
            ws_excel.Rows(20).Hidden = True
            ws_excel.Range("D17").Value = ""
        else:
            ws_excel.Rows(20).Hidden = False
            ws_excel.Range("D17").Value = valores["ref_cosseguro"]

        ws_excel.Range("D18").Value = valores["data_ocorrencia"]
        ws_excel.Range("D19").Value = valores["percentual_resseguro"]
        ws_excel.Range("D20").Value = valores["cambio"]
        ws_excel.Range("D22").Value = valores["moeda"]
        ws_excel.Range("D23").Value = valores["valor_debito"]
        ws_excel.Range("E23").Value = valores["valor_recuperar"]
        ws_excel.Range("E25").Value = valores["valor_recuperar"]
        ws_excel.Range("D14").Value = valores["periodo_cobertura"]

        excel.CalculateFullRebuild()

        wb_excel.ExportAsFixedFormat(0, pdf_path)
        wb_excel.Close(False)

        with open(pdf_path, "rb") as f:
            return BytesIO(f.read())

    finally:
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass

        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

        shutil.rmtree(tmpdir, ignore_errors=True)


# ====================== ROTAS =================================================

@bp.route('/notas_debito', methods=['GET', 'POST'])
def notas_debito():
    if request.method == 'GET':
        return render_template("notas_debito.html")

    if 'pagamentos_marine' not in request.files or 'contratos' not in request.files:
        flash('Envie os dois arquivos: Pagamentos Marine e Contratos.', 'danger')
        return redirect(url_for('notas_debito.notas_debito'))

    file_pagamentos_marine = request.files['pagamentos_marine']
    file_contratos = request.files['contratos']

    if not file_pagamentos_marine.filename or not file_contratos.filename:
        flash('Selecione ambos os arquivos.', 'danger')
        return redirect(url_for('notas_debito.notas_debito'))

    valor_carta = request.form.get('carta_inter')
    if not valor_carta or not str(valor_carta).strip():
        flash('Informe o número da carta no formulário.', 'danger')
        return redirect(url_for('notas_debito.notas_debito'))
    valor_carta = str(valor_carta).strip()

    allowed = ('.xls', '.xlsx')
    if not (file_pagamentos_marine.filename.lower().endswith(allowed) and
            file_contratos.filename.lower().endswith(allowed)):
        flash('Tipo de arquivo não permitido. Envie .xls ou .xlsx.', 'danger')
        return redirect(url_for('notas_debito.notas_debito'))

    try:
        df = pd.read_excel(file_pagamentos_marine, sheet_name="Account")

        col = df.columns[0]
        serie_norm = (
            df[col]
            .astype(str)
            .str.strip()
            .str.replace(r'\.0+$', '', regex=True)
        )
        resultado = df[serie_norm == valor_carta]

        if resultado.empty:
            flash(f'Nenhuma linha encontrada para o valor {valor_carta}.', 'danger')
            return redirect(url_for('notas_debito.notas_debito'))

        modelo_path = current_app.config['CAMINHO_PASTA_NOTAS_DE_DEBITO'] / "MODELO NOTA DE RECUPERAÇÃO RESSEGURO.xlsx"

        output_files = []

        for i, row in resultado.iterrows():
            ressegurador = norm(row.iloc[13])
            seguradora   = norm(row.iloc[6])
            segurado     = norm(row.iloc[1])
            tipo         = norm(row.iloc[9])
            ref_lider    = norm(row.iloc[4])
            ref_cosseguro= norm(row.iloc[5])
            data_ocorrencia = norm(row.iloc[3])
            percentual_resseguro = float(norm(row.iloc[14]) or 0)
            moeda        = norm(row.iloc[10])
            cambio = norm(row.iloc[11])
            valor_debito = float(norm(row.iloc[12]) or 0)

            inicio_vigencia = pd.to_datetime(row.iloc[21], errors="coerce")
            final_vigencia  = pd.to_datetime(row.iloc[22], errors="coerce")

            inicio_str = inicio_vigencia.strftime("%d/%m/%Y") if not pd.isna(inicio_vigencia) else ""
            final_str  = final_vigencia.strftime("%d/%m/%Y")  if not pd.isna(final_vigencia)  else ""

            valor_recuperar = valor_debito * percentual_resseguro

            valor_debito_fmt    = formatar_moeda_notas_de_debito(valor_debito, moeda)
            valor_recuperar_fmt = formatar_moeda_notas_de_debito(valor_recuperar, moeda)

            valores = {
                "ressegurador": ressegurador,
                "seguradora": seguradora,
                "segurado": segurado,
                "tipo": tipo,
                "ref_lider": ref_lider,
                "ref_cosseguro": ref_cosseguro,
                "data_ocorrencia": data_ocorrencia,
                "percentual_resseguro": percentual_resseguro,
                "moeda": moeda,
                "cambio": cambio,
                "valor_debito": valor_debito_fmt,
                "valor_recuperar": valor_recuperar_fmt,
                "periodo_cobertura": f"{inicio_str} - {final_str}",
            }

            esconder_l20 = is_blank(ref_cosseguro)

            output = gerar_pdf_com_excel(modelo_path, valores, esconder_l20)
            output.seek(0)

            filename = f"nota_{i}_{str(seguradora).strip().replace('/', '_')}.pdf"
            output_files.append((filename, output))

        if len(output_files) == 1:
            nome, arquivo = output_files[0]
            return send_file(
                arquivo,
                as_attachment=True,
                download_name=nome,
                mimetype="application/pdf"
            )

        zip_buffer = BytesIO()
        with ZipFile(zip_buffer, 'w') as zipf:
            for nome, arquivo in output_files:
                zipf.writestr(nome, arquivo.getvalue())
        zip_buffer.seek(0)

        return send_file(
            zip_buffer,
            as_attachment=True,
            download_name="notas_debito.zip",
            mimetype="application/zip"
        )

    except Exception as e:
        current_app.logger.error('Erro nas Notas de Débito: %s', e, exc_info=True)
        flash(f'Ocorreu um erro ao processar os arquivos: {e}', 'danger')
        return redirect(url_for('notas_debito.notas_debito'))
