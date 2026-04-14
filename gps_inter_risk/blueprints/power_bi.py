from flask import Blueprint, render_template, request, redirect, url_for, flash, send_file, current_app
import numpy as np
import pandas as pd
from werkzeug.utils import secure_filename
from io import BytesIO

bp = Blueprint('power_bi', __name__)


@bp.route('/power_bi', methods=['GET', 'POST'])
def power_bi():
    if request.method == 'GET':
        return render_template("power_bi_resseguros.html")

    # Verificar se ambos os arquivos foram enviados
    if 'base_rab' not in request.files or 'base_inter' not in request.files:
        flash('Envie os dois arquivos: BASE RAB e BASE INTER.', 'danger')
        return redirect(url_for('power_bi.power_bi'))

    file_rab = request.files['base_rab']
    file_inter = request.files['base_inter']

    # Verificar nomes
    if not file_rab.filename or not file_inter.filename:
        flash('Selecione ambos os arquivos.', 'danger')
        return redirect(url_for('power_bi.power_bi'))

    # Checar extensões
    allowed = ('.xls', '.xlsx')
    if not (file_rab.filename.lower().endswith(allowed) and file_inter.filename.lower().endswith(allowed)):
        flash('Tipo de arquivo não permitido. Envie .xls ou .xlsx.', 'danger')
        return redirect(url_for('power_bi.power_bi'))

    try:
        # ---------- PROCESSA BASE RAB ----------
        df = pd.read_excel(file_rab, header=1)
        df = df.iloc[1:]  # Retira a primeira linha

        # Mantém colunas
        colunas_para_manter = [
            'DS_MODELO', 'NM_FABRICANTE', 'SG_UF', 'UF_OPERADOR',
            'CD_CATEGORIA', 'CD_TIPO', 'CD_CLS', 'MARCA'
        ]
        df = df[colunas_para_manter]

        # Renomeia
        novos_nomes = {
            'DS_MODELO': 'Modelo',
            'NM_FABRICANTE': 'Fabricante',
            'SG_UF': 'UF_segurado',
            'UF_OPERADOR': 'UF_operador',
            'MARCA': 'Identificador'
        }
        df = df.rename(columns=novos_nomes)

        # Filtros de modelo
        modelos_validos = [
            "EMB-202", "EMB-201A", "EMB-202A", "AT-502B", "A188B", "EMB-201", "EMB-203",
            "AT-402B", "PA-25-235", "PA-25-260", "AT-402A", "AT-502A", "T188C", "S2R-H80",
            "PA-36-300", "EMB-200", "S-2R", "AT-802A", "EMB-200A", "S2R-T34", "A188A",
            "AT-401B", "AT-401", "PA-36-375", "A188", "AT-602", "PA-18", "AT-502",
            "M18B", "AT-802", "G-164A", "M18A", "R44 II", "R44", "A-9B", "AT-504",
            "G-164", "PZL-106BT-601", "47G-2", "206B", "47G-5", "8GCBC", "GA200",
            "269A", "269B", "47D1", "AT-503A", "GA200C", "R22", "R66", "S2R-T660","525C", "YMF",
            "S2R-510", "PA-46-500TP"
        ]
        df = df[df["Modelo"].isin(modelos_validos)].reset_index(drop=True)

        # Filtros de fabricante
        fabricantes_validos = [
            "EMBRAER-NEIVA", "AIR TRACTOR", "CESSNA AIRCRAFT", "PIPER AIRCRAFT",
            "THRUSH AIRCRAFT", "AYRES CORPORATION", "LAVIASA", "PZL-MIELEC",
            "ROBINSON HELICOPTER", "CHINCUL SACAIFI", "AG-CAT CORPORATION",
            "BELL HELICOPTER", "AIRCRAFT PARTS", "PZL-OKECIE", "GIPPSLAND",
            "BELLANCA AIRCRAFT", "HUGHES HELICOPTER", "NEIVA", "EMBRAER", "TEXTRON AVIATION", "THE WACO AIRCRAFT COMPANY"
        ]
        df = df[df["Fabricante"].isin(fabricantes_validos)].reset_index(drop=True)

        # ---------- LÊ E PREPARA BASE INTER (coluna C sem "-") ----------
        inter = pd.read_excel(file_inter, header=0)
        if inter.shape[1] < 3:
            flash('A BASE INTER precisa ter pelo menos 3 colunas para usar a Coluna C.', 'danger')
            return redirect(url_for('power_bi.power_bi'))

        col_c = (
            inter.iloc[:, 2]
            .astype(str)
            .str.replace('-', '', regex=False)
            .str.strip()
        )
        set_inter = set(col_c.dropna().tolist())

        # ---------- COMPARA COM Identificador DA RAB ----------
        ident_norm = (
            df['Identificador']
            .astype(str)
            .str.replace('-', '', regex=False)
            .str.strip()
        )
        df['Presente_BASE_INTER'] = np.where(ident_norm.isin(set_inter), 'SIM', 'NÃO')

        # ---------- GERA EXCEL EM MEMÓRIA E DEVOLVE ----------
        output = BytesIO()
        df.to_excel(output, index=False)
        output.seek(0)

        base_nome = secure_filename(file_rab.filename).rsplit('.', 1)[0]
        filename = f"modificado_{base_nome}.xlsx"

        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        current_app.logger.error('Erro no Power BI: %s', e, exc_info=True)
        flash(f'Ocorreu um erro ao processar os arquivos: {e}', 'danger')
        return redirect(url_for('power_bi.power_bi'))
