import os
import tempfile
import shutil
import traceback
from pathlib import Path
from typing import List, Tuple
from flask import Blueprint, render_template, request, redirect, url_for, flash, jsonify, current_app
from werkzeug.utils import secure_filename
from gps_inter_risk.data import carregar

bp = Blueprint('email_portos', __name__)

# ====================== DADOS DAS SEGURADORAS =================================

seguradoras_dados_inter_portos = carregar("portos.json")



# ====================== FUNÇÕES AUXILIARES ====================================

def montar_corpo_html_portos(segurado, prazo, modalidade, tipo, cnpj, inicio_vigencia, fim_vigencia):
    return f"""
        <p style="font-size:15px">Prezados, boa tarde!</p>
        <p style="font-size:15px">Estamos encaminhando em anexo, solicitação para cotação do seguro de {modalidade} da <b>{segurado}</b>, juntamente com o questionário de risco.</p>
        <p style="font-size:15px">Deadline: <mark><b>{prazo}</b></mark></p>
        <p style="font-size:15px"><b>Modalidade:</b> {modalidade}</p>
        <p style="font-size:15px"><b>Tipo:</b> {tipo}</p>
        <p style="font-size:15px"><b>Segurado Original:</b> {segurado}</p>
        <p style="font-size:15px"><b>CNPJ:</b> {cnpj}</p>
        <p style="font-size:15px"><b>Vigência:</b> Das 24 horas de  {inicio_vigencia} até às 24 horas do dia {fim_vigencia}</p>
        <p style="font-size:15px">Contamos com a habitual atenção no retorno desta cotação.</p>
        <p style="font-size:15px">Em caso de informações adicionais, estamos à disposição</p>
        <p style="font-size:15px">At.,</p>
    """


def criar_emails_no_outlook_portos(
    segurado: str,
    prazo: str,
    modalidade: str,
    tipo: str,
    cnpj: str,
    inicio_vigencia: str,
    fim_vigencia: str,
    enviar_todas: bool,
    seguradoras_escolhidas: List[str],
    anexos_caminhos: List[str],
    cc_padrao: str,
) -> Tuple[int, List[str]]:
    try:
        import pythoncom
        import win32com.client as win32
    except Exception as e:
        raise RuntimeError("Instale pywin32: pip install pywin32") from e

    lista_base = seguradoras_dados_inter_portos

    if enviar_todas:
        lista_final = lista_base
    else:
        nomes_escolhidos = {(n or "").strip().upper() for n in (seguradoras_escolhidas or [])}
        lista_final = [x for x in lista_base if x["Seguradora"].strip().upper() in nomes_escolhidos]

    if not lista_final:
        return 0, ["Nenhuma seguradora selecionada/encontrada para os critérios."]

    pythoncom.CoInitialize()
    try:
        from gps_inter_risk.funcoes_auxiliares import criar_email_outlook

        corpo_html = montar_corpo_html_portos(segurado, prazo, modalidade, tipo, cnpj, inicio_vigencia, fim_vigencia)

        erros: List[str] = []
        total = 0

        for dados in lista_final:
            try:
                criar_email_outlook(
                    destinatarios=dados["Emails"],
                    assunto=f"Solicitação de Cotação - {segurado}",
                    corpo_html=corpo_html,
                    cc=cc_padrao,
                    anexos=anexos_caminhos,
                )
                total += 1
            except Exception as e:
                erros.append(f"[{dados.get('Seguradora')}] {e}")

        return total, erros

    finally:
        pythoncom.CoUninitialize()


# ====================== ROTAS =================================================

@bp.route("/envio_email_portos", methods=["GET", "POST"])
def envio_email_portos():
    if request.method == "GET":
        return render_template("email_portos.html")

    try:
        segurado = request.form.get("segurado", "").strip()
        prazo = request.form.get("prazo", "").strip()
        modalidade = request.form.get("modalidade", "").strip()
        tipo = request.form.get("tipo", "").strip()
        cnpj = request.form.get("cnpj", "").strip()
        inicio_vigencia = request.form.get("inicio_vigencia", "").strip()
        fim_vigencia = request.form.get("fim_vigencia", "").strip()
        cc_padrao = request.form.get("cc_padrao", "").strip()
        enviar_todas = bool(request.form.get("enviar_todas"))
        seguradoras_escolhidas_raw = request.form.get("seguradoras_escolhidas", "")
        seguradoras_escolhidas = [s for s in seguradoras_escolhidas_raw.split("|") if s.strip()]

        # Uploads
        tempdir = None
        anexos_caminhos = []
        if "anexos" in request.files:
            files = [f for f in request.files.getlist("anexos") if f and f.filename]
            if files:
                tempdir = tempfile.mkdtemp(prefix="gps_anx_")
                for f in files:
                    fname = secure_filename(f.filename)
                    fpath = os.path.join(tempdir, fname)
                    f.save(fpath)
                    anexos_caminhos.append(fpath)

        qtd, erros = criar_emails_no_outlook_portos(segurado, prazo, modalidade, tipo, cnpj, inicio_vigencia, fim_vigencia, enviar_todas, seguradoras_escolhidas, anexos_caminhos, cc_padrao)

        if qtd:
            flash(f"{qtd} e-mail(s) processado(s) com sucesso.", "success")
        if erros:
            for e in erros:
                flash(e, "danger")

        return redirect(url_for("email_portos.envio_email_portos"))

    except Exception as e:
        traceback.print_exc()
        flash(f"Erro inesperado: {e}", "danger")
        return redirect(url_for("email_portos.envio_email_portos"))

    finally:
        if tempdir:
            shutil.rmtree(tempdir, ignore_errors=True)


@bp.get("/seguradoras_portos")
def seguradoras_portos():
    nomes = sorted({x["Seguradora"] for x in seguradoras_dados_inter_portos})
    return jsonify({"seguradoras": nomes})
