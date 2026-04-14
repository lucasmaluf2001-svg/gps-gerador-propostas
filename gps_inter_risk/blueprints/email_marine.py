import os
import tempfile
import shutil
import traceback
from pathlib import Path
from typing import List, Tuple
from flask import Blueprint, render_template, request, redirect, url_for, flash, jsonify, current_app
from werkzeug.utils import secure_filename
from gps_inter_risk.data import carregar

bp = Blueprint('email_marine', __name__)

# ====================== DADOS DAS SEGURADORAS =================================

seguradoras_dados_inter_marine_casco = carregar("marine.json")



# ====================== FUNÇÕES AUXILIARES ====================================

def montar_corpo_html_marine(vigencia, prazo):
    return f"""
        <p style="font-size:15px">Prezados, bom dia/boa tarde!</p>
        <p style="font-size:15px">Encaminhamos em anexo as informações que deverão servir de base para a renovação da apólice do segurado em epígrafe, cuja vigência se encerra às 24h do dia <b>{vigencia}.</b></p>
        <p style="font-size:15px">Solicitamos, por gentileza, seu posicionamento quanto ao risco em questão até <b>{prazo}.</b></p>
        <p style="font-size:15px">Desde já, agradecemos e aguardamos o retorno.</p>
        <p style="font-size:15px">Atenciosamente,</p>
    """


def criar_emails_no_outlook_marine(
    empresa: str,
    vigencia: str,
    prazo: str,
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

    lista_base = seguradoras_dados_inter_marine_casco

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

        corpo_html = montar_corpo_html_marine(vigencia, prazo)

        erros: List[str] = []
        total = 0

        for dados in lista_final:
            try:
                criar_email_outlook(
                    destinatarios=dados["Emails"],
                    assunto=f"{empresa} | Cotação - C&M - 2025.2026",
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

@bp.route("/envio_email_marine", methods=["GET", "POST"])
def envio_email_marine():
    if request.method == "GET":
        return render_template("email_marine.html")

    try:
        empresa = request.form.get("empresa", "").strip()
        prazo = request.form.get("prazo", "").strip()
        vigencia = request.form.get("vigencia", "").strip()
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

        qtd, erros = criar_emails_no_outlook_marine(empresa, vigencia, prazo, enviar_todas,
                                                    seguradoras_escolhidas, anexos_caminhos, cc_padrao)

        if qtd:
            flash(f"{qtd} e-mail(s) processado(s) com sucesso.", "success")
        if erros:
            for e in erros:
                flash(e, "danger")

        return redirect(url_for("email_marine.envio_email_marine"))

    except Exception as e:
        traceback.print_exc()
        flash(f"Erro inesperado: {e}", "danger")
        return redirect(url_for("email_marine.envio_email_marine"))

    finally:
        if tempdir:
            shutil.rmtree(tempdir, ignore_errors=True)


@bp.get("/seguradoras_marine")
def seguradoras_marine():
    nomes = sorted({x["Seguradora"] for x in seguradoras_dados_inter_marine_casco})
    return jsonify({"seguradoras": nomes})
