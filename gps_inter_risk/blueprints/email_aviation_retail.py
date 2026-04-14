import os
import tempfile
import shutil
from pathlib import Path
from typing import List
from flask import Blueprint, render_template, request, redirect, url_for, flash, jsonify
from werkzeug.utils import secure_filename
from gps_inter_risk.data import carregar

bp = Blueprint('email_aviation_retail', __name__)

# ====================== DADOS DAS SEGURADORAS =================================

seguradoras_dados_aviation_retail = carregar("aviation_retail.json")



# ====================== FUNÇÕES AUXILIARES ====================================

def montar_corpo_html(mcc_texto=""):
    return f"""
        <p style="font-size:15px">Prezados, boa tarde!</p>
        <p style="font-size:15px">Encaminhamos em anexo o questionário e Bluebook para avaliação do risco.</p>
        <p style="font-size:15px">Favor encaminhar as condições comerciais o mais breve possível.</p>
        {mcc_texto}
        <p style="font-size:15px">Aguardamos seu importante retorno e qualquer dúvida estamos à disposição.</p>
        <p style="font-size:15px">Atenciosamente,</p>
    """


def criar_emails_no_outlook(
        ramo: str,
        empresa: str,
        prefixo: str,
        tipo: str,
        enviar_todas: bool,
        seguradoras_escolhidas: List[str],
        anexos_caminhos: List[str],
        cc_padrao: str,
        mcc_texto: str = ""
):
    """
    Cria e exibe (Display) os e-mails no Outlook para as seguradoras selecionadas.
    Retorna (total_processados, lista_de_erros).
    """
    import pythoncom
    import win32com.client as win32

    # 1) Monta lista final de seguradoras a partir do dataset
    lista_base = seguradoras_dados_aviation_retail

    # 2) Filtra pela seleção do usuário
    if enviar_todas:
        lista_final = lista_base
    else:
        nomes_up = {(n or "").strip().upper() for n in (seguradoras_escolhidas or [])}
        lista_final = [x for x in lista_base if x["Seguradora"].strip().upper() in nomes_up]

    if not lista_final:
        return 0, ["Nenhuma seguradora selecionada/encontrada para os critérios."]

    pythoncom.CoInitialize()
    try:
        from gps_inter_risk.funcoes_auxiliares import criar_email_outlook

        corpo_html = montar_corpo_html(mcc_texto)

        erros: List[str] = []
        total = 0

        for dados in lista_final:
            try:
                nome_seg = (dados.get("Seguradora") or "").strip()
                criar_email_outlook(
                    destinatarios=dados["Emails"],
                    assunto=f"URGENTE – {tipo} – {ramo} – {empresa} – {prefixo} - ({nome_seg})",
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

@bp.route("/envio_email_aviation_retail", methods=["GET", "POST"])
def envio_email_aviation_retail():
    if request.method == "GET":
        return render_template("email_aviation_retail.html")

    # --- Coleta de campos de texto ---
    tipo = request.form.get("tipo", "")
    ramo = request.form.get("ramo", "")
    empresa = request.form.get("empresa", "")
    prefixo = request.form.get("prefixo", "")
    enviar_todas = bool(request.form.get("enviar_todas"))
    seguradoras_escolhidas = [s for s in (request.form.get("seguradoras_escolhidas") or "").split("|") if s]
    mcc_mapfre = (request.form.get("mcc_mapfre") or "").strip()
    cc_padrao = request.form.get("cc_padrao", "")

    # --- Coleta e salvamento dos anexos ---
    arquivos = request.files.getlist("anexos")
    tempdir = None
    anexos_caminhos = []

    try:
        arquivos_validos = [f for f in arquivos if getattr(f, "filename", "")]
        if arquivos_validos:
            tempdir = Path(tempfile.mkdtemp(prefix="anx_aviation_"))
            for f in arquivos_validos:
                nome_seguro = secure_filename(f.filename)
                if not nome_seguro:
                    continue
                destino = tempdir / nome_seguro
                f.save(destino)
                anexos_caminhos.append(str(destino))

        # --- Monta lista final de seguradoras ---
        lista_base = seguradoras_dados_aviation_retail
        if enviar_todas:
            lista_final = lista_base[:]
        else:
            nomes_up = {n.strip().upper() for n in seguradoras_escolhidas}
            lista_final = [x for x in lista_base if x["Seguradora"].strip().upper() in nomes_up]

        # --- Validação MAPFRE x MCC ---
        contem_mapfre = any(x["Seguradora"].strip().upper() == "MAPFRE" for x in lista_final)
        if contem_mapfre and not mcc_mapfre:
            flash("O campo MCC MAPFRE é obrigatório quando MAPFRE for selecionada.", "warning")
            ctx = dict(
                tipo=tipo, ramo=ramo, empresa=empresa, prefixo=prefixo,
                enviar_todas=enviar_todas, seguradoras_escolhidas=seguradoras_escolhidas,
                mcc_mapfre=mcc_mapfre
            )
            return render_template("email_aviation_retail.html", **ctx)

        # --- Envio/Criação de e-mails um a um ---
        qtd_total = 0
        erros_total = []

        for item in lista_final:
            nome_seg = (item.get("Seguradora") or "").strip()
            nome_seg_up = nome_seg.upper()

            if nome_seg_up == "MAPFRE" and mcc_mapfre:
                mcc_texto_seg = f'<p style="font-size:15px"><b>MCC MAPFRE:</b> {mcc_mapfre}</p>'
            else:
                mcc_texto_seg = ""

            try:
                qtd, erros = criar_emails_no_outlook(
                    ramo=ramo,
                    empresa=empresa,
                    prefixo=prefixo,
                    tipo=tipo,
                    enviar_todas=False,
                    seguradoras_escolhidas=[nome_seg],
                    anexos_caminhos=anexos_caminhos,
                    cc_padrao=cc_padrao,
                    mcc_texto=mcc_texto_seg,
                )
            except Exception as exc:
                qtd, erros = 0, [f"Erro ao gerar e-mail para {nome_seg}: {exc}"]

            qtd_total += (qtd or 0)
            if erros:
                erros_total.extend(erros)

        if erros_total:
            for e in erros_total:
                flash(e, "danger")

        flash(f"{qtd_total} e-mail(s) processados com sucesso.", "success")
        return redirect(url_for("email_aviation_retail.envio_email_aviation_retail"))

    finally:
        if tempdir and Path(tempdir).exists():
            shutil.rmtree(tempdir, ignore_errors=True)


@bp.get("/seguradoras_aviation")
def seguradoras_aviation():
    nomes = sorted({x["Seguradora"] for x in seguradoras_dados_aviation_retail})
    return jsonify({"seguradoras": nomes})
