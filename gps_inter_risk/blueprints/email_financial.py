import os
import tempfile
import shutil
from pathlib import Path
from typing import List, Tuple
from flask import Blueprint, render_template, request, redirect, url_for, flash, jsonify, current_app
from werkzeug.utils import secure_filename
from gps_inter_risk.data import carregar

bp = Blueprint('email_financial', __name__)

# ====================== DADOS DAS SEGURADORAS =================================

_data_financial = carregar("financial.json")
seguradoras_dados_do_inter = _data_financial["inter_risk"]["D&O"]
seguradoras_dados_eo_inter = _data_financial["inter_risk"]["E&O"]
seguradoras_dados_cyber_inter = _data_financial["inter_risk"]["CYBER"]
seguradoras_dados_garantia_inter = _data_financial["inter_risk"]["GARANTIA"]
seguradoras_dados_camed = _data_financial["camed"]


# ====================== FUNÇÕES AUXILIARES ====================================

def get_seguradoras_por_contexto(corretora: str, ramo: str):
    """Replica sua lógica de escolha conforme corretora/ramo."""
    corretora = (corretora or "").strip().upper()
    ramo = (ramo or "").strip().upper()

    if corretora == "INTER RISK":
        if ramo == "D&O":
            return seguradoras_dados_do_inter
        elif ramo == "GARANTIA":
            return seguradoras_dados_garantia_inter
        elif ramo == "CYBER":
            return seguradoras_dados_cyber_inter
        else:
            # E&O e demais caem aqui (como no seu código)
            return seguradoras_dados_eo_inter
    else:
        # CAMED
        return seguradoras_dados_camed


def montar_corpo_html_financial_lines(ramo, empresa, cnpj, prazo, limite1, limite2, limite3, percentual_indenizacao, percentual_defesa):
    # Corpo do e-mail, igual ao seu, sem assinatura (que puxaremos do Outlook)
    return f"""
        <p style="font-size:15px">Prezados, boa tarde!</p>
        <p style="font-size:15px">
            Estamos com a oportunidade de <b>{ramo}</b> da <b>{empresa} (CNPJ: {cnpj})</b>.
            O prazo para envio é <b>urgente</b>, no dia <b>{prazo}</b>, e gostaríamos de contar com sua participação.
        </p>
        <p style="font-size:15px">Anexado enviamos o questionário.</p>
        <p style="font-size:15px">Opções de limite:</p>
        <ul>
            <li style="font-size:15px">1- R$ {limite1}MM</li>
            <li style="font-size:15px">2- R$ {limite2}MM</li>
            <li style="font-size:15px">3- R$ {limite3}MM</li>
        </ul>
        <p style="font-size:15px">Divisão de LMG, conforme nova Lei de Seguros:</p>
        <ul>
            <li style="font-size:15px">{percentual_indenizacao}% - Indenização</li>
            <li style="font-size:15px">{percentual_defesa}% - Defesa</li>
        </ul>
        <p style="font-size:15px">Fico à disposição para esclarecimentos e no aguardo de um retorno.</p>
        <p style="font-size:15px">Atenciosamente,</p>
    """


def criar_emails_no_outlook_financial_lines(
    corretora: str,
    ramo: str,
    empresa: str,
    cnpj: str,
    prazo: str,
    limite1: str,
    limite2: str,
    limite3: str,
    percentual_indenizacao: str,
    percentual_defesa: str,
    enviar_todas: bool,
    seguradoras_escolhidas: List[str],
    anexos_caminhos: List[str],
    cc_padrao: str,
) -> Tuple[int, List[str]]:
    """
    Cria e EXIBE (Display) e-mails no Outlook para as seguradoras selecionadas.
    - Inicializa e finaliza COM corretamente (CoInitialize/CoUninitialize).
    - Retorna (qtd_processados, lista_de_erros).
    """
    try:
        import pythoncom
        import win32com.client as win32
    except Exception as e:
        raise RuntimeError("Instale pywin32: pip install pywin32") from e

    # 1) Monta a lista de seguradoras conforme o contexto
    lista_base = get_seguradoras_por_contexto(corretora, ramo)

    # 2) Filtra pela seleção do usuário
    if enviar_todas:
        lista_final = lista_base
    else:
        nomes_escolhidos = {(n or "").strip().upper() for n in (seguradoras_escolhidas or [])}
        lista_final = [x for x in lista_base if x["Seguradora"].strip().upper() in nomes_escolhidos]

    if not lista_final:
        return 0, ["Nenhuma seguradora selecionada/encontrada para os critérios."]

    # 3) Inicializa COM neste thread
    pythoncom.CoInitialize()
    try:
        from gps_inter_risk.funcoes_auxiliares import criar_email_outlook

        corpo_html = montar_corpo_html_financial_lines(ramo, empresa, cnpj, prazo, limite1, limite2, limite3, percentual_indenizacao, percentual_defesa)

        erros: List[str] = []
        total = 0

        for dados in lista_final:
            try:
                criar_email_outlook(
                    destinatarios=dados["Emails"],
                    assunto=f"{ramo} - {empresa} ({cnpj})",
                    corpo_html=corpo_html,
                    cc=cc_padrao,
                    anexos=anexos_caminhos,
                )
                total += 1
            except Exception as e:
                erros.append(f"[{dados.get('Seguradora')}] {e}")

        return total, erros

    finally:
        # 7) Finaliza COM neste thread
        pythoncom.CoUninitialize()


# ====================== ROTAS =================================================

@bp.route("/envio_email_financial_lines", methods=["GET", "POST"])
def envio_email_financial_lines():
    if request.method == "GET":
        return render_template("email_financial_lines.html")

    # POST: processar e-mails
    try:
        corretora = request.form.get("corretora", "").strip()
        ramo = request.form.get("ramo", "").strip()
        empresa = request.form.get("empresa", "").strip()
        cnpj = request.form.get("cnpj", "").strip()
        prazo = request.form.get("prazo", "").strip()
        limite1 = request.form.get("limite1", "").strip()
        limite2 = request.form.get("limite2", "").strip()
        limite3 = request.form.get("limite3", "").strip()
        percentual_indenizacao = request.form.get("percentual_indenizacao", "").strip()
        percentual_defesa = request.form.get("percentual_defesa", "").strip()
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

        qtd, erros = criar_emails_no_outlook_financial_lines(
            corretora, ramo, empresa, cnpj, prazo, limite1, limite2, limite3, percentual_indenizacao, percentual_defesa,
            enviar_todas, seguradoras_escolhidas, anexos_caminhos, cc_padrao
        )

        if qtd:
            flash(f"{qtd} e-mail(s) processado(s) com sucesso.", "success")
        if erros:
            for e in erros:
                flash(e, "danger")

        return redirect(url_for("email_financial.envio_email_financial_lines"))

    except Exception as e:
        current_app.logger.error('Erro no envio de e-mail Financial Lines: %s', e, exc_info=True)
        flash(f"Erro inesperado: {e}", "danger")
        return redirect(url_for("email_financial.envio_email_financial_lines"))


@bp.route("/seguradoras")
def seguradoras():
    """Endpoint para popular a lista conforme corretora/ramo."""
    corretora = request.args.get("corretora", "")
    ramo = request.args.get("ramo", "")
    lista = get_seguradoras_por_contexto(corretora, ramo)
    nomes = sorted([x.get("Seguradora", "") for x in lista if x.get("Seguradora")])
    return jsonify({"seguradoras": nomes})
