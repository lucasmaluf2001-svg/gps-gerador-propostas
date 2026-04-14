import os
import tempfile
import shutil
import glob
import locale
import traceback
from pathlib import Path
from typing import List, Tuple
from datetime import datetime
from dateutil.relativedelta import relativedelta
from flask import Blueprint, render_template, request, redirect, url_for, flash, jsonify, current_app
from werkzeug.utils import secure_filename
from gps_inter_risk.data import carregar

bp = Blueprint('email_financeiro', __name__)

# ====================== DADOS DOS PRODUTORES ==================================

emails_produtores_financeiro = carregar("produtores_financeiro.json")


# ====================== FUNÇÕES AUXILIARES ====================================

def montar_corpo_html_financeiro(nome, mes, data, nivel):
    nivel = (nivel or "").strip().title()
    if nivel == "Interno":
        return f"""
            <p style="font-size:15px">{nome},</p>
            <p style="font-size:15px">Encaminhamos a planilha referente às comissões recebidas no mês de <b>{mes}</b>, para fins de pagamento da remuneração variável.</p>
            <p style="font-size:15px">Caso esteja de acordo com as informações apresentadas, solicitamos a gentileza de emitir a nota fiscal.</p>
            <p style="font-size:15px">O pagamento está programado para o dia <b>{data}</b>.</p>
            <p style="font-size:15px">Permanecemos à disposição para quaisquer dúvidas.</p>
        """
    elif nivel == "Externo":
        return f"""
            <p style="font-size:15px">{nome},</p>
            <p style="font-size:15px">Encaminhamos a planilha referente às comissões recebidas no mês de <b>{mes}</b>, para fins de pagamento da remuneração variável.</p>
            <p style="font-size:15px">Caso esteja de acordo com as informações apresentadas, solicitamos a gentileza de emitir a nota fiscal.</p>
            <p style="font-size:15px">O pagamento será realizado no dia <b>{data}, mediante o envio da referida nota.</b></p>
            <p style="font-size:15px">Permanecemos à disposição para quaisquer dúvidas.</p>
        """
    elif nivel == "Sócio":
        return f"""
            <p style="font-size:15px">{nome},</p>
            <p style="font-size:15px">Encaminhamos a planilha referente às comissões recebidas no mês de <b>{mes}</b>, para fins de pagamento da remuneração variável.</p>
            <p style="font-size:15px">Caso esteja de acordo com as informações apresentadas, solicitamos a gentileza de nos sinalizar.</p>
            <p style="font-size:15px">O pagamento está previsto para o dia <b>{data}.</b></p>
            <p style="font-size:15px">Permanecemos à disposição para quaisquer dúvidas.</p>
        """
    return f"""
        <p style="font-size:15px">{nome},</p>
        <p style="font-size:15px">Encaminhamos a planilha referente às comissões recebidas no mês de <b>{mes}</b>.</p>
        <p style="font-size:15px">Permanecemos à disposição para quaisquer dúvidas.</p>
    """


def criar_emails_no_outlook_financeiro(
    mes: str,
    data: str,
    enviar_todas: bool,
    seguradoras_escolhidas: List[str],
    anexos_caminhos: List[str],
) -> Tuple[int, List[str]]:
    try:
        import pythoncom
        import win32com.client as win32
    except Exception as e:
        raise RuntimeError("Instale pywin32 e python-dateutil: pip install pywin32 python-dateutil") from e

    lista_base = emails_produtores_financeiro

    if enviar_todas:
        lista_final = lista_base
    else:
        nomes_escolhidos = {(n or "").strip().upper() for n in (seguradoras_escolhidas or [])}
        lista_final = [x for x in lista_base if (x.get("nome", "").strip().upper() in nomes_escolhidos)]

    if not lista_final:
        return 0, ["Nenhuma seguradora selecionada/encontrada para os critérios."]

    BASE_DIR_FIN = current_app.config['DIR_FINANCEIRO']

    data_ref = datetime.now() - relativedelta(months=1)
    ANO = data_ref.strftime("%Y")
    YYYYMM = data_ref.strftime("%Y%m")

    pythoncom.CoInitialize()
    try:
        from gps_inter_risk.funcoes_auxiliares import criar_email_outlook

        erros: List[str] = []
        total = 0

        for dados in lista_final:
            try:
                corpo_html = montar_corpo_html_financeiro(
                    dados.get("nome", ""),
                    mes,
                    data,
                    dados.get("Nível")
                )

                # Montar lista de anexos: busca automática + extras do formulário
                todos_anexos = list(anexos_caminhos or [])
                arquivo_nome = (dados.get("Arquivo") or "").strip()
                if arquivo_nome:
                    pasta_produtor = os.path.join(BASE_DIR_FIN, ANO, arquivo_nome)
                    padrao = os.path.join(pasta_produtor, f"{YYYYMM} - {arquivo_nome}*.xlsx")
                    candidatos = glob.glob(padrao)
                    if candidatos:
                        todos_anexos.insert(0, candidatos[0])
                    else:
                        tag = dados.get("nome") or dados.get("Arquivo") or "Produtor"
                        erros.append(f"[{tag}] Anexo do produtor não encontrado (padrão: {padrao})")
                else:
                    tag = dados.get("nome") or dados.get("Arquivo") or "Produtor"
                    erros.append(f"[{tag}] Campo 'Arquivo' vazio para montar o anexo.")

                criar_email_outlook(
                    destinatarios=dados["Emails"],
                    assunto=f"Remuneração Variável Produtores - Referente a {mes}",
                    corpo_html=corpo_html,
                    cc=os.getenv("CC_PADRAO_FINANCEIRO", ""),
                    anexos=todos_anexos,
                )
                total += 1

            except Exception as e:
                tag = dados.get("nome") or dados.get("Arquivo") or "Produtor"
                erros.append(f"[{tag}] {e}")

        return total, erros

    finally:
        pythoncom.CoUninitialize()


# ====================== ROTAS =================================================

@bp.route("/envio_email_financeiro", methods=["GET", "POST"])
def envio_email_financeiro():
    if request.method == "GET":
        return render_template("email_financeiro.html")

    try:
        locale.setlocale(locale.LC_TIME, "pt_BR.UTF-8")
        data = request.form.get("data", "").strip()
        data_atual = datetime.now()
        mes = (data_atual - relativedelta(months=1)).strftime("%B")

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

        qtd, erros = criar_emails_no_outlook_financeiro(mes, data, enviar_todas, seguradoras_escolhidas, anexos_caminhos)

        if qtd:
            flash(f"{qtd} e-mail(s) processado(s) com sucesso.", "success")
        if erros:
            for e in erros:
                flash(e, "danger")

        return redirect(url_for("email_financeiro.envio_email_financeiro"))

    except Exception as e:
        traceback.print_exc()
        flash(f"Erro inesperado: {e}", "danger")
        return redirect(url_for("email_financeiro.envio_email_financeiro"))

    finally:
        if tempdir:
            shutil.rmtree(tempdir, ignore_errors=True)


@bp.route("/seguradoras_financeiro")
def seguradoras_financeiro():
    lista = emails_produtores_financeiro
    nomes = sorted([x.get("nome", "") for x in lista if x.get("nome")])
    return jsonify({"seguradoras": nomes})
