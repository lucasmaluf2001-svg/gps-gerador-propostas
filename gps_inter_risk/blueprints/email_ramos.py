import os
import tempfile
import shutil
import traceback
from pathlib import Path
from typing import List, Tuple, Optional
from flask import Blueprint, render_template, request, redirect, url_for, flash, jsonify, current_app
from werkzeug.utils import secure_filename
from gps_inter_risk.data import carregar

bp = Blueprint('email_ramos', __name__)

# ====================== DADOS DAS SEGURADORAS =================================

_data_ramos = carregar("ramos_elementares.json")
seguradoras_dados_inter_rc = _data_ramos["inter_risk"]["RC"]
seguradoras_dados_inter_property = _data_ramos["inter_risk"]["PROPERTY"]
seguradoras_dados_camed_rc = _data_ramos["camed"]["RC"]
seguradoras_dados_camed_property = _data_ramos["camed"]["PROPERTY"]

# ====================== FUNÇÕES AUXILIARES ====================================

def get_seguradoras_por_contexto_ramos_elementares(corretora: str, ramo: str):
    corretora = (corretora or "").strip().upper()
    ramo = (ramo or "").strip().upper()

    if corretora == "INTER RISK":
        if ramo == "RC":
            return seguradoras_dados_inter_rc
        else:
            return seguradoras_dados_inter_property

    elif corretora == "CAMED":
        if ramo == "RC":
            return seguradoras_dados_camed_rc
        else:
            return seguradoras_dados_camed_property


def montar_corpo_html_ramos_elementares(
        ramo: str,
        empresa: str,
        cnpj: str,
        seg_renovacao: str,
        atividade_principal: str,
        vigencia: str,
        endereco: str,
        prazo: str,
        limites: Optional[List[str]] = None,
        valor_risco: Optional[str] = None,
        link_arquivo_grande: Optional[str] = None
) -> str:
    ramo = (ramo or "").strip().upper()

    if ramo == "RC":
        limites = [str(l).strip() for l in (limites or []) if str(l).strip()]
        if not limites:
            limites_txt = "—"
        else:
            limites_txt = "<br>".join([
                f"Limite {i + 1}: R$ {l}" for i, l in enumerate(limites)
            ])

        bloco_variavel = f'<p style="font-size:15px">Opções de limite:<br>{limites_txt}</p>'

    else:  # PROPERTY
        valor_risco = (valor_risco or "").strip()
        bloco_variavel = f'<p style="font-size:15px">Valor em risco: R$ {valor_risco or "—"}</p>'

    link_arquivo_grande = (link_arquivo_grande or "").strip()

    link_bloco = ""
    if link_arquivo_grande:
        link_bloco = f'''
        <p style="font-size:15px">
            Link dos arquivos: <a href="{link_arquivo_grande}">{link_arquivo_grande}</a>
        </p>
        '''

    return f"""
        <p style="font-size:15px">Prezados(as),</p>

        <p style="font-size:15px">
        Viemos pelo presente formalizar o pedido de COTAÇÃO FIRME, com RESERVA DE MERCADO,
        para fins de cotação do seguro objeto do presente pedido, conforme especificado abaixo e na documentação em anexo.
        </p>

        <p style="font-size:15px">Ramo de Seguro: {ramo}</p>
        <p style="font-size:15px">Segurado: {empresa}</p>
        <p style="font-size:15px">CNPJ: {cnpj}</p>
        <p style="font-size:15px">Renovação: {seg_renovacao}</p>
        <p style="font-size:15px">Atividade Principal: {atividade_principal}</p>
        <p style="font-size:15px">Vigência: {vigencia}</p>
        <p style="font-size:15px">Endereço Sede: {endereco}</p>

        {bloco_variavel}

        <p style="font-size:15px">Entrega da proposta até: {prazo}</p>

        {link_bloco}

        <p style="font-size:15px">
            Desde já, agradecemos e colocamo-nos no aguardo da confirmação de interesse e do envio da cotação,
            juntamente com as Condições Gerais, Especiais e Particulares aplicáveis e atualizadas.
        </p>

        <p style="font-size:15px">Cordialmente,</p>
    """


def criar_emails_no_outlook_ramos_elementares(
        corretora: str,
        ramo: str,
        empresa: str,
        cnpj: str,
        seg_renovacao: str,
        atividade_principal: str,
        vigencia: str,
        prazo: str,
        endereco: str,
        limite1_re: Optional[str] = None,
        limite2_re: Optional[str] = None,
        limite3_re: Optional[str] = None,
        valor_risco: Optional[str] = None,
        link_arquivo_grande: Optional[str] = None,
        enviar_todas: bool = False,
        seguradoras_escolhidas: Optional[List[str]] = None,
        anexos_caminhos: Optional[List[str]] = None,
        cc_padrao: str = "",
) -> Tuple[int, List[str]]:
    try:
        import pythoncom
        import win32com.client as win32
    except Exception as e:
        raise RuntimeError("Instale pywin32: pip install pywin32") from e

    lista_base = get_seguradoras_por_contexto_ramos_elementares(corretora, ramo)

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

        limites_lista = [x.strip() for x in [limite1_re or "", limite2_re or "", limite3_re or ""] if x.strip()]
        corpo_html = montar_corpo_html_ramos_elementares(
            ramo=ramo,
            empresa=empresa,
            cnpj=cnpj,
            seg_renovacao=seg_renovacao,
            atividade_principal=atividade_principal,
            vigencia=vigencia,
            endereco=endereco,
            prazo=prazo,
            limites=limites_lista if (ramo.strip().upper() == "RC") else None,
            valor_risco=(valor_risco or "").strip() if (ramo.strip().upper() == "PROPERTY") else None,
            link_arquivo_grande=link_arquivo_grande,
        )

        erros: List[str] = []
        total = 0

        for dados in lista_final:
            try:
                if corretora == "CAMED":
                    assunto = f"Pedido de Cotação: {corretora} - {empresa} - {ramo} - 2026"
                else:
                    assunto = f"Pedido de Cotação: {empresa} - {ramo} - 2026"

                criar_email_outlook(
                    destinatarios=dados["Emails"],
                    assunto=assunto,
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

@bp.route("/envio_email_ramos_elementares", methods=["GET", "POST"])
def envio_email_ramos_elementares():
    if request.method == "GET":
        return render_template("email_ramos_elementares.html")

    try:
        corretora = request.form.get("corretora", "").strip()
        ramo = request.form.get("ramo", "").strip()
        empresa = request.form.get("empresa", "").strip()
        cnpj = request.form.get("cnpj", "").strip()
        seg_renovacao = request.form.get("seg_renovacao", "").strip()
        prazo = request.form.get("prazo", "").strip()
        atividade_principal = request.form.get("atividade_principal", "").strip()
        vigencia = request.form.get("vigencia", "").strip()
        endereco = request.form.get("endereco", "").strip()
        cc_padrao = request.form.get("cc_padrao", "").strip()
        limite1_re = request.form.get("limite1", "").strip()
        limite2_re = request.form.get("limite2", "").strip()
        limite3_re = request.form.get("limite3", "").strip()
        valor_risco = request.form.get("valor_risco", "").strip()
        link_arquivo_grande = request.form.get("link_pasta_grande", "").strip()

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

        qtd, erros = criar_emails_no_outlook_ramos_elementares(
            corretora=corretora,
            ramo=ramo,
            empresa=empresa,
            cnpj=cnpj,
            seg_renovacao=seg_renovacao,
            atividade_principal=atividade_principal,
            vigencia=vigencia,
            prazo=prazo,
            endereco=endereco,
            limite1_re=limite1_re,
            limite2_re=limite2_re,
            limite3_re=limite3_re,
            valor_risco=valor_risco,
            link_arquivo_grande=link_arquivo_grande,
            enviar_todas=enviar_todas,
            seguradoras_escolhidas=seguradoras_escolhidas,
            anexos_caminhos=anexos_caminhos,
            cc_padrao=cc_padrao,
        )

        if qtd:
            flash(f"{qtd} e-mail(s) processado(s) com sucesso.", "success")
        if erros:
            for e in erros:
                flash(e, "danger")

        return redirect(url_for("email_ramos.envio_email_ramos_elementares"))

    except Exception as e:
        traceback.print_exc()
        flash(f"Erro inesperado: {e}", "danger")
        return redirect(url_for("email_ramos.envio_email_ramos_elementares"))

    finally:
        if tempdir:
            shutil.rmtree(tempdir, ignore_errors=True)


@bp.route("/seguradoras_ramos_elementares")
def seguradoras_ramos_elementares():
    corretora = request.args.get("corretora", "")
    ramo = request.args.get("ramo", "")
    lista = get_seguradoras_por_contexto_ramos_elementares(corretora, ramo)
    nomes = sorted([x.get("Seguradora", "") for x in lista if x.get("Seguradora")])
    return jsonify({"seguradoras": nomes})
