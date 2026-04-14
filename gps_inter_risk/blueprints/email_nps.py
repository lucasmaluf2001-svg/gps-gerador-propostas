import os
import tempfile
import shutil
import traceback
from pathlib import Path
from typing import List, Tuple
from flask import Blueprint, render_template, request, redirect, url_for, flash, jsonify, current_app
from werkzeug.utils import secure_filename
from gps_inter_risk.data import carregar

bp = Blueprint('email_nps', __name__)

# ====================== DADOS DOS CLIENTES ====================================

clientes_inter_nps = carregar("nps.json")


# ====================== FUNÇÕES AUXILIARES ====================================

def montar_corpo_html_nps(segurado) -> str:
    return f"""
        <!-- Cabeçalho com imagem -->
        <div style="text-align:left;">
            <img src="https://drive.google.com/uc?export=view&id=1CGX4YFRg02nf-C6K5Q6q8YtznrN-M1Z2" alt="Imagem do Google Drive">
        </div>

        <div style="font-family:Arial, sans-serif; font-size:14.5px; color:#002b5c;">
            <p>Time {segurado},</p>
            <p>Estamos iniciando nossa <b>pesquisa de satisfação</b> anual e gostaríamos muito de contar com a sua participação.</p>
            <p>Sua opinião é fundamental para entendermos como tem sido nossa parceria e identificar <b>oportunidades de aprimorar nossos serviços</b> e o relacionamento com sua equipe.</p>
            <p>A pesquisa leva apenas alguns minutos e suas respostas nos ajudarão a oferecer soluções cada vez mais <b>eficientes</b>, <b>personalizadas</b> e <b>alinhadas</b> às necessidades do seu negócio.</p>
            <p><a href="https://forms.office.com/r/18RMT2vE80" target="_blank">Clique aqui para responder</a></p>
            <p>Agradecemos desde já por dedicar um tempo para contribuir com nossa melhoria contínua.</p>
            <p>Seguimos juntos na construção de uma parceria cada vez mais sólida.</p>
        </div>
    """


def criar_emails_no_outlook_nps(
    segurado: str = "",
    enviar_todas: bool = False,
    seguradoras_escolhidas: List[str] = None,
    anexos_caminhos: List[str] = None,
    cc_padrao: str = "",
) -> Tuple[int, List[str]]:
    try:
        import pythoncom
        import win32com.client as win32
    except Exception as e:
        raise RuntimeError("Instale pywin32: pip install pywin32") from e

    lista_base = clientes_inter_nps

    if enviar_todas:
        lista_final = lista_base
    else:
        nomes_escolhidos = {(n or "").strip().upper() for n in (seguradoras_escolhidas or [])}
        lista_final = [x for x in lista_base if (x["Seguradora"] or "").strip().upper() in nomes_escolhidos]

    if not lista_final:
        return 0, ["Nenhuma seguradora selecionada/encontrada para os critérios."]

    pythoncom.CoInitialize()
    try:
        from gps_inter_risk.funcoes_auxiliares import criar_email_outlook

        erros: List[str] = []
        total = 0

        for dados in lista_final:
            try:
                seg_nome = (dados.get("Seguradora") or "").strip()
                if not seg_nome:
                    erros.append("Registro de seguradora sem nome.")
                    continue

                corpo_html = montar_corpo_html_nps(seg_nome)

                cc_list = [os.getenv("CC_PADRAO_NPS", "")]
                if cc_padrao:
                    cc_list.append(cc_padrao)
                cc_list.extend(dados.get("Comercial", []) or [])
                cc_list = list(dict.fromkeys([c.strip() for c in cc_list if c.strip()]))

                criar_email_outlook(
                    destinatarios=dados.get("Emails", []) or [],
                    assunto=os.getenv("NPS_ASSUNTO", "Pesquisa de Satisfação"),
                    corpo_html=corpo_html,
                    cc=cc_list,
                    anexos=anexos_caminhos,
                )
                total += 1

            except Exception as e:
                erros.append(f"[{dados.get('Seguradora')}] {e}")

        return total, erros

    finally:
        pythoncom.CoUninitialize()


# ====================== ROTAS =================================================

@bp.route("/envio_email_nps", methods=["GET", "POST"])
def envio_email_nps():
    if request.method == "GET":
        return render_template("email_nps.html")

    try:
        cc_padrao = request.form.get("cc_padrao", "").strip()
        enviar_todas = bool(request.form.get("enviar_todas"))
        seguradoras_escolhidas_raw = request.form.get("seguradoras_escolhidas", "")
        seguradoras_escolhidas = [s for s in seguradoras_escolhidas_raw.split("|") if s.strip()]

        anexos_caminhos = []
        if "anexos" in request.files:
            files = request.files.getlist("anexos")
            for f in files:
                if not f or f.filename == "":
                    continue
                fname = secure_filename(f.filename)
                fpath = os.path.join(current_app.config['PASTA_DE_UPLOADS'], fname)
                f.save(fpath)
                anexos_caminhos.append(fpath)

        qtd, erros = criar_emails_no_outlook_nps(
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

        return redirect(url_for("email_nps.envio_email_nps"))

    except Exception as e:
        traceback.print_exc()
        flash(f"Erro inesperado: {e}", "danger")
        return redirect(url_for("email_nps.envio_email_nps"))

    finally:
        if tempdir:
            shutil.rmtree(tempdir, ignore_errors=True)


@bp.get("/clientes_nps")
def clientes_nps():
    nomes = sorted({x["Seguradora"] for x in clientes_inter_nps})
    return jsonify({"seguradoras": nomes})
