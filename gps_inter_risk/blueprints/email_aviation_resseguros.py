import os
import tempfile
import shutil
from pathlib import Path
from flask import Blueprint, render_template, request, redirect, url_for, flash, jsonify, current_app
from werkzeug.utils import secure_filename
import pandas as pd
from gps_inter_risk.data import carregar

bp = Blueprint('email_aviation_resseguros', __name__)

# ====================== DADOS DAS SEGURADORAS =================================

seguradoras_dados_aviation_resseguro = carregar("aviation_resseguros.json")


TERMOS_EXCEL = [
    'insured', 'CNPJ/CPF', 'insurer', 'address', 'Registration', 'Manufacturer',
    'Model', 'Year', 'Hull Insured Value', 'LUC Insured Value', 'DEDUCTIBLE'
]


# ====================== FUNÇÕES AUXILIARES ====================================

def montar_corpo_html_aviation_resseguros(manufacturer, registration, segurado, cpf, data, endereco, seguradora, model,
                                          year, hull_fmt, luc_fmt, deductible_fmt):
    return f"""
    <p style="font-size:15px">Prezados, boa tarde.</p>

    <p style="font-size:15px">Estamos dando início às negociações da colocação de resseguro da aeronave <b>{manufacturer}({registration})</b> do segurado <b>{segurado}</b> e temos a satisfação de apresentá-los a oferta de colocação.</p>

    <p style="font-size:15px">Detalhamos a seguir as informações de subscrição do segurado para sua análise:</p>

    <p style="font-size:15px"><u><b>Segurado</b></u>:</p>

    <p style="font-size:15px"> {segurado} - CPF: {cpf}</p>

    <p style="font-size:15px"><u><b>Período</b></u>:</p>

    <p style="font-size:15px">12 meses a partir das 24 horas do dia {data}</p>

    <p style="font-size:15px"><u><b>Endereço</b></u>:</p>

    <p style="font-size:15px">{endereco}</p>

    <p style="font-size:15px"><u><b>Seguradora</b></u>:</p>

    <p style="font-size:15px">{seguradora}</p>

    <p style="font-size:15px"><u><b>Aeronave</b></u>:</p>

    <p style="font-size:15px">Reg: {registration}</p>

    <p style="font-size:15px">Manufacturer: {manufacturer}</p>

    <p style="font-size:15px">Model: {model}</p>

    <p style="font-size:15px">Year: {year}</p>

    <p style="font-size:15px"><u><b>Coberturas</b></u>:</p>

    <p style="font-size:15px">CASCO: {hull_fmt}</p>

    <p style="font-size:15px">RESPONSABILIDADE CIVIL: {luc_fmt}

    <p style="font-size:15px"><u><b>Franquia</b></u>:</p>

    <p style="font-size:15px">{deductible_fmt}</p>

    <p style="font-size:15px">Agradecemos antecipadamente a sua análise e breve retorno nos informando:</p>

    <p style="font-size:15px">- Interesse em participar do risco</p>

    <p style="font-size:15px">- Indicação de sua linha</p>

    <p style="font-size:15px; color: red;">Lembramos que as informações aqui enviadas são estritamente confidenciais.</p>

    <p style="font-size:15px">Agradecemos confirmar o recebimento deste e-mail e passamos a aguardar o seu retorno.</p>

    <p style="font-size:15px">Atenciosamente,</p>
"""


def criar_emails_no_outlook_aviation_resseguros(
    manufacturer, registration, segurado, cpf, endereco, seguradora,
    model, year, hull_fmt, luc_fmt, deductible_fmt, data,
    enviar_todas, seguradoras_escolhidas, anexos_caminhos, cc_padrao
):
    import win32com.client as win32
    import pythoncom

    pythoncom.CoInitialize()
    try:
        if enviar_todas:
            lista_final = seguradoras_dados_aviation_resseguro[:]
        else:
            nomes_up = {n.strip().upper() for n in seguradoras_escolhidas}
            lista_final = [x for x in seguradoras_dados_aviation_resseguro
                           if (x.get("Seguradora") or "").strip().upper() in nomes_up]

        if not lista_final:
            return 0, ["Nenhuma seguradora selecionada."]

        erros, qtd = [], 0

        olApp = win32.Dispatch("Outlook.Application")

        for item in lista_final:
            try:
                nome_seg = (item.get("Seguradora") or "").strip()
                emails = item.get("Emails") or []
                if not emails:
                    erros.append(f"Sem e-mails cadastrados para {nome_seg}.")
                    continue

                mail = olApp.CreateItem(0)
                mail.BodyFormat = 2
                mail.To = "; ".join(emails)
                if cc_padrao:
                    mail.CC = cc_padrao
                mail.Subject = f"Oferta Preferencial - {segurado} - ({nome_seg})"

                mail.Display()
                assinatura = mail.HTMLBody or ""

                corpo = montar_corpo_html_aviation_resseguros(
                    manufacturer, registration, segurado, cpf, data, endereco,
                    seguradora, model, year, hull_fmt, luc_fmt, deductible_fmt
                )

                mail.HTMLBody = corpo + assinatura

                for p in anexos_caminhos:
                    if Path(p).is_file():
                        mail.Attachments.Add(Source=str(p))

                mail.Display()
                qtd += 1

            except Exception as exc:
                erros.append(f"Erro ao gerar e-mail para {item.get('Seguradora')}: {exc}")

        return qtd, erros

    finally:
        pythoncom.CoUninitialize()


def encontrar_valores_aba(caminho_arquivo, termos):
    """
    Lê todas as abas do Excel e retorna um dicionário:
      { termo: [valores abaixo de cada ocorrência do termo] }
    """
    if not os.path.exists(caminho_arquivo):
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho_arquivo}")

    todas_abas = pd.read_excel(caminho_arquivo, sheet_name=None, header=None)
    resultados = {termo: [] for termo in termos}

    for df in todas_abas.values():
        for i in range(df.shape[0]):
            for j in range(df.shape[1]):
                cell = df.iat[i, j]
                if isinstance(cell, str):
                    texto = cell.strip().lower()
                    for termo in termos:
                        if texto == termo.lower():
                            if i + 1 < df.shape[0]:
                                resultados[termo].append(df.iat[i + 1, j])
    return resultados


def formatar_moeda(valor, simbolo, moeda):
    try:
        num = float(valor)
    except (TypeError, ValueError):
        return valor

    formatted = f"{num:,.2f}"
    if moeda == 'real':
        formatted = formatted.replace(',', 'X').replace('.', ',').replace('X', '.')
    return f"{simbolo}{formatted}"


# ====================== ROTAS =================================================

@bp.route("/escolha_metodo_envio_aviation_resseguros", methods=["GET", "POST"])
def escolha_metodo_envio_aviation_resseguros():
    return render_template("escolha_metodo_envio_aviation_resseguros.html")


@bp.route("/envio_email_aviation_resseguros_por_rascunho", methods=["GET", "POST"])
def envio_email_aviation_resseguros_por_rascunho():
    import pythoncom
    import win32com.client as win32

    TEMPLATE_HTML = "envio_email_aviation_resseguros_por_rascunho.html"

    # ====== HELPERS ======
    def _get_seguradoras_selecionadas():
        enviar_todas = request.form.get("enviar_todas") is not None
        escolhidas_raw = (request.form.get("seguradoras_escolhidas") or "").strip()
        escolhidas = [s for s in escolhidas_raw.split("|") if s.strip()]

        if enviar_todas:
            return seguradoras_dados_aviation_resseguro

        escolhidas_upper = {s.strip().upper() for s in escolhidas}
        return [s for s in seguradoras_dados_aviation_resseguro if s["Seguradora"].upper() in escolhidas_upper]

    def _salvar_upload_temp(file_storage, suffix):
        fd, path = tempfile.mkstemp(suffix=suffix)
        os.close(fd)
        file_storage.save(path)
        return path

    def _salvar_multiplos_anexos_temporarios(files):
        paths = []
        for f in files:
            if not f or not f.filename:
                continue
            _, ext = os.path.splitext(f.filename)
            ext = ext if ext else ""
            paths.append(_salvar_upload_temp(f, suffix=ext))
        return paths

    def _aplicar_to_cc_anexos(mail, to_list, cc, anexos_extra):
        mail.To = "; ".join(to_list)
        mail.CC = cc or ""
        for p in anexos_extra:
            mail.Attachments.Add(Source=p)

    # ====== GET ======
    if request.method == "GET":
        return render_template(
            TEMPLATE_HTML,
            enviar_todas=True,
            seguradoras_escolhidas=[]
        )

    # ====== POST ======
    cc_padrao = (request.form.get("cc_padrao") or "").strip()

    rascunho = request.files.get("rascunho")
    if not rascunho or not rascunho.filename:
        flash("Envie o arquivo de rascunho (.oft ou .msg).", "warning")
        return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros_por_rascunho"))

    _, ext = os.path.splitext(rascunho.filename)
    ext = ext.lower()
    if ext not in (".oft", ".msg"):
        flash("Formato inválido. Envie um arquivo .oft ou .msg.", "warning")
        return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros_por_rascunho"))

    selecionadas = _get_seguradoras_selecionadas()
    if not selecionadas:
        flash("Nenhuma seguradora selecionada.", "warning")
        return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros_por_rascunho"))

    temp_rascunho_path = None
    temp_anexos_paths = []

    try:
        temp_rascunho_path = _salvar_upload_temp(rascunho, suffix=ext)
        temp_anexos_paths = _salvar_multiplos_anexos_temporarios(request.files.getlist("anexos"))

        pythoncom.CoInitialize()
        try:
            outlook = win32.Dispatch("Outlook.Application")

            if ext == ".msg":
                base = outlook.Session.OpenSharedItem(temp_rascunho_path)

                for dados in selecionadas:
                    novo = base.Copy()
                    _aplicar_to_cc_anexos(novo, dados["Emails"], cc_padrao, temp_anexos_paths)
                    novo.Display()

            else:
                for dados in selecionadas:
                    mail = outlook.CreateItemFromTemplate(temp_rascunho_path)
                    _aplicar_to_cc_anexos(mail, dados["Emails"], cc_padrao, temp_anexos_paths)
                    mail.Display()

        finally:
            pythoncom.CoUninitialize()

        flash(f"E-mails gerados: {len(selecionadas)} rascunho(s) criado(s) no Outlook.", "success")
        return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros_por_rascunho"))

    except Exception as e:
        current_app.logger.error('Erro no envio Aviation Resseguros (rascunho): %s', e, exc_info=True)
        flash(f"Erro ao gerar e-mails no Outlook: {e}", "danger")
        return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros_por_rascunho"))

    finally:
        try:
            if temp_rascunho_path and os.path.exists(temp_rascunho_path):
                os.remove(temp_rascunho_path)
        except Exception:
            pass

        for p in temp_anexos_paths:
            try:
                if p and os.path.exists(p):
                    os.remove(p)
            except Exception:
                pass


@bp.route("/envio_email_aviation_resseguros", methods=["GET", "POST"])
def envio_email_aviation_resseguros():
    if request.method == "GET":
        return render_template("email_aviation_resseguros.html")

    try:
        corretora   = (request.form.get("corretora") or "").strip()
        moeda_in    = (request.form.get("moeda") or "").strip().lower()
        prazo       = (request.form.get("prazo") or "").strip()
        cc_padrao   = (request.form.get("cc_padrao") or "").strip()
        enviar_todas = bool(request.form.get("enviar_todas"))
        seg_raw      = request.form.get("seguradoras_escolhidas", "") or ""
        seguradoras_escolhidas = [s.strip() for s in seg_raw.split("|") if s.strip()]

        if "questionario" not in request.files:
            flash("Envie o arquivo de questionário (.xls/.xlsx).", "danger")
            return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros"))

        questionario = request.files["questionario"]
        if not questionario or not questionario.filename:
            flash("Nenhum arquivo selecionado para o questionário.", "danger")
            return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros"))

        pasta_uploads = Path(current_app.config['PASTA_DE_UPLOADS'])
        fname = secure_filename(questionario.filename)
        caminho_questionario = pasta_uploads / fname
        questionario.save(caminho_questionario)

        resultados = encontrar_valores_aba(str(caminho_questionario), TERMOS_EXCEL)

        try:
            segurado     = resultados['insured'][0]
            cpf          = resultados['CNPJ/CPF'][0]
            seguradora   = resultados['insurer'][0]
            endereco     = resultados['address'][0]
            registration = resultados['Registration'][0]
            manufacturer = resultados['Manufacturer'][0]
            model        = resultados['Model'][0]
            year         = resultados['Year'][0]
            hull         = resultados['Hull Insured Value'][0]
            luc          = resultados['LUC Insured Value'][0]
            deductible   = resultados['DEDUCTIBLE'][0]
        except (KeyError, IndexError):
            flash("Faltou algum campo obrigatório no arquivo Excel.", "danger")
            return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros"))

        if moeda_in in ('real', 'r$', 'brl'):
            simbolo, moeda = 'R$', 'real'
        elif moeda_in in ('dólar', 'dolar', 'dollar', '$', 'usd'):
            simbolo, moeda = 'USD ', 'dolar'
        else:
            flash("Moeda inválida. Use 'REAL' ou 'DÓLAR'.", "danger")
            return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros"))

        hull_fmt       = formatar_moeda(hull, simbolo, moeda)
        luc_fmt        = formatar_moeda(luc, simbolo, moeda)
        deductible_fmt = formatar_moeda(deductible, simbolo, moeda)

        anexos_caminhos = []
        tempdir = None
        files = request.files.getlist("anexos")
        if files:
            tempdir = Path(tempfile.mkdtemp(prefix="anx_aviation_"))
            for f in files:
                if not f or not f.filename:
                    continue
                fn = secure_filename(f.filename)
                dest = tempdir / fn
                f.save(dest)
                anexos_caminhos.append(str(dest))

        qtd, erros = criar_emails_no_outlook_aviation_resseguros(
            manufacturer, registration, segurado, cpf, endereco, seguradora,
            model, year, hull_fmt, luc_fmt, deductible_fmt, prazo,
            enviar_todas, seguradoras_escolhidas, anexos_caminhos, cc_padrao
        )

        if qtd:
            flash(f"{qtd} e-mail(s) preparado(s) no Outlook.", "success")
        for e in (erros or []):
            flash(e, "danger")

        return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros"))

    except Exception as e:
        current_app.logger.error('Erro no envio Aviation Resseguros: %s', e, exc_info=True)
        flash(f"Erro inesperado: {e}", "danger")
        return redirect(url_for("email_aviation_resseguros.envio_email_aviation_resseguros"))
    finally:
        try:
            if 'tempdir' in locals() and tempdir and tempdir.exists():
                shutil.rmtree(tempdir, ignore_errors=True)
        except Exception:
            pass


@bp.get("/seguradoras_aviation_resseguros")
def seguradoras_aviation_resseguros():
    nomes = sorted({x["Seguradora"] for x in seguradoras_dados_aviation_resseguro})
    return jsonify({"seguradoras": nomes})
