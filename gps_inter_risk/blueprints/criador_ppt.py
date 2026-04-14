import os
import gc
import locale
import shutil
import tempfile
import time
from datetime import datetime
from pathlib import Path
from threading import Lock
from flask import Blueprint, render_template, request, current_app
import pythoncom
import pywintypes
import win32com.client as win32

bp = Blueprint('criador_ppt', __name__)

ppt_lock = Lock()
CALL_REJECTED = -2147418111
RPC_UNAVAILABLE = -2147023174



# ====================== FUNÇÕES AUXILIARES ====================================

def _open_app():
    app = win32.gencache.EnsureDispatch("PowerPoint.Application")
    app.Visible = True
    app.DisplayAlerts = 0
    return app


def _safe_quit(app):
    try:
        app.Quit()
    except Exception:
        pass


def _com_call(ctx, fn, label="", tries=20):
    for i in range(tries):
        try:
            return fn()
        except pywintypes.com_error as e:
            h = e.args[0] if e.args else None
            if h == CALL_REJECTED:
                pythoncom.PumpWaitingMessages()
                time.sleep(0.15 * (i + 1))
                continue
            if h == RPC_UNAVAILABLE:
                _safe_quit(ctx.get("app"))
                ctx["app"] = None
                gc.collect()
                time.sleep(0.8)
                ctx["app"] = _open_app()
                continue
            raise
    return fn()


def _copy_all_to_local(base_path: str, add_paths: list[str], local_dir: str):
    os.makedirs(local_dir, exist_ok=True)

    base_local = os.path.join(local_dir, "00_base.pptx")
    shutil.copy2(base_path, base_local)

    add_local = []
    for idx, p in enumerate(add_paths, start=1):
        ext = os.path.splitext(p)[1].lower() or ".pptx"
        dest = os.path.join(local_dir, f"{idx:02d}_add{ext}")
        shutil.copy2(p, dest)
        add_local.append(dest)

    return base_local, add_local


def mesclando_ppt_localizado(ppt_base_path: str, ppt_to_add_paths: list[str], out_path: str):
    with ppt_lock:
        pythoncom.CoInitialize()
        ctx = {"app": None}
        try:
            ctx["app"] = _open_app()

            with tempfile.TemporaryDirectory(prefix="ppt_merge_") as local_dir:
                base_local, adds_local = _copy_all_to_local(ppt_base_path, ppt_to_add_paths, local_dir)

                pres_base = _com_call(ctx, lambda: ctx["app"].Presentations.Open(base_local, WithWindow=False), "Open base")

                try:
                    for p in adds_local:
                        pres_to_add = _com_call(ctx, lambda: ctx["app"].Presentations.Open(p, WithWindow=False), f"Open add {p}")
                        try:
                            n = pres_to_add.Slides.Count
                        finally:
                            _com_call(ctx, lambda: pres_to_add.Close(), "Close add")

                        insert_at = pres_base.Slides.Count
                        _com_call(ctx, lambda: pres_base.Slides.InsertFromFile(p, insert_at, 1, n), "InsertFromFile")

                        pythoncom.PumpWaitingMessages()
                        time.sleep(0.05)

                    _com_call(ctx, lambda: pres_base.SaveAs(out_path), "SaveAs final")

                finally:
                    try:
                        _com_call(ctx, lambda: pres_base.Close(), "Close base")
                    except Exception:
                        pass

        finally:
            try:
                if ctx.get("app"):
                    _safe_quit(ctx["app"])
            except Exception:
                pass
            ctx["app"] = None
            gc.collect()
            pythoncom.CoUninitialize()


def _com_retry(fn, tries=15, base_sleep=0.15):
    for i in range(tries):
        try:
            return fn()
        except pywintypes.com_error as e:
            h = e.args[0] if e.args else None
            if h == CALL_REJECTED:
                pythoncom.PumpWaitingMessages()
                time.sleep(base_sleep * (i + 1))
                continue
            if h == RPC_UNAVAILABLE:
                gc.collect()
                time.sleep(0.5)
                continue
            raise
    return fn()


def enviar_email_outlook(to_email: str, cc_email: str, subject: str, body: str, attachment_path: str):
    """
    Envia e-mail via Outlook (COM). Requer Outlook instalado e perfil configurado.
    """
    pythoncom.CoInitialize()
    try:
        outlook = win32.gencache.EnsureDispatch("Outlook.Application")
        mail = outlook.CreateItem(0)

        mail.To = to_email
        mail.CC = cc_email
        mail.Subject = subject
        mail.Body = body

        if attachment_path:
            mail.Attachments.Add(os.path.abspath(attachment_path))

        _com_retry(lambda: mail.Send(), tries=15)

    finally:
        pythoncom.CoUninitialize()


# ====================== ROTAS =================================================

@bp.route('/criador_ppt', methods=['GET', 'POST'])
def criador_ppt():
    if request.method == "GET":
        return render_template("formulario_criador_ppt.html")

    itens = request.form.getlist('itens[]')
    idioma = request.form.get("idioma")
    email_usuario = request.form.get("email_usuario")
    proposta_interface = request.form.get("proposta_interface")
    celula = request.form.get("celula")

    if not email_usuario:
        return "E-mail do usuário não informado.", 400

    caminho_arquivos = (
        Path(current_app.config['CAMINHO_PASTA_MODELOS'])
        / "Criador PPT"
        / idioma
    )

    arquivos = {
        "capa": str(caminho_arquivos / "capa_aviation.pptx"),
        "ramos": str(caminho_arquivos / "ramos_especialidades.pptx"),
        "visao_specialty": str(caminho_arquivos / "visao_specialty.pptx"),
        "escopo_servicos": str(caminho_arquivos / "escopo_servicos.pptx"),
        "gestao_sinistros": str(caminho_arquivos / "gestao_sinistros.pptx"),
        "equipe_dedicada": str(caminho_arquivos / "equipe_dedicada.pptx"),
        "maiores_clientes": str(caminho_arquivos / "clientes_aviation.pptx"),
        "cases_clientes": str(caminho_arquivos / "cases_clientes_aviation.pptx"),
        "proposta_valor": str(caminho_arquivos / "proposta_de_valor.pptx"),
        "plataformas": str(caminho_arquivos / "plataforma_e_sistemas.pptx"),
        "credenciais": str(caminho_arquivos / "credenciais.pptx"),
        "proposta_comercial": str(caminho_arquivos / "proposta_comercial.pptx"),
        "consideracoes_finais": str(caminho_arquivos / "declaracoes_finais.pptx"),
    }

    ordem = [
        "capa", "institucional_curto", "institucional_completo", "visao_specialty", "escopo_servicos",
        "gestao_sinistros", "equipe_dedicada", "maiores_clientes", "cases_clientes", "proposta_valor",
        "plataformas", "credenciais", "proposta_comercial", "consideracoes_finais"
    ]

    selecionados_em_ordem = [k for k in ordem if k in itens]
    if not selecionados_em_ordem:
        return "Nenhum item selecionado.", 400

    faltando = [k for k in selecionados_em_ordem if k not in arquivos]
    if faltando:
        return f"Itens sem arquivo mapeado: {', '.join(faltando)}", 400

    base_item = selecionados_em_ordem[0]
    base_path = arquivos[base_item]
    restantes = [arquivos[k] for k in selecionados_em_ordem[1:]]

    with tempfile.TemporaryDirectory() as td:
        out_path = os.path.join(td, "Apresentacao.pptx")

        mesclando_ppt_localizado(base_path, restantes, out_path)

        try:
            locale.setlocale(locale.LC_ALL, 'pt_BR.UTF-8')
        except locale.Error:
            locale.setlocale(locale.LC_ALL, '')

        data_atual = datetime.now()
        dia, mes, ano = str(data_atual.day), data_atual.strftime("%m"), str(data_atual.year)
        assunto = f"{proposta_interface} - {celula} - {dia}/{mes}/{ano}"
        corpo = (
            "Olá!\n\n"
            "Segue em anexo a apresentação gerada pelo Criador de PPT.\n\n"
            "Atenciosamente,\n"
            "Inter Risk"
        )

        enviar_email_outlook(
            to_email=email_usuario,
            cc_email=current_app.config['CC_PADRAO_PPT'],
            subject=assunto,
            body=corpo,
            attachment_path=out_path
        )

    return f"E-mail enviado para {email_usuario} (CC: {current_app.config['CC_PADRAO_PPT']}).", 200
