from flask import Blueprint, render_template

bp = Blueprint('main', __name__)


@bp.route("/")
def pagina_inicial():
    return render_template('pagina_inicial.html')


@bp.route("/escolha_codigo_envio_email")
def escolha_codigo_envio_email():
    return render_template("escolha_codigo_envio_email.html")
