from flask import Flask, render_template
from werkzeug.exceptions import HTTPException
from gps_inter_risk.config import Config
import logging
from logging.handlers import RotatingFileHandler

app = Flask(__name__)
app.config.from_object(Config)

# ── Logging em arquivo ──────────────────────────────────────────────────────
_logs_dir = Config.BASE_DIR.parent / 'logs'
_logs_dir.mkdir(exist_ok=True)
_file_handler = RotatingFileHandler(
    _logs_dir / 'app.log', maxBytes=1_000_000, backupCount=3, encoding='utf-8'
)
_file_handler.setLevel(logging.ERROR)
_file_handler.setFormatter(logging.Formatter(
    '[%(asctime)s] %(levelname)s em %(module)s: %(message)s'
))
app.logger.addHandler(_file_handler)
app.logger.setLevel(logging.ERROR)

from gps_inter_risk.blueprints.main import bp as main_bp
from gps_inter_risk.blueprints.gerador_proposta import bp as gerador_proposta_bp
from gps_inter_risk.blueprints.power_bi import bp as power_bi_bp
from gps_inter_risk.blueprints.email_financial import bp as email_financial_bp
from gps_inter_risk.blueprints.email_aviation_retail import bp as email_aviation_retail_bp
from gps_inter_risk.blueprints.email_aviation_resseguros import bp as email_aviation_resseguros_bp
from gps_inter_risk.blueprints.email_ramos import bp as email_ramos_bp
from gps_inter_risk.blueprints.email_marine import bp as email_marine_bp
from gps_inter_risk.blueprints.email_financeiro import bp as email_financeiro_bp
from gps_inter_risk.blueprints.email_portos import bp as email_portos_bp
from gps_inter_risk.blueprints.email_nps import bp as email_nps_bp
from gps_inter_risk.blueprints.notas_debito import bp as notas_debito_bp
from gps_inter_risk.blueprints.criador_ppt import bp as criador_ppt_bp

app.register_blueprint(main_bp)
app.register_blueprint(gerador_proposta_bp)
app.register_blueprint(power_bi_bp)
app.register_blueprint(email_financial_bp)
app.register_blueprint(email_aviation_retail_bp)
app.register_blueprint(email_aviation_resseguros_bp)
app.register_blueprint(email_ramos_bp)
app.register_blueprint(email_marine_bp)
app.register_blueprint(email_financeiro_bp)
app.register_blueprint(email_portos_bp)
app.register_blueprint(email_nps_bp)
app.register_blueprint(notas_debito_bp)
app.register_blueprint(criador_ppt_bp)


@app.errorhandler(Exception)
def handle_exception(e):
    if isinstance(e, HTTPException):
        return e
    app.logger.error("Erro não tratado: %s", e, exc_info=True)
    return render_template('erro.html', mensagem=str(e)), 500
