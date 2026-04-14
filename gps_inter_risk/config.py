from pathlib import Path
from dotenv import load_dotenv
import os

# Carrega variáveis do arquivo .env (se existir)
load_dotenv()

_BASE_DIR = Path(__file__).resolve().parent

# Gera secret.txt automaticamente se não existir
_secret_file = _BASE_DIR / 'secret.txt'
if not _secret_file.exists():
    import secrets
    _secret_file.write_text(secrets.token_hex(32))


class Config:
    BASE_DIR = _BASE_DIR
    SECRET_KEY = _secret_file.read_text().strip()
    UPLOAD_FOLDER = str(_BASE_DIR / os.getenv('UPLOAD_FOLDER', 'uploads'))
    PASTA_DE_UPLOADS = str(_BASE_DIR / os.getenv('UPLOAD_FOLDER', 'uploads'))
    MAX_CONTENT_LENGTH = 50 * 1024 * 1024  # 50 MB
    # Caminhos de modelos e templates de documentos
    CAMINHO_PASTA_MODELOS = _BASE_DIR / "modelos"
    CAMINHO_PASTA_NOTAS_DE_DEBITO = _BASE_DIR / "modelos" / "Notas de débito Bárbara"
    CAMINHO_PASTA_PEDIDO_DE_EMISSAO = _BASE_DIR / "modelos" / "Pedidos de Emissão"
    # Caminho da pasta de boletos/financeiro (obrigatório via .env)
    DIR_FINANCEIRO = os.environ['DIR_FINANCEIRO'] if os.getenv('DIR_FINANCEIRO') else None
    # E-mail de CC fixo para o criador de apresentações (obrigatório via .env)
    CC_PADRAO_PPT = os.environ['CC_PADRAO_PPT'] if os.getenv('CC_PADRAO_PPT') else None

    @staticmethod
    def validar():
        """Valida que todas as variáveis de ambiente obrigatórias estão configuradas."""
        obrigatorias = {
            'DIR_FINANCEIRO': Config.DIR_FINANCEIRO,
            'CC_PADRAO_PPT': Config.CC_PADRAO_PPT,
        }
        faltando = [k for k, v in obrigatorias.items() if not v]
        if faltando:
            raise ValueError(
                f"Variáveis de ambiente obrigatórias não configuradas: {', '.join(faltando)}. "
                f"Copie .env.example para .env e preencha os valores."
            )
