import json
from pathlib import Path

_DATA_DIR = Path(__file__).resolve().parent


def carregar(nome_arquivo: str):
    """Carrega um arquivo JSON da pasta data/."""
    with open(_DATA_DIR / nome_arquivo, encoding='utf-8') as f:
        return json.load(f)
