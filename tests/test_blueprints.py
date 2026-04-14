"""
Testes de smoke para os blueprints Flask.
Verificam que cada rota GET retorna 200 e que os endpoints JSON
retornam dados válidos.
"""
import json
import pytest


# ── GET pages ──────────────────────────────────────────────────────────────

@pytest.mark.parametrize("url", [
    "/",
    "/gerador_proposta",
    "/power_bi",
    "/envio_email_financial_lines",
    "/envio_email_aviation_retail",
    "/escolha_metodo_envio_aviation_resseguros",
    "/envio_email_aviation_resseguros",
    "/envio_email_ramos_elementares",
    "/envio_email_marine",
    "/envio_email_financeiro",
    "/envio_email_portos",
    "/envio_email_nps",
    "/notas_debito",
    "/criador_ppt",
])
def test_get_pages_return_200(client, url):
    resp = client.get(url)
    assert resp.status_code == 200, f"GET {url} retornou {resp.status_code}"


# ── JSON API ────────────────────────────────────────────────────────────────

def test_seguradoras_financial_lines(client):
    resp = client.get("/seguradoras?corretora=INTER+RISK&ramo=D%26O")
    assert resp.status_code == 200
    data = json.loads(resp.data)
    assert "seguradoras" in data
    assert len(data["seguradoras"]) > 0


def test_seguradoras_ramos_elementares(client):
    resp = client.get("/seguradoras_ramos_elementares?corretora=INTER+RISK&ramo=RC")
    assert resp.status_code == 200
    data = json.loads(resp.data)
    assert "seguradoras" in data
    assert len(data["seguradoras"]) > 0


def test_seguradoras_marine(client):
    resp = client.get("/seguradoras_marine")
    assert resp.status_code == 200
    data = json.loads(resp.data)
    assert "seguradoras" in data
    assert len(data["seguradoras"]) > 0


def test_seguradoras_portos(client):
    resp = client.get("/seguradoras_portos")
    assert resp.status_code == 200
    data = json.loads(resp.data)
    assert "seguradoras" in data
    assert len(data["seguradoras"]) > 0


def test_clientes_nps(client):
    resp = client.get("/clientes_nps")
    assert resp.status_code == 200
    data = json.loads(resp.data)
    assert "seguradoras" in data
    assert len(data["seguradoras"]) > 0


def test_seguradoras_financeiro(client):
    resp = client.get("/seguradoras_financeiro")
    assert resp.status_code == 200
    data = json.loads(resp.data)
    assert "seguradoras" in data
    assert len(data["seguradoras"]) > 0


def test_seguradoras_aviation_resseguros(client):
    resp = client.get("/seguradoras_aviation_resseguros")
    assert resp.status_code == 200
    data = json.loads(resp.data)
    assert "seguradoras" in data
    assert len(data["seguradoras"]) > 0


# ── 404 retorna 404 (não 500) ───────────────────────────────────────────────

def test_404_returns_404_not_500(client):
    resp = client.get("/rota_que_nao_existe")
    assert resp.status_code == 404
