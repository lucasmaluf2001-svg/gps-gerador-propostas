"""Fixtures compartilhadas pelos testes."""
import pytest
from gps_inter_risk import app as flask_app


@pytest.fixture()
def app():
    flask_app.config.update({
        "TESTING": True,
        "SECRET_KEY": "chave-de-teste",
    })
    yield flask_app


@pytest.fixture()
def client(app):
    return app.test_client()
