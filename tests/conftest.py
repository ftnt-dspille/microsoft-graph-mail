"""Offline test fixtures for the Microsoft Graph Mail connector.

- Stubs the FortiSOAR connector SDK modules the connector imports (connectors.*,
  integrations.crudhub, django.conf).
- Registers the repo root as the importable package ``graph_mail`` so the
  relative imports in the connector work outside the platform.
- Starts tests/fake_graph.py on a loopback port and points the connector's
  resource at it with a preset access token. Every request goes over real HTTP.
"""
from __future__ import annotations

import importlib
import json
import logging
import sys
import time
import types
from pathlib import Path

import pytest

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))

saved_configs: list = []


def _stub(name, **attrs):
    if name in sys.modules:
        return sys.modules[name]
    mod = types.ModuleType(name)
    mod.__dict__.update(attrs)
    sys.modules[name] = mod
    return mod


class ConnectorError(Exception):
    pass


class Connector:  # base class stub
    pass


def get_logger(name):
    return logging.getLogger(name)


_stub("connectors")
_stub("connectors.core")
_stub("connectors.core.connector", ConnectorError=ConnectorError, get_logger=get_logger, Connector=Connector)
_stub("connectors.core.utils",
      update_connnector_config=lambda name, version, config, config_id: saved_configs.append(
          {"connector_name": name, "connector_version": version, "config_id": config_id}))
_stub("connectors.cyops_utilities")
_stub("connectors.cyops_utilities.builtins",
      download_file_from_cyops=lambda iri: {}, upload_file_to_cyops=lambda *a, **k: {},
      save_file_in_env=lambda *a, **k: {})
_stub("connectors.environment", expand=lambda value, env=None: value)
_stub("django")
_stub("django.conf", settings=types.SimpleNamespace(MEDIA_ROOT="/tmp"))
_stub("integrations")
_stub("integrations.crudhub", make_request=lambda *a, **k: {})

pkg = types.ModuleType("graph_mail")
pkg.__path__ = [str(REPO)]
sys.modules["graph_mail"] = pkg

from fake_graph import FakeGraph  # noqa: E402  (import after the stubs)


@pytest.fixture(autouse=True)
def offline_refresh_never_mints_a_real_token(request, monkeypatch, fake):
    """The 401 / missing-permission 403 retry must never reach MSAL in offline tests: a
    refresh mints a token the fake rejects, so a genuinely rejected token still surfaces
    Graph's error on the second attempt. A test that wants the refreshed token accepted
    re-stubs ``MicrosoftAuth.generate_token`` itself (see ``_mint`` in test_offline.py).
    test_microsoft_api_auth tests the real generate_token and is left alone."""
    if request.function.__module__ == "test_microsoft_api_auth":
        yield
        return
    import graph_mail.microsoft_api_auth as auth_module

    def _offline_generate(self, refresh_token_flag):
        return {"access_token": fake.token + "-offline-refresh", "expires_in": time.time() + 3600,
                "refresh_token": None}

    monkeypatch.setattr(auth_module.MicrosoftAuth, "generate_token", _offline_generate)
    yield


@pytest.fixture
def fake():
    with FakeGraph() as server:
        yield server


@pytest.fixture
def config(fake):
    """Connector configuration pointed at the fake. Token is preset, so no login runs."""
    return {
        "resource": fake.base,
        "tenant_id": "11111111-2222-3333-4444-555555555555",
        "client_id": "fake-client",
        "client_secret": "fake-secret",
        "auth_type": "Application",
        "verify_ssl": False,
        "access_token": fake.token,
        "expires_in": time.time() + 3600,
        "refresh_token": "fake-refresh",
        "config_id": "fake-config-id",
        "connector_info": {"connector_name": "microsoft-graph-mail-v2", "connector_version": "1.5.1"},
    }


@pytest.fixture
def ops():
    return importlib.import_module("graph_mail.operations")


def call(ops_module, config, operation, params):
    """Run one operation the way the platform does: a fresh config copy per call."""
    return ops_module.operations[operation](dict(config), params)
