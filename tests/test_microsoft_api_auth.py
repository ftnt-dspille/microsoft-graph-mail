"""Token acquisition, caching and refresh (microsoft_api_auth.py), with msal faked at its token endpoint.

msal's ConfidentialClientApplication (app-only) and ClientApplication (delegated) are replaced by
recorders that return a scripted token response, so every branch runs without a tenant. The two
config stores are both covered: the platform's connector config (update_connnector_config) and the
legacy config.conf file used on platforms that do not have it (CONFIG_SUPPORTS_TOKEN False), which
is written under tmp_path.
"""
from __future__ import annotations

import base64
import importlib
import time
from configparser import RawConfigParser

import pytest

auth = importlib.import_module("graph_mail.microsoft_api_auth")
const = importlib.import_module("graph_mail.const")
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError
INFO = {"connector_name": "microsoft-graph-mail-v2", "connector_version": "2.0.0"}
APP = const.AUTH_USING_APP
DELEGATED = const.AUTH_BEHALF_OF_USER


class MsalFake:
    """Stands in for one msal application instance. ``result`` is what its token call returns."""

    def __init__(self, result):
        self.result = result
        self.calls = []

    def build(self, kind):
        fake = self

        class _App:
            def __init__(self_inner, client_id, authority=None, client_credential=None):
                fake.calls.append(("init", kind, client_id, authority, client_credential))

            def acquire_token_for_client(self_inner, scopes):
                fake.calls.append(("client", scopes))
                return fake.result

            def acquire_token_by_authorization_code(self_inner, code, scopes, redirect_uri):
                fake.calls.append(("code", code, scopes, redirect_uri))
                return fake.result

            def acquire_token_by_refresh_token(self_inner, refresh_token, scopes):
                fake.calls.append(("refresh", refresh_token, scopes))
                return fake.result

        return _App


def _ok(expires_in=3600, **extra):
    body = {"access_token": "graph-access", "expires_in": expires_in, "token_type": "Bearer"}
    body.update(extra)
    return body


def _app_config(**extra):
    base = {"config_id": "cfg-1", "client_id": "app-id", "client_secret": "app-secret", "tenant_id": "tenant-guid",
            "resource": "graph.microsoft.com", "verify_ssl": True, "auth_type": APP}
    base.update(extra)
    return base


def _delegated_config(**extra):
    return _app_config(auth_type=DELEGATED, code="auth-code", **extra)


@pytest.fixture
def platform_store(monkeypatch):
    """The connector-config store (CONFIG_SUPPORTS_TOKEN True): records the writes."""
    saved = []
    monkeypatch.setattr(auth, "CONFIG_SUPPORTS_TOKEN", True)
    monkeypatch.setattr(auth, "update_connnector_config",
                        lambda name, version, config, config_id: saved.append((dict(config), config_id)))
    return saved


@pytest.fixture
def file_store(monkeypatch, tmp_path):
    """The legacy config.conf store (CONFIG_SUPPORTS_TOKEN False), under tmp_path."""
    path = tmp_path / "config.conf"
    monkeypatch.setattr(auth, "CONFIG_SUPPORTS_TOKEN", False)
    monkeypatch.setattr(auth, "configfile", str(path), raising=False)
    return path


def _msal(monkeypatch, result, kind="app"):
    fake = MsalFake(result)
    monkeypatch.setattr(auth, "ConfidentialClientApplication", fake.build("confidential"))
    monkeypatch.setattr(auth, "ClientApplication", fake.build("public"))
    return fake


# ---------------------------------------------------------------------------
# Construction and time handling
# ---------------------------------------------------------------------------

def test_app_flow_authority_is_the_configs_tenant():
    ms = auth.MicrosoftAuth(_app_config())
    assert ms.authority_url == "https://login.microsoftonline.com/tenant-guid"
    assert ms.scope == ["https://graph.microsoft.com/.default"]
    assert not hasattr(ms, "authorized_code")


def test_delegated_flow_keeps_the_code_and_defaults_no_redirect():
    ms = auth.MicrosoftAuth(_delegated_config())
    assert ms.authorized_code == "auth-code"
    assert ms.redirect_url is None
    assert ms.refresh_token == ""


def test_delegated_flow_uses_a_given_redirect_url():
    assert auth.MicrosoftAuth(_delegated_config(redirect_url="https://app.invalid/cb")).redirect_url == \
        "https://app.invalid/cb"


def test_convert_ts_epoch_accepts_an_epoch_and_a_timestamp_string():
    ms = auth.MicrosoftAuth(_app_config())
    now = time.time()
    assert abs(ms.convert_ts_epoch(now) - int(now)) < 1.0
    assert ms.convert_ts_epoch("2030-01-02 03:04:05.000000") == \
        time.mktime(time.strptime("2030-01-02 03:04:05", "%Y-%m-%d %H:%M:%S"))


def test_encode_token_is_base64_of_the_utf8_token():
    ms = auth.MicrosoftAuth(_app_config())
    assert base64.b64decode(ms.encode_token("tok-é")) == "tok-é".encode("utf-8")


def test_encode_token_failure_is_logged_and_yields_nothing():
    ms = auth.MicrosoftAuth(_app_config())
    assert ms.encode_token(None) is None


# ---------------------------------------------------------------------------
# generate_token
# ---------------------------------------------------------------------------

def test_app_token_is_acquired_for_the_client_and_expiry_is_absolute(monkeypatch):
    fake = _msal(monkeypatch, _ok(3600))
    before = time.time()
    resp = auth.MicrosoftAuth(_app_config()).generate_token(False)
    assert resp["access_token"] == "graph-access"
    assert before + 3600 <= resp["expires_in"] <= time.time() + 3600
    assert fake.calls[0] == ("init", "confidential", "app-id",
                             "https://login.microsoftonline.com/tenant-guid", "app-secret")
    assert fake.calls[1] == ("client", ["https://graph.microsoft.com/.default"])


def test_app_token_without_expires_in_has_no_expiry(monkeypatch):
    _msal(monkeypatch, {"access_token": "t"})
    assert auth.MicrosoftAuth(_app_config()).generate_token(False)["expires_in"] is None


def test_token_endpoint_error_is_a_connector_error(monkeypatch):
    _msal(monkeypatch, {"error": "invalid_client", "error_description": "Secret expired."})
    with pytest.raises(ConnectorError) as err:
        auth.MicrosoftAuth(_app_config()).generate_token(False)
    assert "invalid_client" in str(err.value)


def test_delegated_first_token_exchanges_the_code(monkeypatch):
    fake = _msal(monkeypatch, _ok())
    auth.MicrosoftAuth(_delegated_config(redirect_url="https://app.invalid/cb")).generate_token(False)
    assert fake.calls[1] == ("code", "auth-code", const.SCOPE, "https://app.invalid/cb")


def test_delegated_refresh_uses_the_refresh_token(monkeypatch):
    fake = _msal(monkeypatch, _ok(refresh_token="rt-new"))
    ms = auth.MicrosoftAuth(_delegated_config())
    ms.refresh_token = "rt-old"
    resp = ms.generate_token(True)
    assert resp["refresh_token"] == "rt-new"
    assert fake.calls[1] == ("refresh", "rt-old", const.SCOPE)


def test_unexpected_token_failure_is_wrapped(monkeypatch):
    class Boom:
        def __init__(self, *a, **k):
            pass

        def acquire_token_for_client(self, scopes):
            raise RuntimeError("msal exploded")

    monkeypatch.setattr(auth, "ConfidentialClientApplication", Boom)
    with pytest.raises(ConnectorError) as err:
        auth.MicrosoftAuth(_app_config()).generate_token(False)
    assert "msal exploded" in str(err.value)


def test_delegated_refresh_failure_names_the_refresh(monkeypatch):
    class Boom:
        def __init__(self, *a, **k):
            pass

        def acquire_token_by_refresh_token(self, refresh_token, scopes):
            raise RuntimeError("network down")

    monkeypatch.setattr(auth, "ClientApplication", Boom)
    ms = auth.MicrosoftAuth(_delegated_config())
    ms.refresh_token = "rt"
    with pytest.raises(ConnectorError) as err:
        ms.acquire_token_by_authorization_code(True)
    assert "Error in token generation using refresh token" in str(err.value)


# ---------------------------------------------------------------------------
# validate_token: platform store
# ---------------------------------------------------------------------------

def test_validate_refuses_a_config_with_no_token(platform_store):
    with pytest.raises(ConnectorError) as err:
        auth.MicrosoftAuth(_app_config()).validate_token(_app_config(), INFO)
    assert "Unauthorized" in str(err.value)


def test_validate_returns_the_cached_bearer_while_valid(monkeypatch, platform_store):
    _msal(monkeypatch, {"error": "must not be called"})
    cfg = _app_config(access_token="cached", expires_in=time.time() + 600, refresh_token=None)
    assert auth.MicrosoftAuth(cfg).validate_token(cfg, INFO) == "Bearer cached"
    assert platform_store == []


def test_validate_refreshes_an_expired_token_and_saves_the_config(monkeypatch, platform_store):
    _msal(monkeypatch, _ok(3600))
    cfg = _app_config(access_token="stale", expires_in=time.time() - 60, refresh_token=None)
    assert auth.MicrosoftAuth(cfg).validate_token(cfg, INFO) == "Bearer graph-access"
    assert cfg["access_token"] == "graph-access"
    saved, config_id = platform_store[0]
    assert config_id == "cfg-1" and saved["access_token"] == "graph-access"


def test_validate_refresh_for_a_delegated_user_keeps_the_new_refresh_token(monkeypatch, platform_store):
    fake = _msal(monkeypatch, _ok(refresh_token="rt-2"))
    cfg = _delegated_config(access_token="stale", expires_in=time.time() - 60, refresh_token="rt-1")
    auth.MicrosoftAuth(cfg).validate_token(cfg, INFO)
    assert fake.calls[1] == ("refresh", "rt-1", const.SCOPE)
    assert cfg["refresh_token"] == "rt-2"


# ---------------------------------------------------------------------------
# legacy file store (CONFIG_SUPPORTS_TOKEN False)
# ---------------------------------------------------------------------------

def _section(client_id="app-id"):
    return "Microsoft-API-Auth-{0}".format(client_id)


def test_first_use_writes_the_token_into_the_config_file(monkeypatch, file_store):
    _msal(monkeypatch, _ok(3600))
    config = auth.MicrosoftAuth(_app_config()).handle_config(_section())
    assert config.has_section(_section())
    assert file_store.exists()
    reread = RawConfigParser()
    reread.read(file_store)
    assert base64.b64decode(reread.get(_section(), "access_token")) == b"graph-access"


def test_file_store_with_no_section_gets_a_new_token(monkeypatch, file_store):
    _msal(monkeypatch, _ok(3600))
    file_store.write_text("[Other]\nx = 1\n")
    auth.MicrosoftAuth(_app_config()).handle_config(_section())
    reread = RawConfigParser()
    reread.read(file_store)
    assert reread.has_section(_section()) and reread.has_section("Other")


def test_file_store_failure_is_a_connector_error(monkeypatch, tmp_path):
    _msal(monkeypatch, _ok(3600))
    monkeypatch.setattr(auth, "CONFIG_SUPPORTS_TOKEN", False)
    monkeypatch.setattr(auth, "configfile", str(tmp_path / "missing-dir" / "config.conf"), raising=False)
    with pytest.raises(ConnectorError):
        auth.MicrosoftAuth(_app_config()).handle_config(_section())


def test_file_store_remove_drops_only_that_section(monkeypatch, file_store):
    _msal(monkeypatch, _ok(3600))
    file_store.write_text("[{0}]\naccess_token = x\n[Keep]\ny = 2\n".format(_section()))
    auth.MicrosoftAuth(_app_config()).remove_config()
    reread = RawConfigParser()
    reread.read(file_store)
    assert not reread.has_section(_section())
    assert reread.get("Keep", "y") == "2"


def test_file_store_validate_returns_the_stored_token_while_valid(monkeypatch, file_store):
    _msal(monkeypatch, {"error": "must not be called"})
    ms = auth.MicrosoftAuth(_app_config())
    config = RawConfigParser()
    config.add_section(_section())
    config.set(_section(), "expires_in", str(time.time() + 600))
    config.set(_section(), "access_token", ms.encode_token("stored-token").decode("utf-8"))
    with open(file_store, "w") as fobj:
        config.write(fobj)
    assert ms.validate_token(_app_config(), INFO) == "Bearer stored-token"


def test_file_store_validate_refreshes_and_rewrites_an_expired_token(monkeypatch, file_store):
    _msal(monkeypatch, _ok(3600, refresh_token="rt-2"))
    ms = auth.MicrosoftAuth(_app_config())
    config = RawConfigParser()
    config.add_section(_section())
    config.set(_section(), "expires_in", str(time.time() - 60))
    config.set(_section(), "refresh_token", "rt-1")
    config.set(_section(), "access_token", ms.encode_token("old").decode("utf-8"))
    with open(file_store, "w") as fobj:
        config.write(fobj)
    assert ms.validate_token(_app_config(), INFO) == "Bearer graph-access"
    reread = RawConfigParser()
    reread.read(file_store)
    assert base64.b64decode(reread.get(_section(), "access_token")) == b"graph-access"


def test_file_store_validate_failure_is_a_connector_error(monkeypatch, file_store):
    _msal(monkeypatch, {"error": "invalid_grant"})
    ms = auth.MicrosoftAuth(_app_config())
    config = RawConfigParser()
    config.add_section(_section())
    config.set(_section(), "expires_in", str(time.time() - 60))
    config.set(_section(), "refresh_token", "rt")
    config.set(_section(), "access_token", ms.encode_token("old").decode("utf-8"))
    with open(file_store, "w") as fobj:
        config.write(fobj)
    with pytest.raises(ConnectorError):
        ms.validate_token(_app_config(), INFO)


# ---------------------------------------------------------------------------
# _check_health: the connector's entry point, on both stores
# ---------------------------------------------------------------------------

def _health_config(**extra):
    cfg = _app_config(connector_info=dict(INFO), **extra)
    return cfg


def test_health_check_acquires_and_saves_a_token_when_none_is_stored(monkeypatch, platform_store):
    _msal(monkeypatch, _ok(3600, refresh_token=None))
    cfg = _health_config()
    assert auth._check_health(cfg) is True
    assert cfg["access_token"] == "graph-access"
    assert platform_store and platform_store[0][1] == "cfg-1"


def test_health_check_validates_an_app_token_that_is_present(monkeypatch, platform_store):
    _msal(monkeypatch, {"error": "must not be called"})
    cfg = _health_config(access_token="have", expires_in=time.time() + 600, refresh_token=None)
    assert auth._check_health(cfg) is True
    assert platform_store == []


def test_health_check_refuses_an_app_config_whose_token_is_empty(monkeypatch, platform_store):
    _msal(monkeypatch, _ok())
    cfg = _health_config(access_token="", expires_in=time.time() + 600)
    with pytest.raises(ConnectorError) as err:
        auth._check_health(cfg)
    assert "Unauthorized" in str(err.value)


def test_health_check_validates_a_delegated_config(monkeypatch, platform_store):
    _msal(monkeypatch, _ok())
    cfg = _health_config(auth_type=DELEGATED, code="c", access_token="have", expires_in=time.time() + 600,
                         refresh_token="rt")
    assert auth._check_health(cfg) is True


def test_health_check_failure_is_a_connector_error(monkeypatch, platform_store):
    _msal(monkeypatch, {"error": "invalid_client", "error_description": "wrong"})
    with pytest.raises(ConnectorError):
        auth._check_health(_health_config())


def test_health_check_on_the_file_store_resets_then_writes(monkeypatch, file_store):
    _msal(monkeypatch, _ok(3600))
    file_store.write_text("[{0}]\naccess_token = old\n".format(_section()))
    assert auth._check_health(_health_config()) is True
    reread = RawConfigParser()
    reread.read(file_store)
    assert base64.b64decode(reread.get(_section(), "access_token")) == b"graph-access"


def test_existing_section_is_not_re_read_from_files_named_after_sections(monkeypatch, file_store, tmp_path):
    # handle_config used to call config.read(config): read() iterates the parser's section names and opens
    # each as a file in the working directory, so a file named DEFAULT there leaked its options in.
    _msal(monkeypatch, {"error": "must not be called"})
    file_store.write_text("[{0}]\naccess_token = x\n".format(_section()))
    (tmp_path / "DEFAULT").write_text("[DEFAULT]\nleak = yes\n")
    monkeypatch.chdir(tmp_path)
    config = auth.MicrosoftAuth(_app_config()).handle_config(_section())
    assert not config.has_option("DEFAULT", "leak")
    assert config.get(_section(), "access_token") == "x"
