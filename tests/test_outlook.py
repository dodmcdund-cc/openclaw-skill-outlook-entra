"""Tests unitaires pour outlook_entra — skill Microsoft Outlook via OAuth Entra."""

import base64
import json
import os
import sys
import time
from pathlib import Path
from unittest.mock import patch, MagicMock

sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))

import pytest

# ── Fixtures ───────────────────────────────────────────────────────────────────

@pytest.fixture
def token_file_valid(tmp_path):
    """Fichier token temporaire avec expiration future (valide)."""
    f = tmp_path / "tokens.json"
    data = {
        "access_token":  "eyJhbGciOiJSUzI1NiJ9.fake_valid",
        "refresh_token": "0-AQB fake_refresh",
        "expires_in":    3600,
        "expires_at":    time.time() + 3600,
        "token_type":    "Bearer",
        "scope":         "Mail.Read Mail.Send",
    }
    f.write_text(json.dumps(data))
    return f

@pytest.fixture
def token_file_expired(tmp_path):
    """Fichier token expiré."""
    f = tmp_path / "tokens.json"
    data = {
        "access_token":  "eyJhbGciOiJSUzI1NiJ9.fake_expired",
        "refresh_token": "0-AQB fake_refresh",
        "expires_in":    3600,
        "expires_at":    time.time() - 600,
        "token_type":    "Bearer",
        "scope":         "Mail.Read Mail.Send",
    }
    f.write_text(json.dumps(data))
    return f

@pytest.fixture
def mock_env(monkeypatch):
    """Mock os.getenv avec variables de test (TOKEN_FILE à charge du testeur)."""
    env = {
        "AZURE_TENANT_ID":      "test-tenant-id",
        "AZURE_CLIENT_ID":      "test-client-id",
        "AZURE_CLIENT_SECRET":  "test-secret",
        "AZURE_REDIRECT_URI":   "http://localhost",
        "OAUTH_TOKEN_URL":      "https://login.microsoftonline.com/test-tenant-id/oauth2/v2.0/token",
        "OAUTH_DEVICE_CODE_URL":
            "https://login.microsoftonline.com/test-tenant-id/oauth2/v2.0/devicecode",
        "MS_GRAPH_BASE_URL":   "https://graph.microsoft.com/v1.0",
        "SCOPES":               "Mail.Read Mail.Send Calendars.Read Contacts.Read",
        "TOKEN_FILE_KEY":       "",
        "REQUEST_TIMEOUT":     "30",
    }
    for k, v in env.items():
        monkeypatch.setenv(k, v)
    return env

# ── Tests outlook_token ─────────────────────────────────────────────────────────

def test_is_token_expired_valid(token_file_valid, mock_env):
    import outlook_token as ot
    ot.TOKEN_FILE = str(token_file_valid)
    ot.load_env = lambda: None
    token = ot.get_token()
    assert not ot.is_token_expired(token)
    assert ot.is_token_expired(token, margin_seconds=4000)

def test_is_token_expired_expired(token_file_expired, mock_env):
    import outlook_token as ot
    ot.TOKEN_FILE = str(token_file_expired)
    ot.load_env = lambda: None
    token = ot.get_token()
    assert ot.is_token_expired(token)

def test_get_token_ok(token_file_valid, mock_env):
    import outlook_token as ot
    ot.TOKEN_FILE = str(token_file_valid)
    ot.load_env = lambda: None
    token = ot.get_token()
    assert token is not None
    assert "access_token" in token
    assert token["access_token"] == "eyJhbGciOiJSUzI1NiJ9.fake_valid"

def test_get_token_missing():
    import outlook_token as ot
    ot.TOKEN_FILE = "/tmp/this_file_does_not_exist_12345.json"
    assert ot.get_token() is None

def test_save_and_retrieve_token(tmp_path, mock_env):
    import outlook_token as ot
    tf = tmp_path / "new_tokens.json"
    ot.TOKEN_FILE = str(tf)
    ot.load_env = lambda: None
    data = {
        "access_token":  "new_access",
        "refresh_token": "new_refresh",
        "expires_in":    7200,
        "expires_at":    time.time() + 7200,
    }
    ot.save_token(data)
    loaded = ot.get_token()
    assert loaded["access_token"] == "new_access"
    assert loaded["refresh_token"] == "new_refresh"

def test_ensure_valid_token_fresh(token_file_valid, mock_env):
    import outlook_token as ot
    ot.TOKEN_FILE = str(token_file_valid)
    ot.load_env = lambda: None
    mock_req = MagicMock()
    token = ot.ensure_valid_token(mock_req)
    assert token == "eyJhbGciOiJSUzI1NiJ9.fake_valid"
    mock_req.post.assert_not_called()

def test_ensure_valid_token_refresh(token_file_expired, mock_env):
    import outlook_token as ot
    ot.TOKEN_FILE = str(token_file_expired)
    ot.load_env = lambda: None
    mock_resp = MagicMock()
    mock_resp.status_code = 200
    mock_resp.json.return_value = {
        "access_token":  "refreshed_access",
        "refresh_token": "refreshed_refresh",
        "expires_in":    3600,
    }
    mock_req = MagicMock()
    mock_req.post.return_value = mock_resp
    token = ot.ensure_valid_token(mock_req)
    assert token == "refreshed_access"
    mock_req.post.assert_called_once()

def test_ensure_valid_token_no_token(mock_env, monkeypatch):
    import outlook_token as ot
    ot.TOKEN_FILE = "/tmp/no_token_here_123.json"
    ot.load_env = lambda: None
    with pytest.raises(RuntimeError, match="Aucun token trouvé"):
        ot.ensure_valid_token(MagicMock())

# ── Tests outlook_graph helpers ────────────────────────────────────────────────

def test_handle_error_raises():
    from outlook_graph import _handle_error
    resp = MagicMock()
    resp.status_code = 401
    resp.json.return_value = {"error": {"message": "Token expired"}}
    with pytest.raises(RuntimeError, match="Graph API 401"):
        _handle_error(resp)

def test_fmt_message():
    from outlook_graph import fmt_message
    m = {
        "id": "abc123",
        "subject": "Test email",
        "from": {"emailAddress": {"name": "Alice", "address": "alice@example.com"}},
        "receivedDateTime": "2026-04-27T10:00:00Z",
        "isRead": False,
        "hasAttachments": True,
    }
    out = fmt_message(m)
    assert "Test email" in out
    assert "Alice" in out
    assert "abc123" in out

def test_fmt_event():
    from outlook_graph import fmt_event
    e = {
        "id": "evt1",
        "subject": "Réunion",
        "start": {"dateTime": "2026-04-27T14:00:00"},
        "end":   {"dateTime": "2026-04-27T15:00:00"},
        "location": {"displayName": "Salle 42"},
        "attendees": [{"emailAddress": {"address": "bob@example.com"}}],
    }
    out = fmt_event(e)
    assert "Réunion" in out
    assert "Salle 42" in out
    assert "evt1" in out

def test_fmt_contact():
    from outlook_graph import fmt_contact
    c = {
        "id": "c1",
        "givenName": "Jean",
        "surname": "Dupont",
        "emailAddresses": [{"address": "jean@example.com"}],
    }
    out = fmt_contact(c)
    assert "Jean" in out
    assert "jean@example.com" in out


# ── Tests outlook_mcp (serveur MCP — Graph entièrement mocké, aucun réseau) ─────

RAW_HTML = (
    "<html>\n"
    "  <body>\n"
    "    <p>Bonjour &amp; bienvenue</p>\n"
    "  </body>\n"
    "</html>"
)

SAMPLE_MESSAGE = {
    "id": "msg-1",
    "subject": "Réservation",
    "from": {"emailAddress": {"name": "Alice", "address": "alice@exemple.com"}},
    "toRecipients": [{"emailAddress": {"name": "Bob", "address": "bob@cible.com"}}],
    "ccRecipients": [{"emailAddress": {"name": "Carol", "address": "carol@cible.com"}}],
    "receivedDateTime": "2026-04-27T10:00:00Z",
    "isRead": True,
    "hasAttachments": True,
    "body": {"contentType": "html", "content": RAW_HTML},
    "webLink": "https://outlook.office365.com/mail/inbox/msg-1",
}


@pytest.fixture
def om():
    """Module outlook_mcp (import seul : aucun appel réseau, aucun token touché)."""
    pytest.importorskip("mcp", reason="paquet 'mcp' requis pour tester le serveur MCP")
    import outlook_mcp
    return outlook_mcp


def _mock_graph(om, monkeypatch, payload, calls=None):
    """Remplace _graph par un faux GET qui enregistre les appels."""
    def _fake_graph(path, params=None, token=None, retry=True):
        if calls is not None:
            calls.append((path, params or {}))
        return payload
    monkeypatch.setattr(om, "_graph", _fake_graph)


def _attachment_meta(name="booking.pdf", content=b"%PDF-1.4 fake", odata_type=None):
    """Métadonnées d'une pièce jointe telles que Graph les renvoie.

    Un $select sur /attachments/{id} ne peut contenir que des propriétés de la
    classe de base microsoft.graph.attachment : ni contentBytes ni
    attachmentType. Le type réel est porté par @odata.type.
    """
    return {
        "id": "att-1",
        "name": name,
        "size": len(content),
        "contentType": "application/pdf",
        "isInline": False,
        "@odata.type": odata_type or "#microsoft.graph.fileAttachment",
    }


def _mock_raw(om, monkeypatch, content, calls=None):
    """Remplace _graph_raw par un faux GET binaire qui enregistre les appels."""
    def _fake_raw(path, token=None, retry=True):
        if calls is not None:
            calls.append(path)
        return content
    monkeypatch.setattr(om, "_graph_raw", _fake_raw)


# (a) Destinataires visibles dans list_messages

def test_list_messages_text_exposes_recipients(om, monkeypatch):
    calls = []
    _mock_graph(om, monkeypatch, {"value": [SAMPLE_MESSAGE]}, calls)

    out = om.list_messages(folder="SentItems", top=5)

    assert "bob@cible.com" in out
    assert "carol@cible.com" in out
    assert "msg-1" in out
    path, params = calls[0]
    assert path == "/me/mailFolders/SentItems/messages"
    assert "toRecipients" in params["$select"]
    assert "ccRecipients" in params["$select"]


def test_list_messages_json_rows(om, monkeypatch):
    _mock_graph(om, monkeypatch, {"value": [SAMPLE_MESSAGE]})

    rows = json.loads(om.list_messages(folder="SentItems", output_format="json"))

    assert len(rows) == 1
    row = rows[0]
    assert set(row) == {"id", "subject", "from", "to", "cc", "receivedDateTime",
                        "isRead", "hasAttachments"}
    assert row["id"] == "msg-1"
    assert row["from"] == "alice@exemple.com"
    assert row["to"] == ["bob@cible.com"]
    assert row["cc"] == ["carol@cible.com"]
    assert row["hasAttachments"] is True


def test_search_messages_select_includes_recipients(om, monkeypatch):
    calls = []
    _mock_graph(om, monkeypatch, {"value": [SAMPLE_MESSAGE]}, calls)

    out = om.search_messages("réservation", top=3)

    assert "bob@cible.com" in out
    _, params = calls[0]
    assert "toRecipients" in params["$select"]
    assert "ccRecipients" in params["$select"]


# (b) get_message : corps HTML brut + sorties JSON

def test_get_message_html_body_is_raw(om, monkeypatch):
    _mock_graph(om, monkeypatch, SAMPLE_MESSAGE)

    out = om.get_message("msg-1", body_format="html")

    assert RAW_HTML in out          # HTML brut, non converti
    assert "Bonjour &amp; bienvenue" in out
    assert "<p>" in out


def test_get_message_html_body_in_json(om, monkeypatch):
    _mock_graph(om, monkeypatch, SAMPLE_MESSAGE)

    row = json.loads(om.get_message("msg-1", body_format="html", output_format="json"))

    assert set(row) == {"id", "subject", "from", "to", "cc", "receivedDateTime",
                        "body", "bodyContentType", "hasAttachments", "webLink"}
    assert row["body"] == RAW_HTML
    assert row["bodyContentType"] == "html"
    assert row["to"] == ["bob@cible.com"]
    assert row["cc"] == ["carol@cible.com"]
    assert row["webLink"] == SAMPLE_MESSAGE["webLink"]


def test_get_message_markdown_is_default(om, monkeypatch):
    _mock_graph(om, monkeypatch, SAMPLE_MESSAGE)

    out = om.get_message("msg-1")

    assert "<p>" not in out
    assert "Bonjour & bienvenue" in out


def test_get_message_rejects_unknown_format(om, monkeypatch):
    _mock_graph(om, monkeypatch, SAMPLE_MESSAGE)

    with pytest.raises(RuntimeError, match="body_format"):
        om.get_message("msg-1", body_format="txt")


# (c) download_attachment

def test_download_attachment_writes_file(om, monkeypatch, tmp_path):
    content = b"%PDF-1.4 fake pdf bytes"
    _mock_graph(om, monkeypatch, _attachment_meta(content=content))
    _mock_raw(om, monkeypatch, content)
    monkeypatch.setattr(
        om, "_graph_request",
        lambda *a, **k: pytest.fail("download_attachment ne doit utiliser que des GET"),
    )

    res = json.loads(om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path)))

    path = Path(res["path"])
    assert path.is_file()
    assert path.read_bytes() == content
    assert path.parent == tmp_path.resolve()
    assert res["name"] == "booking.pdf"
    assert res["size"] == len(content)
    assert res["contentType"] == "application/pdf"


def test_download_attachment_uses_graph_get_path(om, monkeypatch, tmp_path):
    calls, raw_calls = [], []
    _mock_graph(om, monkeypatch, _attachment_meta(), calls)
    _mock_raw(om, monkeypatch, b"%PDF-1.4 fake", raw_calls)

    om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path))

    path, params = calls[0]
    assert path == "/me/messages/msg-1/attachments/att-1"
    assert raw_calls == ["/me/messages/msg-1/attachments/att-1/$value"]


def test_download_attachment_select_is_base_class_only(om, monkeypatch, tmp_path):
    """Régression : un $select avec contentBytes / attachmentType est refusé en 400.

    Graph expose /attachments/{id} comme microsoft.graph.attachment ; seules les
    propriétés de la classe de base y sont sélectionnables. Le test échoue si
    l'une de ces deux propriétés dérivées réapparaît dans le $select.
    """
    calls = []
    _mock_graph(om, monkeypatch, _attachment_meta(), calls)
    _mock_raw(om, monkeypatch, b"%PDF-1.4 fake")

    om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path))

    _, params = calls[0]
    selected = {p.strip() for p in params["$select"].split(",")}
    assert "contentBytes" not in selected
    assert "attachmentType" not in selected
    assert selected <= {"id", "name", "size", "contentType", "isInline"}


def test_download_attachment_sanitizes_name(om, monkeypatch, tmp_path):
    _mock_graph(om, monkeypatch, _attachment_meta(name="../../etc/passwd"))
    _mock_raw(om, monkeypatch, b"x")

    res = json.loads(om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path)))

    path = Path(res["path"]).resolve()
    assert path.parent == tmp_path.resolve()     # jamais hors du dossier demandé
    assert ".." not in path.name
    assert path.name == "passwd"
    assert res["name"] == "../../etc/passwd"    # le nom d'origine est conservé dans le JSON


def test_download_attachment_sanitizes_separators_and_nul(om, monkeypatch, tmp_path):
    _mock_graph(om, monkeypatch, _attachment_meta(name="..\\..\\evil\x00.pdf"))
    _mock_raw(om, monkeypatch, b"x")

    res = json.loads(om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path)))

    path = Path(res["path"]).resolve()
    assert path.parent == tmp_path.resolve()
    assert "/" not in path.name and "\\" not in path.name
    assert "\x00" not in path.name


def test_download_attachment_never_overwrites(om, monkeypatch, tmp_path):
    content = b"%PDF-1.4 fake pdf bytes"
    existing = tmp_path / "booking.pdf"
    existing.write_bytes(b"ORIGINAL")
    _mock_graph(om, monkeypatch, _attachment_meta(content=content))
    _mock_raw(om, monkeypatch, content)

    res = json.loads(om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path)))

    assert existing.read_bytes() == b"ORIGINAL"       # le fichier existant est intact
    new = Path(res["path"])
    assert new != existing
    assert new.name == "booking (1).pdf"
    assert new.read_bytes() == content


def test_download_attachment_refuses_oversized(om, monkeypatch, tmp_path):
    meta = _attachment_meta(content=b"x")
    meta["size"] = om.MAX_ATTACHMENT_BYTES + 1
    _mock_graph(om, monkeypatch, meta)
    _mock_raw(om, monkeypatch, b"x")

    with pytest.raises(RuntimeError, match="30 Mo"):
        om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path))


def test_download_attachment_refuses_oversized_content(om, monkeypatch, tmp_path):
    monkeypatch.setattr(om, "MAX_ATTACHMENT_BYTES", 8)
    meta = _attachment_meta(content=b"0123456789")
    meta.pop("size")                                  # taille Graph absente
    _mock_graph(om, monkeypatch, meta)
    _mock_raw(om, monkeypatch, b"0123456789")

    with pytest.raises(RuntimeError, match="octets"):
        om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path))


def test_download_attachment_rejects_item_attachment(om, monkeypatch, tmp_path):
    meta = _attachment_meta(
        content=b"{}", odata_type="#microsoft.graph.itemAttachment")
    _mock_graph(om, monkeypatch, meta)
    monkeypatch.setattr(
        om, "_graph_raw",
        lambda *a, **k: pytest.fail(
            "aucun téléchargement ne doit être tenté sur un message inclus"))

    with pytest.raises(RuntimeError, match="item"):
        om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path))


def test_download_attachment_rejects_reference_attachment(om, monkeypatch, tmp_path):
    meta = _attachment_meta(
        content=b"", odata_type="#microsoft.graph.referenceAttachment")
    _mock_graph(om, monkeypatch, meta)
    monkeypatch.setattr(
        om, "_graph_raw",
        lambda *a, **k: pytest.fail(
            "aucun téléchargement ne doit être tenté sur une pièce jointe de type lien"))

    with pytest.raises(RuntimeError, match="reference"):
        om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path))


def test_download_attachment_reads_content_from_value_endpoint(om, monkeypatch, tmp_path):
    """Le contenu vient de /$value : contentBytes n'est plus jamais lu."""
    content = b"raw attachment bytes"
    meta = _attachment_meta(content=content)
    meta["contentBytes"] = base64.b64encode(b"CONTENU OBSOLETE").decode()
    _mock_graph(om, monkeypatch, meta)
    seen = []
    _mock_raw(om, monkeypatch, content, seen)

    res = json.loads(om.download_attachment("msg-1", "att-1", dest_dir=str(tmp_path)))

    assert seen == ["/me/messages/msg-1/attachments/att-1/$value"]
    assert Path(res["path"]).read_bytes() == content
    assert res["size"] == len(content)


def test_download_attachment_default_dir_under_temp(om, monkeypatch, tmp_path):
    _mock_graph(om, monkeypatch, _attachment_meta())
    _mock_raw(om, monkeypatch, b"%PDF-1.4 fake")
    monkeypatch.setattr(om.tempfile, "gettempdir", lambda: str(tmp_path))

    res = json.loads(om.download_attachment("msg-1", "att-1"))

    assert Path(res["path"]).parent == (tmp_path / "outlook-mcp-attachments").resolve()


def test_graph_raw_keeps_send_guard(om):
    with pytest.raises(RuntimeError, match="envoi"):
        om._graph_raw("/me/messages/msg-1/send")


def test_download_attachment_rejects_traversal_ids(om, monkeypatch, tmp_path):
    _mock_graph(om, monkeypatch, _attachment_meta())
    _mock_raw(om, monkeypatch, b"x")

    with pytest.raises(RuntimeError, match="invalid"):
        om.download_attachment("../../send", "att-1", dest_dir=str(tmp_path))
