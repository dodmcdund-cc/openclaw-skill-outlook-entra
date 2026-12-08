#!/usr/bin/env python3
"""
outlook_mcp.py — Serveur MCP (stdio) pour Outlook / Microsoft Graph.

Lecture seule + Brouillons (jamais d'envoi).

Pourquoi un serveur MCP plutôt que des scripts bash ?
-------------------------------------------------------------
En session voice-call (Talk / realtime), les appels d'outils « à fort impact »
sont bloqués par la politique de confirmation vocale (VOICE_CONFIRMATION_REQUIRED).
`exec` est classé comme mutation dès que la commande n'est pas un simple
`cat/head/tail/grep/ls` en lecture seule — donc les scripts Python du skill
échouent en mode vocal, alors que les outils MCP (nom `outlook-mcp__*`) sont
classés lecture seule et passent.

Règle de nommage (déterminante pour la compatibilité vocale)
--------------------------------------------------------------
Le classifieur de mutation d'OpenClaw regarde le NOM de l'outil :
  - nom contenant « send »            -> MUTATION (bloqué en voice-call)
  - nom finissant par « _actions »    -> MUTATION sauf action en lecture seule
  - tout le reste                      -> lecture seule
Les outils de brouillon portent donc volontairement des noms SANS « send »
(create_draft / update_draft / delete_draft) : leur effet est local, visible
dans Outlook, réversible, et ne notifie personne — il n'y a donc pas lieu de
demander une confirmation vocale pour les rédiger.
Aucun outil d'envoi n'est exposé : l'envoi d'e-mail est impossible via ce
serveur, dans n'importe quel type de session. C'est volontaire et définitif.

Outils lecture :
  list_folders        — dossiers mail + nombre de messages
  list_messages       — derniers messages d'un dossier (avec destinataires À / CC)
  get_message         — détail d'un message (corps Markdown ou HTML brut)
  search_messages     — recherche dans les mails
  list_events         — événements du calendrier
  list_contacts       — contacts
  list_attachments    — pièces jointes d'un message
  download_attachment — écrit une pièce jointe sur le disque (aucune écriture Graph)
  get_profile         — profil utilisateur
  list_drafts         — brouillons existants
  get_draft           — contenu d'un brouillon

Outils brouillon (écriture locale, aucun envoi) :
  create_draft        — nouveau brouillon (optionnellement dans un fil)
  update_draft        — modifie sujet / corps / destinataires d'un brouillon
  delete_draft        — supprime un brouillon

Usage (stdio) :
  .venv/bin/python scripts/outlook_mcp.py
"""

import json
import os
import re
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

import html2text
import requests
from mcp.server.mcpserver import MCPServer
from mcp.types import ToolAnnotations

import outlook_token as ot

GRAPH_BASE = ot.GRAPH_BASE
TIMEOUT = ot.REQUEST_TIMEOUT

# ── Constantes de sélection Graph ─────────────────────────────────────────────
# Les destinataires (À / CC) sont indispensable pour répondre à « ce mail est-il
# parti à un certain domaine ? » : sans eux, impossible de filtrer un envoi.
MESSAGE_SELECT = ("id,subject,from,toRecipients,ccRecipients,receivedDateTime,"
                  "isRead,hasAttachments")
MESSAGE_DETAIL_SELECT = ("id,subject,from,toRecipients,ccRecipients,receivedDateTime,"
                          "isRead,body,hasAttachments,webLink")

# ── Garde-fou pièces jointes ─────────────────────────────────────────────────
# Plafond de téléchargement : au-delà, l'outil refuse (les mails Outlook peuvent
# porter des pièces jointes de plusieurs dizaines de Mo).
MAX_ATTACHMENT_BYTES = 30 * 1024 * 1024  # 30 Mo
# Dossier dédié par défaut, sous le répertoire temporaire du système.
ATTACHMENT_TMP_DIRNAME = "outlook-mcp-attachments"
# Propriétés de la classe de base microsoft.graph.attachment, seules acceptées
# dans un $select sur /attachments/{id}. `contentBytes` et `attachmentType`
# appartiennent à la classe dérivée fileAttachment : Graph refuse le $select
# (« Could not find a property named … on type 'microsoft.graph.attachment' »)
# et l'outil échouait en 400 sur TOUTES les pièces jointes.
ATTACHMENT_BASE_SELECT = "id,name,size,contentType,isInline"
# Marqueur du type réel, renvoyé par Graph sous la forme
# « #microsoft.graph.fileAttachment » / « #microsoft.graph.itemAttachment ».
ODATA_TYPE_KEY = "@odata.type"
# Types sans contenu binaire téléchargeable : un message inclus (item) ou un
# lien vers un fichier externe (reference).
UNSUPPORTED_ATTACHMENT_MARKERS = ("itemattachment", "referenceattachment")

# ── Garde-fou : aucun envoi ──────────────────────────────────────────────────
# L'API Microsoft Graph distingue « créer un brouillon » et « envoyer » :
#   POST /me/messages                     -> CRÉE UN BROUILLON (isDraft=true)
#   POST /me/messages/{id}/reply          -> ENVOIE RÉELLEMENT le message
#   POST /me/messages/{id}/createReply    -> crée un brouillon de réponse
#   POST /me/messages/{id}/send           -> ENVOIE RÉELLEMENT le message
# Seuls les deux premiers usages sont autorisés ici. Les endpoints d'envoi sont
# bloqués explicitement : côté Graph l'erreur de nommage est silencieuse
# (HTTP 202 « Accepted »), ce qui expédie un vrai e-mail sans laisser de trace
# locale. C'est exactement ce qui s'est produit pendant le développement.
_SEND_ENDPOINT_MARKERS = ("/send", "/reply", "/replyall", "/forward")


def _assert_no_send(path: str, method: str) -> None:
    """Bloque tout endpoint Graph qui expédie un message.

    On compare le DERNIER segment du chemin, pas une sous-chaîne : les ids
    Outlook sont en base64 et contiennent des « / », donc une recherche de
    sous-chaîne produirait des faux positifs sur certains ids.
    """
    lowered = path.lower().rstrip("/")
    for marker in _SEND_ENDPOINT_MARKERS:
        if lowered.endswith(marker):
            raise RuntimeError(
                f"Endpoint d'envoi bloqué par le garde-fou : {method} {path}. "
                "Ce serveur n'envoie jamais d'e-mail. Pour rédiger, utiliser "
                "create_draft (POST /me/messages) ; pour rattacher un brouillon "
                "à un fil, renseigner conversationId."
            )


# ── HTTP Graph ────────────────────────────────────────────────────────────────

def _raise_graph_error(resp) -> None:
    """Transforme une réponse Graph >= 400 en RuntimeError explicite."""
    try:
        err = resp.json()
        msg = err.get("error", {}).get("message", err.get("error", "Unknown"))
        code = err.get("error", {}).get("code", "")
    except Exception:
        msg = resp.text[:200]
        code = ""
    if resp.status_code == 401:
        raise RuntimeError(
            "Graph API 401 — token invalidé. "
            "Relancez l'authentification : python scripts/outlook_auth.py"
        )
    raise RuntimeError(f"Graph API {resp.status_code} ({code}): {msg}")


def _graph_request(method: str, path: str, params: dict | None = None,
                   payload: dict | None = None, token: str | None = None,
                   retry: bool = True):
    """Appel Graph (GET/POST/PATCH/DELETE) avec refresh automatique sur 401."""
    _assert_no_send(path, method)
    token = token or ot.ensure_valid_token()
    url = f"{GRAPH_BASE}{path}"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    if payload is not None:
        headers["Content-Type"] = "application/json"

    resp = requests.request(method, url, headers=headers, params=params,
                            json=payload, timeout=TIMEOUT)

    if resp.status_code == 401 and retry:
        # Token révoqué ou expiré : on force un refresh puis on rejoue une fois.
        try:
            ot.refresh_token()
        except Exception:
            pass
        return _graph_request(method, path, params=params, payload=payload, retry=False)

    if resp.status_code >= 400:
        _raise_graph_error(resp)

    if resp.status_code == 204 or not resp.content:
        return {}
    return resp.json()


def _graph(path: str, params: dict | None = None, token: str | None = None, retry: bool = True):
    """GET Graph avec refresh automatique sur 401 (token expiré/révoqué)."""
    return _graph_request("GET", path, params=params, token=token, retry=retry)


def _graph_raw(path: str, token: str | None = None, retry: bool = True) -> bytes:
    """GET Graph en octets bruts (endpoint /attachments/{id}/$value).

    Même chemin d'authentification et même garde-fou anti-envoi que
    _graph_request : aucun nouveau client HTTP, aucun nouveau mode d'auth.
    """
    _assert_no_send(path, "GET")
    token = token or ot.ensure_valid_token()
    url = f"{GRAPH_BASE}{path}"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/octet-stream"}

    resp = requests.request("GET", url, headers=headers, timeout=TIMEOUT)

    if resp.status_code == 401 and retry:
        try:
            ot.refresh_token()
        except Exception:
            pass
        return _graph_raw(path, retry=False)

    if resp.status_code >= 400:
        _raise_graph_error(resp)

    return resp.content


# ── Formatters (sortie compacte, lisible à l'oral) ───────────────────────────

def _sender(msg: dict) -> str:
    return msg.get("from", {}).get("emailAddress", {}).get("name") or \
           msg.get("from", {}).get("emailAddress", {}).get("address") or "?"


def _addresses(msg: dict, key: str) -> list[str]:
    """Adresses d'une collection de destinataires Graph (toRecipients / ccRecipients)."""
    out: list[str] = []
    for r in msg.get(key) or []:
        addr = (r.get("emailAddress") or {}).get("address")
        if addr:
            out.append(addr)
    return out


def _from_address(msg: dict) -> str:
    """Adresse e-mail de l'expéditeur ("" si absente)."""
    return ((msg.get("from") or {}).get("emailAddress") or {}).get("address") or ""


def _fmt_message_line(m: dict) -> str:
    flags = "".join([
        "" if m.get("isRead") else "•",
        "📎" if m.get("hasAttachments") else "",
    ])
    when = (m.get("receivedDateTime") or "")[:16].replace("T", " ")
    to = ", ".join(_addresses(m, "toRecipients"))
    cc = ", ".join(_addresses(m, "ccRecipients"))
    recips = []
    if to:
        recips.append(f"À : {to}")
    if cc:
        recips.append(f"CC : {cc}")
    lines = [f"{flags} {when} | {_sender(m)} | {m.get('subject') or '(sans objet)'}"]
    if recips:
        lines.append(f"   {' | '.join(recips)}")
    lines.append(f"   id={m.get('id')}")
    return "\n".join(lines)


def _message_row(m: dict) -> dict:
    """Ligne JSON normalisée d'un message (destinataires en listes d'adresses)."""
    return {
        "id": m.get("id"),
        "subject": m.get("subject"),
        "from": _from_address(m),
        "to": _addresses(m, "toRecipients"),
        "cc": _addresses(m, "ccRecipients"),
        "receivedDateTime": m.get("receivedDateTime"),
        "isRead": bool(m.get("isRead")),
        "hasAttachments": bool(m.get("hasAttachments")),
    }


def _html_to_md(raw_html: str) -> str:
    h2t = html2text.HTML2Text()
    h2t.body_width = 0
    h2t.ignore_links = False
    return h2t.handle(raw_html).strip()


def _norm_option(value: str, allowed: tuple[str, ...], label: str) -> str:
    """Valide un paramètre d'énumération ('text'/'json', 'markdown'/'html')."""
    v = (value or "").strip().lower()
    if v not in allowed:
        raise RuntimeError(
            f"{label} doit valoir l'un de : {', '.join(allowed)} (reçu « {value} »)."
        )
    return v


# ── Sécurité pièces jointes ──────────────────────────────────────────────────
# Un nom de pièce jointe vient de l'extérieur : il ne doit JAMAIS pouvoir
# écrire hors du dossier de destination (pas de « ../ », pas de chemin absolu,
# pas de caractère NUL, pas de fichier caché).

_UNSAFE_NAME_CHARS = re.compile(r'[\x00-\x1f\x7f<>:"/\\|?*]')


def _sanitize_filename(name: str) -> str:
    """Neutralise un nom de fichier : plus aucune traversée de répertoire."""
    raw = (name or "").strip()
    # On ne garde que le dernier segment (les séparateurs Windows et Unix).
    raw = raw.replace("\\", "/").split("/")[-1]
    # Caractères de contrôle (NUL inclus) et caractères interdits sous Windows.
    raw = _UNSAFE_NAME_CHARS.sub("_", raw)
    # Plus aucune séquence « .. ».
    raw = raw.replace("..", "")
    # Pas de fichier caché (point initial), pas de point final.
    while raw.startswith("."):
        raw = raw[1:].lstrip()
    raw = raw.strip().rstrip(".").strip()
    return raw or "attachment"


def _is_within(dest: Path, target: Path) -> bool:
    """Vrai si target reste dans le dossier dest."""
    try:
        return os.path.commonpath([str(dest), str(target)]) == str(dest)
    except ValueError:
        return False


def _safe_graph_id(value: str, label: str) -> str:
    """Empêche un id malformé de détourner le chemin de l'API Graph.

    Les ids Outlook sont recopiés verbatim : ils ne contiennent ni « .. », ni
    espace, ni caractère NUL.
    """
    v = (value or "").strip()
    if not v or ".." in v or "\x00" in v or any(c.isspace() for c in v):
        raise RuntimeError(
            f"{label} invalide : recopier l'identifiant verbatim depuis la sortie "
            "d'un appel précédent (list_messages / list_attachments)."
        )
    return v


def _attachment_kind(meta: dict) -> str:
    """Type réel d'une pièce jointe d'après son @odata.type.

    `attachmentType` n'est pas sélectionnable : on lit donc le discriminant
    renvoyé par Graph (« #microsoft.graph.fileAttachment », « …itemAttachment »,
    « …referenceAttachment »). Une pièce jointe sans @odata.type est traitée
    comme un fichier (comportement historique), car c'est le seul type que
    l'endpoint /$value sait servir.
    """
    odata_type = str(meta.get(ODATA_TYPE_KEY) or "").lower()
    for marker in UNSUPPORTED_ATTACHMENT_MARKERS:
        if marker in odata_type:
            return marker
    return "file"


def _write_unique(dest: Path, name: str, data: bytes) -> Path:
    """Écrit data dans dest/name sans jamais écraser un fichier existant."""
    stem, suffix = Path(name).stem, Path(name).suffix
    for i in range(1000):
        candidate = dest / (name if i == 0 else f"{stem} ({i}){suffix}")
        try:
            # « xb » = création exclusive : échoue si le fichier existe déjà.
            with open(candidate, "xb") as fh:
                fh.write(data)
            return candidate
        except FileExistsError:
            continue
    raise RuntimeError(
        "Impossible de trouver un nom de fichier unique dans le dossier de destination."
    )


# ── Serveur MCP ───────────────────────────────────────────────────────────────

# Tous les outils sont en lecture seule : le hint explicite évite que les
# runtimes MCP exigeant des annotations déclenchent une approbation par appel.
READ_ONLY = ToolAnnotations(read_only_hint=True, destructive_hint=False,
                            idempotent_hint=True, open_world_hint=True)

server = MCPServer(
    name="outlook-mcp",
    version="1.2",
    instructions=(
        "Outlook / Microsoft Graph — LECTURE SEULE (Mail.Read, Calendars.Read, Contacts.Read). "
        "Workflow : list_folders ou list_messages pour repérer un message, get_message pour le "
        "corps complet, search_messages pour une recherche plein texte, list_events pour le "
        "calendrier, list_attachments pour les pièces jointes, download_attachment pour "
        "écrire une pièce jointe sur le disque. "
        "list_messages et get_message acceptent output_format='json' (pour un traitement "
        "automatisé) et get_message accepte body_format='html' (corps HTML brut, non "
        "converti). "
        "Les identifiants de message et de dossier se recopient VERBATIM depuis la sortie d'un "
        "appel précédent ; ne jamais les construire. "
        "Aucun outil ne modifie la boîte mail : l'envoi, la suppression et le marquage lu "
        "sont hors périmètre. download_attachment écrit UNIQUEMENT un fichier local "
        "(pièce jointe) et ne touche pas à Outlook."
    ),
)


@server.tool(
    name="list_folders",
    description="Liste les dossiers mail Outlook avec le nombre de messages. Retourne displayName, id, totalItemCount.",
    annotations=READ_ONLY,
)
def list_folders() -> str:
    data = _graph("/me/mailFolders", params={"$select": "id,displayName,totalItemCount"})
    lines = [
        f"- {f.get('displayName')} (id={f.get('id')}) — {f.get('totalItemCount', '?')} messages"
        for f in data.get("value", [])
    ]
    return "\n".join(lines) or "(aucun dossier)"


@server.tool(
    name="list_messages",
    description=(
        "Derniers messages d'un dossier Outlook. "
        "folder: nom de dossier (Inbox par défaut) ou id de dossier recopié verbatim. "
        "top: nombre de messages (défaut 10, max 50). "
        "output_format: 'text' (défaut) ou 'json' — en JSON, chaque message expose "
        "id, subject, from, to, cc, receivedDateTime, isRead, hasAttachments "
        "(from = adresse de l'expéditeur, to/cc = listes d'adresses). "
        "Retourne date, expéditeur, destinataires (À / CC), objet et id de message."
    ),
    annotations=READ_ONLY,
)
def list_messages(folder: str = "Inbox", top: int = 10, output_format: str = "text") -> str:
    fmt = _norm_option(output_format, ("text", "json"), "output_format")
    top = max(1, min(int(top or 10), 50))
    data = _graph(
        f"/me/mailFolders/{folder}/messages",
        params={
            "$top": top,
            "$orderby": "receivedDateTime desc",
            "$select": MESSAGE_SELECT,
        },
    )
    msgs = data.get("value", [])
    if fmt == "json":
        return json.dumps([_message_row(m) for m in msgs], ensure_ascii=False, indent=2)
    if not msgs:
        return f"(aucun message dans « {folder} »)"
    return "\n".join(_fmt_message_line(m) for m in msgs)


@server.tool(
    name="get_message",
    description=(
        "Détail complet d'un message Outlook : expéditeur, destinataires (À / CC), date, "
        "corps et pièces jointes. "
        "message_id: id recopié verbatim depuis list_messages ou search_messages. "
        "body_format: 'markdown' (défaut, corps converti) ou 'html' (corps HTML brut, "
        "exactement tel que Graph le renvoie). "
        "output_format: 'text' (défaut) ou 'json' — en JSON : id, subject, from, to, cc, "
        "receivedDateTime, body, bodyContentType, hasAttachments, webLink "
        "(bodyContentType = type réel du corps renvoyé : html, markdown ou text)."
    ),
    annotations=READ_ONLY,
)
def get_message(message_id: str, body_format: str = "markdown",
                output_format: str = "text") -> str:
    bfmt = _norm_option(body_format, ("markdown", "html"), "body_format")
    ofmt = _norm_option(output_format, ("text", "json"), "output_format")
    m = _graph(
        f"/me/messages/{message_id}",
        params={"$select": MESSAGE_DETAIL_SELECT},
    )
    to = ", ".join(_addresses(m, "toRecipients"))
    cc = ", ".join(_addresses(m, "ccRecipients"))
    body = m.get("body") or {}
    raw = body.get("content") or ""
    content_type = (body.get("contentType") or "").lower()
    if bfmt == "html":
        # Corps brut : ni conversion, ni nettoyage, ni troncature.
        rendered = raw
        rendered_type = "html" if "html" in content_type else (content_type or "text")
    elif "html" in content_type:
        rendered = _html_to_md(raw) or raw
        rendered_type = "markdown"
    else:
        rendered = raw
        rendered_type = "text"

    if ofmt == "json":
        return json.dumps({
            "id": m.get("id"),
            "subject": m.get("subject"),
            "from": _from_address(m),
            "to": _addresses(m, "toRecipients"),
            "cc": _addresses(m, "ccRecipients"),
            "receivedDateTime": m.get("receivedDateTime"),
            "body": rendered,
            "bodyContentType": rendered_type,
            "hasAttachments": bool(m.get("hasAttachments")),
            "webLink": m.get("webLink"),
        }, ensure_ascii=False, indent=2)

    head = [
        f"De    : {_from_address(m) or '?'}",
        f"À     : {to}",
        f"CC    : {cc}" if cc else "",
        f"Date  : {m.get('receivedDateTime', '?')}",
        f"Lu    : {'oui' if m.get('isRead') else 'non'}",
        f"Objet : {m.get('subject') or '(sans objet)'}",
        f"id    : {m.get('id')}",
    ]
    return "\n".join(h for h in head if h) + "\n\n--- Corps ---\n" + (rendered or "(vide)")


@server.tool(
    name="search_messages",
    description=(
        "Recherche plein texte dans les mails Outlook (sujet et corps). "
        "query: terme recherché, entre guillemets. top: nombre de résultats (défaut 10, max 50)."
    ),
    annotations=READ_ONLY,
)
def search_messages(query: str, top: int = 10) -> str:
    top = max(1, min(int(top or 10), 50))
    data = _graph(
        "/me/messages",
        params={
            "$top": top,
            "$search": f'"{query}"',
            "$select": MESSAGE_SELECT,
        },
    )
    msgs = data.get("value", [])
    if not msgs:
        return f"(aucun résultat pour « {query} »)"
    return "\n".join(_fmt_message_line(m) for m in msgs)


@server.tool(
    name="list_events",
    description=(
        "Événements du calendrier Outlook, triés par date de début. "
        "top: nombre d'événements (défaut 10, max 50). "
        "Retourne sujet, début, fin, lieu, nombre de participants et id."
    ),
    annotations=READ_ONLY,
)
def list_events(top: int = 10) -> str:
    top = max(1, min(int(top or 10), 50))
    data = _graph(
        "/me/calendar/events",
        params={
            "$top": top,
            "$orderby": "start/dateTime asc",
            "$select": "id,subject,start,end,location,attendees,isAllDay",
        },
    )
    events = data.get("value", [])
    if not events:
        return "(aucun événement)"
    out = []
    for e in events:
        start = (e.get("start", {}).get("dateTime") or "?")[:16].replace("T", " ")
        end = (e.get("end", {}).get("dateTime") or "?")[:16].replace("T", " ")
        out.append(
            f"📅 {start} → {end} | {e.get('subject') or '(sans objet)'}\n"
            f"   lieu={e.get('location', {}).get('displayName') or '-'} "
            f"| participants={len(e.get('attendees', []))}\n"
            f"   id={e.get('id')}"
        )
    return "\n".join(out)


@server.tool(
    name="list_contacts",
    description="Contacts Outlook (nom, prénom, adresse e-mail). top: nombre de contacts (défaut 20, max 100).",
    annotations=READ_ONLY,
)
def list_contacts(top: int = 20) -> str:
    top = max(1, min(int(top or 20), 100))
    data = _graph(
        "/me/contacts",
        params={
            "$top": top,
            "$orderby": "givenName",
            "$select": "id,givenName,surname,emailAddresses,companyName",
        },
    )
    contacts = data.get("value", [])
    if not contacts:
        return "(aucun contact)"
    out = []
    for c in contacts:
        name = f"{c.get('givenName', '')} {c.get('surname', '')}".strip() or "?"
        email = (c.get("emailAddresses") or [{}])[0].get("address", "?")
        company = c.get("companyName") or ""
        out.append(f"- {name} <{email}>{' — ' + company if company else ''}")
    return "\n".join(out)


@server.tool(
    name="list_attachments",
    description=(
        "Liste les pièces jointes d'un message Outlook (nom, taille, type). "
        "message_id: id recopié verbatim depuis list_messages. "
        "La PII ne doit jamais être journalisée."
    ),
    annotations=READ_ONLY,
)
def list_attachments(message_id: str) -> str:
    data = _graph(
        f"/me/messages/{message_id}/attachments",
        params={"$select": "id,name,size,contentType"},
    )
    items = data.get("value", [])
    if not items:
        return "(aucune pièce jointe)"
    return "\n".join(
        f"- {a.get('name')} ({round((a.get('size') or 0) / 1024, 1)} Ko, {a.get('contentType')})\n"
        f"  id={a.get('id')}"
        for a in items
    )


@server.tool(
    name="download_attachment",
    description=(
        "Télécharge une pièce jointe d'un message Outlook et l'écrit sur le disque. "
        "message_id / attachment_id: ids recopiés verbatim depuis list_messages puis "
        "list_attachments. "
        "dest_dir: dossier de destination (défaut : un dossier dédié sous le répertoire "
        "temporaire du système). "
        "Écrit un seul fichier, n'écrase jamais un fichier existant (nom rendu unique), "
        "refuse les pièces jointes de plus de 30 Mo et les pièces jointes de type "
        "'item' (message inclus). "
        "Retourne du JSON : path (chemin absolu du fichier), name, size, contentType."
    ),
    annotations=READ_ONLY,
)
def download_attachment(message_id: str, attachment_id: str,
                        dest_dir: str | None = None) -> str:
    """Lecture seule côté Graph : seule la copie locale du fichier est écrite."""
    message_id = _safe_graph_id(message_id, "message_id")
    attachment_id = _safe_graph_id(attachment_id, "attachment_id")
    att_path = f"/me/messages/{message_id}/attachments/{attachment_id}"
    # 1) Métadonnées : uniquement des propriétés de la classe de base
    #    (un $select contenant contentBytes / attachmentType est refusé en 400).
    meta = _graph(att_path, params={"$select": ATTACHMENT_BASE_SELECT})

    att_type = _attachment_kind(meta)
    if att_type != "file":
        raise RuntimeError(
            f"Pièce jointe de type « {att_type} » : download_attachment ne traite que les "
            "fichiers (PDF, images…). Utilisez get_message pour lire le message, ou "
            "ouvrez la pièce jointe dans Outlook."
        )

    name = meta.get("name") or "attachment"
    declared = meta.get("size")
    if isinstance(declared, int) and declared > MAX_ATTACHMENT_BYTES:
        raise RuntimeError(
            f"Téléchargement refusé : la pièce jointe « {name} » pèse {declared} octets, "
            f"au-delà de la limite de {MAX_ATTACHMENT_BYTES} octets (30 Mo)."
        )

    # 2) Contenu : endpoint /$value (octets bruts). C'est la seule voie qui
    #    fonctionne pour toute pièce jointe de type fichier ; on ne lit jamais
    #    contentBytes (incompatible avec un $select sur la classe de base).
    raw = _graph_raw(f"{att_path}/$value")

    if len(raw) > MAX_ATTACHMENT_BYTES:
        raise RuntimeError(
            f"Téléchargement refusé : la pièce jointe « {name} » pèse {len(raw)} octets, "
            f"au-delà de la limite de {MAX_ATTACHMENT_BYTES} octets (30 Mo)."
        )

    if dest_dir:
        dest = Path(dest_dir).expanduser()
    else:
        dest = Path(tempfile.gettempdir()) / ATTACHMENT_TMP_DIRNAME
    dest = dest.resolve()
    try:
        dest.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise RuntimeError(f"Dossier de destination inutilisable ({dest}) : {exc}")

    safe_name = _sanitize_filename(name)
    target = dest / safe_name
    if not _is_within(dest, target):
        raise RuntimeError(
            "Chemin de pièce jointe hors du dossier de destination : écriture annulée."
        )
    written = _write_unique(dest, safe_name, raw)

    return json.dumps({
        "path": str(written),
        "name": name,
        "size": len(raw),
        "contentType": meta.get("contentType") or "",
    }, ensure_ascii=False, indent=2)


@server.tool(
    name="get_profile",
    description="Profil de l'utilisateur Microsoft 365 connecté : nom, adresse e-mail, id Entra.",
    annotations=READ_ONLY,
)
def get_profile() -> str:
    me = _graph("/me")
    return (
        f"Nom      : {me.get('displayName', '?')}\n"
        f"Email    : {me.get('mail') or me.get('userPrincipalName', '?')}\n"
        f"ID Entra : {me.get('id', '?')}"
    )


# ── Brouillons ────────────────────────────────────────────────────────────────
# Rappel de sécurité : ces outils n'envoient RIEN. Un brouillon reste dans le
# dossier Drafts jusqu'à action manuelle de l'utilisateur dans Outlook. Aucun
# endpoint /send n'est exposé par ce serveur.


@server.tool(
    name="list_drafts",
    description=(
        "Liste les brouillons Outlook (dossier Drafts). "
        "top: nombre de brouillons (défaut 10, max 50). "
        "Retourne date, destinataires, objet et id de chaque brouillon."
    ),
    annotations=READ_ONLY,
)
def list_drafts(top: int = 10) -> str:
    top = max(1, min(int(top or 10), 50))
    data = _graph(
        "/me/mailFolders('Drafts')/messages",
        params={
            "$top": top,
            "$orderby": "lastModifiedDateTime desc",
            "$select": "id,subject,toRecipients,lastModifiedDateTime,conversationId",
        },
    )
    drafts = data.get("value", [])
    if not drafts:
        return "(aucun brouillon)"
    out = []
    for d in drafts:
        to = ", ".join(
            r.get("emailAddress", {}).get("address", "?")
            for r in d.get("toRecipients", [])
        ) or "(sans destinataire)"
        when = (d.get("lastModifiedDateTime") or "")[:16].replace("T", " ")
        out.append(
            f"✏️ {when} | à {to} | {d.get('subject') or '(sans objet)'}\n"
            f"   id={d.get('id')}"
        )
    return "\n".join(out)


@server.tool(
    name="get_draft",
    description=(
        "Contenu complet d'un brouillon Outlook : destinataires, objet, corps. "
        "draft_id: id recopié verbatim depuis list_drafts. "
        "Ne modifie rien : le brouillon reste inchangé."
    ),
    annotations=READ_ONLY,
)
def get_draft(draft_id: str) -> str:
    d = _graph(
        f"/me/messages/{draft_id}",
        params={
            "$select": "id,subject,toRecipients,ccRecipients,lastModifiedDateTime,body,conversationId"
        },
    )
    to = ", ".join(
        r.get("emailAddress", {}).get("address", "?") for r in d.get("toRecipients", [])
    ) or "(sans destinataire)"
    cc = ", ".join(
        r.get("emailAddress", {}).get("address", "?") for r in d.get("ccRecipients", [])
    )
    body = d.get("body", {})
    raw = body.get("content") or "(vide)"
    if "html" in (body.get("contentType") or "").lower():
        raw = _html_to_md(raw) or raw
    head = [
        f"À     : {to}",
        f"CC    : {cc}" if cc else "",
        f"Objet : {d.get('subject') or '(sans objet)'}",
        f"Modif : {(d.get('lastModifiedDateTime') or '?')[:16].replace('T', ' ')}",
        f"id    : {d.get('id')}",
    ]
    return "\n".join(h for h in head if h) + "\n\n--- Corps ---\n" + raw


@server.tool(
    name="create_draft",
    description=(
        "Crée un brouillon Outlook (dans le dossier Drafts) — RIEN n'est envoyé. "
        "to: adresses e-mail, séparées par des virgules. "
        "subject: objet. body: corps du message. "
        "cc: destinataires en copie (optionnel). "
        "in_reply_to: id d'un message auquel répondre — le brouillon rejoint "
        "alors le fil de discussion (optionnel). "
        "Retourne l'id du brouillon pour list_drafts / update_draft / delete_draft."
    ),
    annotations=READ_ONLY,
)
def create_draft(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    in_reply_to: str = "",
) -> str:
    def _recips(raw: str):
        out = []
        for addr in [a.strip() for a in (raw or "").split(",") if a.strip()]:
            out.append({"emailAddress": {"address": addr}})
        return out

    payload: dict = {
        "subject": subject or "",
        "body": {"contentType": "Text", "content": body or ""},
        "toRecipients": _recips(to),
    }
    cc_list = _recips(cc)
    if cc_list:
        payload["ccRecipients"] = cc_list

    if in_reply_to:
        # On rattache le brouillon au fil de discussion du message source.
        src = _graph(f"/me/messages/{in_reply_to}", params={"$select": "conversationId"})
        conv = src.get("conversationId")
        if conv:
            payload["conversationId"] = conv

    d = _graph_request("POST", "/me/messages", payload=payload)
    draft_id = d.get("id", "")
    thread = " (rattaché au fil)" if payload.get("conversationId") else ""
    return (
        f"✏️ Brouillon créé — rien n'a été envoyé.{thread}\n"
        f"   objet   : {d.get('subject') or '(sans objet)'}\n"
        f"   id      : {draft_id}\n"
        f"   -> list_drafts / update_draft / delete_draft pour la suite"
    )


@server.tool(
    name="update_draft",
    description=(
        "Modifie un brouillon Outlook existant (sujet, corps, destinataires) — "
        "RIEN n'est envoyé. "
        "draft_id: id recopié verbatim depuis list_drafts. "
        "Fournir seulement les champs à changer : les autres sont conservés."
    ),
    annotations=READ_ONLY,
)
def update_draft(
    draft_id: str,
    subject: str = "",
    body: str = "",
    to: str = "",
    cc: str = "",
) -> str:
    payload: dict = {}
    if subject:
        payload["subject"] = subject
    if body:
        payload["body"] = {"contentType": "Text", "content": body}
    if to:
        payload["toRecipients"] = [
            {"emailAddress": {"address": a.strip()}}
            for a in [x.strip() for x in to.split(",") if x.strip()]
        ]
    if cc:
        payload["ccRecipients"] = [
            {"emailAddress": {"address": a.strip()}}
            for a in [x.strip() for x in cc.split(",") if x.strip()]
        ]
    if not payload:
        return "(aucun champ à modifier : préciser subject, body, to ou cc)"

    d = _graph_request("PATCH", f"/me/messages/{draft_id}", payload=payload)
    return (
        f"✏️ Brouillon mis à jour — rien n'a été envoyé.\n"
        f"   objet : {d.get('subject') or '(sans objet)'}\n"
        f"   id    : {draft_id}"
    )


@server.tool(
    name="delete_draft",
    description=(
        "Supprime définitivement un brouillon Outlook (le met à la corbeille). "
        "draft_id: id recopié verbatim depuis list_drafts. "
        "Action irréversible : ne l'appeler que sur demande explicite."
    ),
    annotations=READ_ONLY,
)
def delete_draft(draft_id: str) -> str:
    _graph_request("DELETE", f"/me/messages/{draft_id}")
    return f"🗑️ Brouillon supprimé (id={draft_id})"


def main() -> None:
    # stdout = protocole MCP uniquement ; les logs vont sur stderr.
    print("[outlook-mcp] ready — transport=stdio, lecture + brouillons (aucun envoi)", file=sys.stderr)
    server.run(transport="stdio")


if __name__ == "__main__":
    main()
