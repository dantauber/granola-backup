#!/usr/bin/env python3
"""Back up Granola meeting notes to a folder (OneDrive > Documents by default).

Talks to Granola's official MCP server (https://mcp.granola.ai/mcp) using OAuth.
Standard library only; works with the macOS system Python (3.9+).

Usage:
    python3 backup.py --login     # one-time: sign in through the browser
    python3 backup.py             # back up all notes Granola will return
    python3 backup.py --dest DIR  # write somewhere other than the default

Each meeting is saved as a Word document, with its full transcript and any
attached photos beside it, plus Granola's raw data in _raw/.
Notes are never deleted from the backup. If a note changes in Granola, its file
is overwritten; OneDrive's version history keeps the earlier copies.
"""

import argparse
import base64
import html
import http.client
import json
import re
import ssl
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from datetime import datetime
from pathlib import Path

from docx_writer import Document, add_markdown

MCP_URL = "https://mcp.granola.ai/mcp"
AUTH_BASE = "https://mcp-auth.granola.ai/oauth2"
DEVICE_GRANT = "urn:ietf:params:oauth:grant-type:device_code"
SCOPES = "openid email profile offline_access"

KEYCHAIN_SERVICE = "granola-backup"
KEYCHAIN_ACCOUNT = "oauth"

HERE = Path(__file__).resolve().parent
STATE_FILE = HERE / "state.json"
DEFAULT_DEST = Path.home() / "Library/CloudStorage/OneDrive-Personal/Documents/Granola Backup"


def log(msg):
    print(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}", flush=True)


# ---------------------------------------------------------------------------
# HTTP helpers

# Seconds to wait before each retry after a network error.
NETWORK_RETRY_WAITS = (5, 15, 45, 120)


def http_json(url, data=None, form=None, headers=None):
    """POST JSON or form data (or GET when neither) and return (status, headers, body).

    Timeouts, dropped connections and failed DNS lookups are retried. That can
    send a request twice, which is safe here: the script only reads from Granola.
    HTTP error statuses are returned to the caller, not retried.
    """
    headers = dict(headers or {})
    body = None
    if data is not None:
        body = json.dumps(data).encode()
        headers.setdefault("Content-Type", "application/json")
    elif form is not None:
        body = urllib.parse.urlencode(form).encode()
        headers.setdefault("Content-Type", "application/x-www-form-urlencoded")
    req = urllib.request.Request(url, data=body, headers=headers)
    for wait in (*NETWORK_RETRY_WAITS, None):
        try:
            try:
                with urllib.request.urlopen(req, timeout=60) as resp:
                    return resp.status, resp.headers, resp.read().decode()
            except urllib.error.HTTPError as e:
                return e.code, e.headers, e.read().decode(errors="replace")
        except (OSError, http.client.HTTPException) as e:
            # OSError covers URLError, timeouts and connection resets.
            bad_cert = isinstance(getattr(e, "reason", e), ssl.SSLCertVerificationError)
            if wait is None or bad_cert:
                raise
            log(f"Network error ({e!r}); retrying in {wait}s")
            time.sleep(wait)


# ---------------------------------------------------------------------------
# Credentials, stored in the macOS login Keychain

def load_creds():
    result = subprocess.run(
        ["security", "find-generic-password", "-s", KEYCHAIN_SERVICE,
         "-a", KEYCHAIN_ACCOUNT, "-w"],
        capture_output=True, text=True)
    if result.returncode != 0:
        return None
    return json.loads(result.stdout.strip())


def save_creds(creds):
    subprocess.run(
        ["security", "add-generic-password", "-U", "-s", KEYCHAIN_SERVICE,
         "-a", KEYCHAIN_ACCOUNT, "-w", json.dumps(creds)],
        check=True, capture_output=True)


# ---------------------------------------------------------------------------
# OAuth

def register_client():
    status, _, body = http_json(f"{AUTH_BASE}/register", data={
        "client_name": "Granola Backup Script",
        # Unused by the device flow, but registration requires one.
        "redirect_uris": ["http://127.0.0.1:53682/callback"],
        "grant_types": [DEVICE_GRANT, "refresh_token"],
        "response_types": ["code"],
        "token_endpoint_auth_method": "none",
    })
    if status not in (200, 201):
        sys.exit(f"Client registration failed ({status}): {body}")
    return json.loads(body)["client_id"]


def login():
    """Sign in with the OAuth device flow: approve a code in the browser.

    Unlike a redirect back to localhost, this works with Safari's HTTPS-Only mode.
    """
    client_id = register_client()
    status, _, body = http_json(f"{AUTH_BASE}/device_authorization", form={
        "client_id": client_id,
        "scope": SCOPES,
        "resource": MCP_URL,
    })
    if status != 200:
        sys.exit(f"Could not start sign-in ({status}): {body}")
    device = json.loads(body)

    url = device.get("verification_uri_complete") or device["verification_uri"]
    print(f"\nSign in to Granola at:\n  {url}\n")
    print(f"Confirm this code matches: {device['user_code']}\n")
    print("Waiting for you to approve in the browser...")
    webbrowser.open(url)

    interval = device.get("interval", 5)
    deadline = time.time() + device.get("expires_in", 300)
    while True:
        if time.time() > deadline:
            sys.exit("Sign-in timed out. Run --login again.")
        time.sleep(interval)
        status, _, body = http_json(f"{AUTH_BASE}/token", form={
            "grant_type": DEVICE_GRANT,
            "device_code": device["device_code"],
            "client_id": client_id,
            "resource": MCP_URL,
        })
        if status == 200:
            break
        error = json.loads(body).get("error") if body.startswith("{") else body
        if error == "authorization_pending":
            continue
        if error == "slow_down":
            interval += 5
            continue
        sys.exit(f"Sign-in failed ({status}): {body}")
    tokens = json.loads(body)
    if "refresh_token" not in tokens:
        sys.exit("Granola did not return a refresh token, so scheduled runs "
                 "would stop working once this sign-in expires.")
    save_creds({"client_id": client_id, "refresh_token": tokens["refresh_token"]})
    print("Signed in. Credentials saved to your Keychain.")


def get_access_token():
    creds = load_creds()
    if not creds:
        sys.exit("Not signed in. Run: python3 backup.py --login")
    status, _, body = http_json(f"{AUTH_BASE}/token", form={
        "grant_type": "refresh_token",
        "refresh_token": creds["refresh_token"],
        "client_id": creds["client_id"],
        "resource": MCP_URL,
    })
    if status != 200:
        sys.exit(f"Could not refresh sign-in ({status}): {body}\n"
                 "Run: python3 backup.py --login")
    tokens = json.loads(body)
    # Refresh tokens may rotate; always keep the newest one.
    if tokens.get("refresh_token") and tokens["refresh_token"] != creds["refresh_token"]:
        creds["refresh_token"] = tokens["refresh_token"]
        save_creds(creds)
    return tokens["access_token"]


# ---------------------------------------------------------------------------
# MCP client (Streamable HTTP transport)

class ToolError(Exception):
    pass


class MCPClient:
    def __init__(self, token):
        self.token = token
        self.session_id = None
        self.next_id = 1

    def _post(self, payload):
        headers = {
            "Authorization": f"Bearer {self.token}",
            "Accept": "application/json, text/event-stream",
            "MCP-Protocol-Version": "2025-06-18",
        }
        if self.session_id:
            headers["MCP-Session-Id"] = self.session_id
        status, resp_headers, body = http_json(MCP_URL, data=payload, headers=headers)
        if status >= 400:
            raise RuntimeError(f"MCP request failed ({status}): {body[:500]}")
        if resp_headers.get("MCP-Session-Id"):
            self.session_id = resp_headers["MCP-Session-Id"]
        if "id" not in payload:
            return None  # notification; no response expected
        if "text/event-stream" in (resp_headers.get("Content-Type") or ""):
            for line in body.splitlines():
                if line.startswith("data:"):
                    msg = json.loads(line[5:].strip())
                    if msg.get("id") == payload["id"]:
                        return msg
            raise RuntimeError("No response found in MCP event stream")
        return json.loads(body)

    def request(self, method, params=None):
        msg = {"jsonrpc": "2.0", "id": self.next_id, "method": method,
               "params": params or {}}
        self.next_id += 1
        resp = self._post(msg)
        if "error" in resp:
            raise RuntimeError(f"MCP error: {resp['error']}")
        return resp["result"]

    def initialize(self):
        self.request("initialize", {
            "protocolVersion": "2025-06-18",
            "capabilities": {},
            "clientInfo": {"name": "granola-backup", "version": "1.0"},
        })
        self._post({"jsonrpc": "2.0", "method": "notifications/initialized"})

    def call_tool(self, name, arguments, retries=4):
        """Call a tool and return its text."""
        content = self.call_tool_content(name, arguments, retries)
        return "\n".join(c.get("text", "") for c in content if c.get("type") == "text")

    def call_tool_content(self, name, arguments, retries=4):
        """Call a tool and return its content blocks (text and images)."""
        for attempt in range(retries + 1):
            result = self.request("tools/call", {"name": name, "arguments": arguments})
            content = result.get("content", [])
            if not result.get("isError"):
                return content
            text = "\n".join(c.get("text", "") for c in content if c.get("type") == "text")
            if "rate limit" not in text.lower() or attempt == retries:
                raise ToolError(text)
            wait = 30 * 2 ** attempt
            log(f"Granola rate limit hit; waiting {wait}s before retrying")
            time.sleep(wait)


# ---------------------------------------------------------------------------
# Parsing Granola's responses (XML-like text)

MEETING_RE = re.compile(r"<meeting\s([^>]*)>(.*?)</meeting>", re.S)
ATTR_RE = re.compile(r'(\w+)="([^"]*)"')
SECTION_RE = re.compile(r"<(\w+)>(.*?)</\1>", re.S)


def parse_meetings(text):
    meetings = []
    for attrs, inner in MEETING_RE.findall(text):
        m = {k: html.unescape(v) for k, v in ATTR_RE.findall(attrs)}
        m["sections"] = [(tag, html.unescape(body).strip())
                         for tag, body in SECTION_RE.findall(inner)]
        m["raw"] = f"<meeting {attrs}>{inner}</meeting>"
        # Granola renamed this attribute from "date" to "meeting_at".
        m["date"] = m.get("meeting_at") or m.get("date", "")
        meetings.append(m)
    return meetings


def parse_date(s):
    """Parse a meeting date, keeping the local time Granola gives and dropping the zone."""
    # Current format, e.g. "2026-09-09T15:46:00-07:00"
    try:
        return datetime.fromisoformat(s.replace("Z", "+00:00")).replace(tzinfo=None)
    except ValueError:
        pass
    # Older format, e.g. "Sep 9, 2026 3:46 PM PDT"
    try:
        return datetime.strptime(" ".join(s.split()[:5]), "%b %d, %Y %I:%M %p")
    except ValueError:
        return None


def safe_filename(s, limit=80):
    s = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "-", s).strip(" .")
    return (s[:limit].rstrip(" .") or "Untitled")


# ---------------------------------------------------------------------------
# Writing the backup

def participants(m):
    for tag, body in m["sections"]:
        if tag == "known_participants":
            return [p.strip() for p in re.split(r",\s*(?=[^,]*<)", body) if p.strip()]
    return []


def details_paragraphs(doc, m):
    def row(label, value, link=None):
        doc.paragraph([(f"{label}: ", {"bold": True}),
                       (value, {"link": link} if link else {})], style="Details")

    if m.get("date"):
        when = parse_date(m["date"])
        row("Date", f"{when:%b} {when.day}, {when.year} {when:%I:%M %p}" if when else m["date"])
    people = participants(m)
    if people:
        row("Participants", "; ".join(people))
    if m.get("url"):
        row("Granola link", m["url"], link=m["url"])
    row("Meeting ID", m["id"])


def render_notes_docx(m):
    title = m.get("title", "").strip() or "Untitled"
    doc = Document(title)
    doc.heading([(title, {})], 1)
    details_paragraphs(doc, m)
    for tag, body in m["sections"]:
        if tag == "known_participants" or not body:
            continue
        doc.heading([(tag.replace("_", " ").title(), {})], 2)
        add_markdown(doc, body, top_heading_level=3)
    return doc.to_bytes()


def render_transcript_docx(m, transcript):
    title = f"{m.get('title', '').strip() or 'Untitled'} (transcript)"
    doc = Document(title)
    doc.heading([(title, {})], 1)
    details_paragraphs(doc, m)
    for line in transcript.splitlines():
        if line.strip():
            doc.paragraph([(line.strip(), {})])
    return doc.to_bytes()


def get_transcript(client, meeting_id):
    """Return a meeting's whole transcript as plain text, or None if it has none.

    Granola sends long transcripts in pages. If any page can't be read this raises
    ToolError, so a partial transcript never replaces a complete one.
    """
    parts, offset = [], 0
    while True:
        args = {"meeting_id": meeting_id}
        if offset:
            args["offset"] = offset
        text = client.call_tool("get_meeting_transcript", args)
        try:
            page = json.loads(text)
        except ValueError:
            page = None
        if not isinstance(page, dict) or "transcript" not in page:
            raise ToolError(f"unexpected transcript format: {text[:200]}")
        if page["transcript"] is None and not parts:
            return None
        parts.append(page["transcript"] or "")
        if not page.get("truncated"):
            break
        next_offset = page.get("next_offset")
        if not isinstance(next_offset, int) or next_offset <= offset:
            raise ToolError("transcript is cut off and Granola gave no next page")
        offset = next_offset
    transcript = "".join(parts)
    total = page.get("total_chars")
    if isinstance(total, int) and len(transcript) < total * 0.99:
        raise ToolError(f"transcript is incomplete ({len(transcript)} of {total} characters)")
    return transcript


ATTACHMENT_RE = re.compile(r"<attachment\s([^>]*?)/?>")
IMAGE_TYPES = {"image/jpeg": ".jpg", "image/png": ".png", "image/webp": ".webp",
               "image/gif": ".gif", "image/heic": ".heic"}


def photo_files(dest, rel):
    """Photos already saved for a meeting, as {number: path}."""
    stem = Path(rel).stem
    pattern = re.compile(re.escape(stem) + r" \(photo (\d+)\)\.\w+")
    folder = (dest / rel).parent
    found = {}
    if folder.exists():
        for path in folder.iterdir():
            match = pattern.fullmatch(path.name)
            if match:
                found[int(match.group(1))] = path
    return found


def save_photos(client, dest, m, rel):
    """Save a meeting's photos and screenshots beside its notes. Returns how many were new."""
    ids = []
    for attrs in ATTACHMENT_RE.findall(m["raw"]):
        a = dict(ATTR_RE.findall(attrs))
        if a.get("id") and a.get("type") != "link":
            ids.append(a["id"])
    have = photo_files(dest, rel)
    saved = 0
    for number, attachment_id in enumerate(ids, 1):
        if number in have:
            continue
        try:
            content = client.call_tool_content("get_meeting_attachment", {
                "meeting_id": m["id"], "attachment_id": attachment_id})
        except (ToolError, RuntimeError) as e:
            log(f"Could not get photo {number} for {m['id']}: {e}")
            continue
        image = next((c for c in content if c.get("type") == "image" and c.get("data")), None)
        if not image:
            log(f"Could not get photo {number} for {m['id']}: no image returned")
            continue
        ext = IMAGE_TYPES.get(image.get("mimeType"), ".img")
        path = dest / rel
        write_if_changed(path.with_name(f"{path.stem} (photo {number}){ext}"),
                         base64.b64decode(image["data"]))
        saved += 1
    return saved


def transcript_path(rel):
    return rel[:-len(".docx")] + " (transcript).docx"


def choose_path(dest, m, state):
    """Pick a stable, unique path for this meeting."""
    when = parse_date(m.get("date", ""))
    folder = dest / (f"{when:%Y}/{when:%m}" if when else "undated")
    stamp = f"{when:%Y-%m-%d %H%M} " if when else ""
    name = stamp + safe_filename(m.get("title", ""))
    taken = {v["path"] for k, v in state["meetings"].items() if k != m["id"]}
    rel = str((folder / f"{name}.docx").relative_to(dest))
    if rel in taken:
        rel = str((folder / f"{name} ({m['id'][:8]}).docx").relative_to(dest))
    return rel


def adopt_changed_id(dest, m, state, current_ids):
    """If Granola gave a known meeting a new ID, move its record and raw file to that ID.

    Both creation time and title must match, and the old ID must be gone from Granola.
    Otherwise the meeting is saved separately: a duplicate is better than
    overwriting the backup of a different meeting.
    """
    if m["id"] in state["meetings"] or not m.get("created_at"):
        return
    matches = [k for k, v in state["meetings"].items()
               if k not in current_ids and v.get("created_at") == m["created_at"]
               and v["title"] == m.get("title", "")]
    if len(matches) != 1:
        return
    old_id = matches[0]
    state["meetings"][m["id"]] = state["meetings"].pop(old_id)
    old_raw = dest / "_raw" / f"{old_id}.xml"
    if old_raw.exists():
        old_raw.replace(dest / "_raw" / f"{m['id']}.xml")
    log(f"Granola changed a meeting's ID: {old_id} is now {m['id']}")


def write_if_changed(path, content):
    """Write text or bytes to path, unless the file already has that content."""
    data = content.encode("utf-8") if isinstance(content, str) else content
    if path.exists() and path.read_bytes() == data:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_bytes(data)
    tmp.replace(path)
    return True


def load_state():
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text())
    return {"meetings": {}}


def save_state(state):
    tmp = STATE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, indent=2, sort_keys=True))
    tmp.replace(STATE_FILE)


HISTORY_START = "2020-01-01"  # earlier than any Granola note
PAGINATION_RE = re.compile(r"<pagination\s([^>]*)/?>")


def list_all_meetings(client):
    """List every meeting Granola will return (full history on paid plans)."""
    args = {"time_range": "custom", "from_date": HISTORY_START,
            "to_date": datetime.now().strftime("%Y-%m-%d"), "max_participants": 50}
    meetings, seen = [], set()
    while True:
        text = client.call_tool("list_meetings", args)
        for m in parse_meetings(text):
            if m["id"] not in seen:
                seen.add(m["id"])
                meetings.append(m)
        page = PAGINATION_RE.search(text)
        attrs = dict(ATTR_RE.findall(page.group(1))) if page else {}
        if attrs.get("has_more") != "true" or not attrs.get("next_cursor"):
            return meetings
        args["cursor"] = html.unescape(attrs["next_cursor"])


def list_duplicate_ids(client):
    """IDs of extra recordings of the same event, which the main list leaves out."""
    args = {"from_date": HISTORY_START, "to_date": datetime.now().strftime("%Y-%m-%d"),
            "limit": 100, "max_participants": 0}
    found = []
    try:
        while True:
            text = client.call_tool("search_meetings", args)
            for ids in re.findall(r'\bother_ids="([^"]*)"', text):
                found += re.findall(r"[\w-]+", ids)
            page = PAGINATION_RE.search(text)
            attrs = dict(ATTR_RE.findall(page.group(1))) if page else {}
            if attrs.get("has_more") != "true" or not attrs.get("next_cursor"):
                break
            args["cursor"] = html.unescape(attrs["next_cursor"])
    except (ToolError, RuntimeError) as e:
        log(f"Could not check for duplicate recordings: {e}")
    return found


def backup(dest):
    dest.mkdir(parents=True, exist_ok=True)
    state = load_state()

    client = MCPClient(get_access_token())
    client.initialize()

    # "evt_" IDs are calendar events with no notes yet. Once the meeting is
    # recorded, Granola lists it under a different ID.
    listing = [m for m in list_all_meetings(client) if not m["id"].startswith("evt_")]
    log(f"Granola returned {len(listing)} meetings")

    details = []
    ids = [m["id"] for m in listing]
    extra = [i for i in dict.fromkeys(list_duplicate_ids(client)) if i not in ids]
    if extra:
        log(f"Also backing up {len(extra)} duplicate recordings")
        ids += extra
    for i in range(0, len(ids), 10):
        details += parse_meetings(client.call_tool("get_meetings", {"meeting_ids": ids[i:i + 10]}))
    # Granola leaves meetings out of a batch that is too large; ask for those singly.
    for i in set(ids) - {m["id"] for m in details}:
        single = parse_meetings(client.call_tool("get_meetings", {"meeting_ids": [i]}))
        details += single
        if not single:
            log(f"Warning: could not get notes for {i}")

    transcripts_available = True
    new = updated = undated = photos = 0
    current_ids = set(ids) | {m["id"] for m in details}
    for m in details:
        transcript = None
        if transcripts_available:
            try:
                transcript = get_transcript(client, m["id"])
            except ToolError as e:
                if "paid" in str(e).lower():
                    log("Transcripts aren't available on this Granola plan; skipping them")
                    transcripts_available = False
                else:
                    log(f"Could not get transcript for {m['id']}: {e}")

        adopt_changed_id(dest, m, state, current_ids)
        old = state["meetings"].get(m["id"])
        if not parse_date(m["date"]):
            undated += 1
            if old:
                m["date"] = old["date"]  # don't lose a date we already have
        rel = choose_path(dest, m, state)
        if old and not old["path"].endswith(".docx"):
            old = None  # saved by an older version of this script (Markdown)
        if (old and old["path"] != rel and (dest / old["path"]).exists()
                and not (dest / rel).exists()):
            # Title or date changed in Granola: move the existing files.
            old_photos = photo_files(dest, old["path"])
            (dest / rel).parent.mkdir(parents=True, exist_ok=True)
            (dest / old["path"]).replace(dest / rel)
            old_tx = dest / transcript_path(old["path"])
            if old_tx.exists():
                old_tx.replace(dest / transcript_path(rel))
            for number, path in old_photos.items():
                new_name = f"{Path(rel).stem} (photo {number}){path.suffix}"
                path.replace((dest / rel).with_name(new_name))

        changed = write_if_changed(dest / rel, render_notes_docx(m))
        changed |= write_if_changed(dest / "_raw" / f"{m['id']}.xml", m["raw"] + "\n")
        if transcript and transcript.strip():
            changed |= write_if_changed(dest / transcript_path(rel),
                                        render_transcript_docx(m, transcript))
        photos += save_photos(client, dest, m, rel)

        if changed:
            if old:
                updated += 1
            else:
                new += 1
        state["meetings"][m["id"]] = {
            "path": rel,
            "title": m.get("title", ""),
            "date": m.get("date", ""),
            "created_at": m.get("created_at", ""),
            "last_seen": datetime.now().isoformat(timespec="seconds"),
        }

    if undated:
        log(f"Warning: no readable date for {undated} meetings; "
            "Granola's data format may have changed")
    if photos:
        log(f"Saved {photos} photos")
    state["last_run"] = datetime.now().isoformat(timespec="seconds")
    save_state(state)
    log(f"Done: {new} new, {updated} updated, {len(details) - new - updated} unchanged. "
        f"Backup holds {len(state['meetings'])} meetings in {dest}")


def main():
    parser = argparse.ArgumentParser(description="Back up Granola notes.")
    parser.add_argument("--login", action="store_true", help="sign in to Granola (one-time)")
    parser.add_argument("--dest", type=Path, default=DEFAULT_DEST,
                        help=f"backup folder (default: {DEFAULT_DEST})")
    args = parser.parse_args()
    if args.login:
        login()
    else:
        backup(args.dest.expanduser())


if __name__ == "__main__":
    main()
