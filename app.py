import calendar
import io
import os
import re
import shutil
import smtplib
import tempfile
import time
import zipfile
from copy import copy
from datetime import datetime
from datetime import time as dt_time
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path

import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font, PatternFill, Border, Alignment, Side
from openpyxl.utils import get_column_letter


custom_css = """
<style>
.nt-sum{margin:.35rem 0 .6rem;font-size:.95rem;color:#3d3d3d;display:flex;flex-wrap:wrap;gap:.5rem;align-items:center}
.nt-pill{display:inline-block;padding:.15rem .65rem;border-radius:999px;font-size:.82rem;font-weight:600}
.nt-open{background:#fde2e1;color:#a61b1b}.nt-in-progress{background:#fff1cc;color:#8a5a00}
.nt-closed{background:#dcf3e3;color:#17643a}.nt-overdue{background:#a61b1b;color:#fff}
/* Global Background & Font */
html, body, [class*="css"] {
    font-family: 'Inter', 'Segoe UI', Roboto, Arial, sans-serif;
    background: radial-gradient(circle at top, #ffffff 0, #f3f6fb 45%, #e5edf7 100%) !important;
    color: #1e293b;
}

.block-container {
    padding-top: 1.5rem !important;
    padding-bottom: 2rem !important;
}

[data-testid="stDataFrame"] {
    background: #ffffff;
    border-radius: 12px;
    border: 1px solid #e5e7eb;
    box-shadow: 0 4px 6px rgba(0, 0, 0, 0.05);
}

.stDownloadButton > button {
    background: linear-gradient(to right, #1d9bf0, #34d399) !important;
    color: white !important;
    border: none !important;
    border-radius: 999px !important;
    font-weight: bold !important;
    padding: 0.5rem 1.5rem !important;
}
</style>
"""


BASE_DIR = Path(__file__).resolve().parent
DATA_CANDIDATES = [
    BASE_DIR / "data" / "real_master_compliance.xlsx",
    BASE_DIR / "sample_data" / "dummy_master_compliance.xlsx",
]
TEMPLATES_DIR = BASE_DIR / "templates"

# Constants for master file sync
MASTER_FILE_PATH = "data/Master_CONSO_DATA_ALL_UNITS.xlsx"
ONEDRIVE_MASTER_URL = "https://hungerpangs-my.sharepoint.com/:x:/p/ghiri_s/IQA8NPZyhwnyTo-xjBGG3LdmAUinyrrhOflimsUMPRcYQPs?download=1"

config_dir = BASE_DIR / ".streamlit"
config_dir.mkdir(parents=True, exist_ok=True)
config_file = config_dir / "config.toml"
if not config_file.exists() or "enableStaticServing" not in config_file.read_text(encoding="utf-8"):
    with open(config_file, "a", encoding="utf-8") as f:
        f.write("\n[server]\nenableStaticServing = true\n")

STATIC_ARCHIVE_DIR = BASE_DIR / "static" / "HR_Compliance_Archive"
STATIC_ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
STATIC_WEB_PREFIX = "app/static/HR_Compliance_Archive"

user_home = Path.home()
onedrive_path_secret = st.secrets.get("archive", {}).get("onedrive_path", None)
if onedrive_path_secret and Path(onedrive_path_secret).parent.exists():
    ONEDRIVE_ARCHIVE_DIR = Path(onedrive_path_secret)
else:
    onedrive_candidates = [
        user_home / "OneDrive - Hunger Pangs Pvt Ltd" / "HR_Compliance_Archive",
        user_home / "OneDrive" / "HR_Compliance_Archive",
    ]
    ONEDRIVE_ARCHIVE_DIR = next((path for path in onedrive_candidates if path.parent.exists()), None)

if ONEDRIVE_ARCHIVE_DIR:
    ONEDRIVE_ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)


def fetch_onedrive_file_with_retry(url: str, max_retries: int = 4, delay: int = 2) -> bytes:
    """
    Downloads a file from SharePoint/OneDrive with browser headers 
    and automatic exponential backoff retries against 503/429 errors.
    """
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
        "Accept": "*/*",
    }
    
    last_exception = None
    for attempt in range(1, max_retries + 1):
        try:
            response = requests.get(url, headers=headers, timeout=30, allow_redirects=True)
            if response.status_code == 200:
                head = response.content[:200].lower()
                if b"<html" in head or b"<!doctype html" in head:
                    raise RuntimeError("OneDrive returned a login webpage instead of the direct Excel file.")
                return response.content
            
            response.raise_for_status()
        except Exception as err:
            last_exception = err
            if attempt < max_retries:
                time.sleep(delay * attempt)
            else:
                break

    raise last_exception


@st.cache_data(ttl=3600)
def get_active_master_data():
    if os.path.exists(MASTER_FILE_PATH) and not zipfile.is_zipfile(MASTER_FILE_PATH):
        os.remove(MASTER_FILE_PATH)  # a bad earlier download; fetch again
    if not os.path.exists(MASTER_FILE_PATH):
        os.makedirs(os.path.dirname(MASTER_FILE_PATH), exist_ok=True)
        content = download_master_bytes(ONEDRIVE_MASTER_URL)
        with open(MASTER_FILE_PATH, "wb") as f:
            f.write(content)
            
    df = pd.read_excel(MASTER_FILE_PATH, sheet_name="Conso_Data", skiprows=1, engine="openpyxl")
    df.columns = df.columns.astype(str).str.strip()
    if "Month-Year" in df.columns:
        df["Month-Year"] = df["Month-Year"].astype(str).str.strip()
    return df


def email_file_to_outlook(file_bytes, filename):
    try:
        if hasattr(file_bytes, "getvalue"):
            file_bytes = file_bytes.getvalue()

        email_secrets = st.secrets.get("email_config", {})
        sender_email = email_secrets.get("sender_email")
        sender_password = email_secrets.get("sender_password")
        recipient_email = email_secrets.get("recipient_email", sender_email)

        if not sender_email or not sender_password:
            return False, "Email sender credentials missing in secrets.toml."

        msg = EmailMessage()
        msg["Subject"] = f"[HR Compliance Sync] {filename}"
        msg["From"] = sender_email
        msg["To"] = recipient_email
        msg.set_content(
            "Automated HR Compliance form generated from Streamlit portal. "
            "Attached is the file for Power Automate OneDrive archiving."
        )

        if filename.lower().endswith(".zip"):
            maintype, subtype = "application", "zip"
        else:
            maintype, subtype = ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        msg.add_attachment(file_bytes, maintype=maintype, subtype=subtype, filename=filename)

        with smtplib.SMTP("smtp.gmail.com", 587, timeout=15) as smtp:
            smtp.ehlo()
            smtp.starttls()
            smtp.ehlo()
            smtp.login(sender_email, sender_password)
            smtp.send_message(msg)

        return True, "Emailed to Outlook for automatic OneDrive ingestion!"
    except Exception as e:
        return False, f"Email dispatch skipped/failed: {str(e)}"


# ---------------------------------------------------------------------------
# Microsoft Graph (same app-registration approach as the Travel Portal):
# upload/download the master workbook straight to OneDrive/SharePoint instead of
# emailing it to Outlook for Power Automate to re-save.
#   .streamlit/secrets.toml
#   [graph]
#   tenant_id = "..."; client_id = "..."; client_secret = "..."
#   drive_user = "ghiri_s@hungerpangs.com"           # OneDrive owner
#   master_path = "Master_CONSO_DATA_ALL_UNITS.xlsx"  # path inside that OneDrive
#   archive_folder = "HR_Compliance_Archive"           # optional: where generated forms go
# App registration needs the Files.ReadWrite.All *application* permission (admin consent).
# ---------------------------------------------------------------------------
def _graph_config() -> dict | None:
    cfg = dict(st.secrets.get("graph", {}) or {})
    needed = ("tenant_id", "client_id", "client_secret", "drive_user", "master_path")
    return cfg if all(cfg.get(k) for k in needed) else None


_GRAPH_TOKEN_CACHE: dict = {}


def _graph_token(cfg: dict) -> str:
    cached = _GRAPH_TOKEN_CACHE.get(cfg["client_id"])
    if cached and cached[1] > time.time() + 60:
        return cached[0]
    resp = requests.post(
        f"https://login.microsoftonline.com/{cfg['tenant_id']}/oauth2/v2.0/token",
        data={
            "client_id": cfg["client_id"],
            "client_secret": cfg["client_secret"],
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        },
        timeout=20,
    )
    resp.raise_for_status()
    payload = resp.json()
    _GRAPH_TOKEN_CACHE[cfg["client_id"]] = (payload["access_token"], time.time() + int(payload.get("expires_in", 3600)))
    return payload["access_token"]


def _graph_master_url(cfg: dict) -> str:
    path = str(cfg["master_path"]).strip("/")
    return f"https://graph.microsoft.com/v1.0/users/{cfg['drive_user']}/drive/root:/{requests.utils.quote(path)}:/content"


def _graph_error_text(resp) -> str:
    try:
        body = resp.json()
        err = body.get("error", {})
        if isinstance(err, dict):
            return err.get("message") or err.get("code") or resp.text[:200]
        return (body.get("error_description") or str(err)).split("\r\n")[0]
    except Exception:
        return resp.text[:200]


def graph_download_master() -> bytes | None:
    cfg = _graph_config()
    if not cfg:
        return None
    try:
        token = _graph_token(cfg)
    except requests.HTTPError as err:
        raise RuntimeError(
            "Microsoft sign-in failed (check tenant_id, client_id and client_secret in [graph] secrets; "
            f"the secret must be the VALUE, not the Secret ID): {_graph_error_text(err.response)}"
        ) from None
    resp = requests.get(_graph_master_url(cfg), headers={"Authorization": f"Bearer {token}"}, timeout=60)
    if resp.status_code == 403 or resp.status_code == 401:
        raise RuntimeError(
            "Signed in, but OneDrive access was refused. IT still needs to grant Files.ReadWrite.All "
            f"(Application) with admin consent: {_graph_error_text(resp)}"
        )
    if resp.status_code == 404:
        hint = ""
        try:
            listing = requests.get(
                f"https://graph.microsoft.com/v1.0/users/{cfg['drive_user']}/drive/root/children?$select=name&$top=200",
                headers={"Authorization": f"Bearer {token}"}, timeout=30,
            )
            if listing.ok:
                names = [i["name"] for i in listing.json().get("value", []) if i["name"].lower().endswith((".xlsx", ".xlsm"))]
                hint = f" Excel files in that OneDrive's top folder: {', '.join(names) or 'none'}."
                stem = re.split(r"[_ .]", str(cfg["master_path"]).split("/")[-1])[0] or "Master"
                found = requests.get(
                    f"https://graph.microsoft.com/v1.0/users/{cfg['drive_user']}/drive/root/search(q='{requests.utils.quote(stem)}')"
                    "?$select=name,parentReference&$top=50",
                    headers={"Authorization": f"Bearer {token}"}, timeout=30,
                )
                if found.ok:
                    paths = []
                    for i in found.json().get("value", []):
                        if not i.get("name", "").lower().endswith((".xlsx", ".xlsm")):
                            continue
                        parent = (i.get("parentReference") or {}).get("path", "")
                        folder = parent.split("root:", 1)[1].strip("/") if "root:" in parent else ""
                        paths.append(f"{folder}/{i['name']}" if folder else i["name"])
                    hint += (f" Files named like '{stem}' anywhere in that OneDrive (copy one into master_path): "
                             f"{' | '.join(paths)}." if paths else
                             f" No file named like '{stem}' anywhere in that OneDrive, so the master is probably in "
                             "someone else's OneDrive or a SharePoint site (set drive_user to that owner, or move the file).")
            else:
                hint = f" Also could not open the OneDrive of '{cfg['drive_user']}': {_graph_error_text(listing)}"
        except Exception:
            pass
        raise RuntimeError(
            f"File '{cfg['master_path']}' was not found in the OneDrive of {cfg['drive_user']}. "
            "master_path must match the file name exactly, including folders (e.g. Documents/HR/Master.xlsx)." + hint
        )
    resp.raise_for_status()
    return resp.content


def _require_xlsx(content: bytes, source: str) -> bytes:
    if not content or not zipfile.is_zipfile(io.BytesIO(content)):
        preview = (content or b"")[:80].decode("utf-8", "replace").strip()
        raise RuntimeError(f"{source} returned something that is not an Excel file ({len(content or b'')} bytes, starts with: {preview!r}).")
    return content


def _graph_path_url(cfg: dict, rel_path: str, suffix: str) -> str:
    path = "/".join(requests.utils.quote(part) for part in str(rel_path).strip("/").split("/"))
    return f"https://graph.microsoft.com/v1.0/users/{cfg['drive_user']}/drive/root:/{path}:{suffix}"


def graph_archive_root() -> str:
    cfg = _graph_config() or {}
    return str(cfg.get("archive_folder") or "HR_Compliance_Archive").strip("/")


def graph_upload_file(rel_path: str, file_bytes: bytes, keep_both: bool = False) -> tuple[bool, str]:
    """Upload bytes to <drive_user>'s OneDrive at rel_path (folders are created as needed).
    keep_both: a file of the same name already there is kept and the new one gets a numbered name.
    Returns (True, webUrl) or (False, error message)."""
    cfg = _graph_config()
    if not cfg:
        return False, "Microsoft Graph is not configured"
    try:
        resp = requests.put(
            _graph_path_url(cfg, rel_path, "/content"),
            params={"@microsoft.graph.conflictBehavior": "rename"} if keep_both else None,
            headers={"Authorization": f"Bearer {_graph_token(cfg)}", "Content-Type": "application/octet-stream"},
            data=file_bytes,
            timeout=120,
        )
        if resp.status_code == 423:
            return False, f"{rel_path} is locked in OneDrive (open for editing). Close it and try again."
        resp.raise_for_status()
        return True, resp.json().get("webUrl", "")
    except Exception as exc:
        return False, f"Graph upload failed: {exc}"


@st.cache_data(ttl=120, show_spinner=False)
def graph_list_folder(rel_path: str) -> dict[str, str]:
    """{file name: OneDrive webUrl} for a folder; empty when not configured / missing."""
    cfg = _graph_config()
    if not cfg:
        return {}
    try:
        resp = requests.get(_graph_path_url(cfg, rel_path, "/children"),
                            headers={"Authorization": f"Bearer {_graph_token(cfg)}"}, timeout=30)
        if resp.status_code == 404:
            return {}
        resp.raise_for_status()
        return {item["name"]: item.get("webUrl", "") for item in resp.json().get("value", []) if "file" in item}
    except Exception:
        return {}


@st.cache_data(ttl=60, show_spinner=False)
def graph_list_children(rel_path: str) -> dict:
    """{'folders': [...names], 'files': [{'name','web_url','download_url','size_kb','modified'}]} for a OneDrive folder."""
    cfg = _graph_config()
    result = {"folders": [], "files": []}
    if not cfg:
        return result
    url = _graph_path_url(cfg, rel_path, "/children") + "?$top=999"
    headers = {"Authorization": f"Bearer {_graph_token(cfg)}"}
    while url:
        resp = requests.get(url, headers=headers, timeout=30)
        if resp.status_code == 404:
            return result
        resp.raise_for_status()
        payload = resp.json()
        for item in payload.get("value", []):
            if "folder" in item:
                result["folders"].append(item["name"])
            elif "file" in item:
                result["files"].append({
                    "name": item["name"],
                    "web_url": item.get("webUrl", ""),
                    "download_url": item.get("@microsoft.graph.downloadUrl", ""),
                    "size_kb": round(item.get("size", 0) / 1024, 1),
                    "modified": str(item.get("lastModifiedDateTime", ""))[:16].replace("T", " "),
                })
        url = payload.get("@odata.nextLink")
    result["folders"].sort()
    result["files"].sort(key=lambda f: f["name"])
    return result


def _graph_children_raw(cfg: dict, token: str, rel_path: str) -> tuple[list[str], list[dict]]:
    """(folder names, file dicts) of one OneDrive folder; no Streamlit calls so it is safe in worker threads."""
    folders, files = [], []
    url = _graph_path_url(cfg, rel_path, "/children") + "?$top=999"
    while url:
        resp = requests.get(url, headers={"Authorization": f"Bearer {token}"}, timeout=30)
        if resp.status_code == 404:
            break
        resp.raise_for_status()
        payload = resp.json()
        for item in payload.get("value", []):
            if "folder" in item:
                folders.append(item["name"])
            elif "file" in item:
                files.append({
                    "name": item["name"],
                    "web_url": item.get("webUrl", ""),
                    "download_url": item.get("@microsoft.graph.downloadUrl", ""),
                    "size_kb": round(item.get("size", 0) / 1024, 1),
                    "modified": str(item.get("lastModifiedDateTime", ""))[:16].replace("T", " "),
                })
        url = payload.get("@odata.nextLink")
    return folders, files


# ---------------------------------------------------------------------------
# Statutory form templates: read from OneDrive (no Google links)
#   <archive_folder>/Templates/<State>/<Form name>.xlsx   e.g. HR_Compliance_Archive/Templates/Delhi/Form-G.xlsx
#   [graph] templates_folder = "..." overrides the Templates folder. Without Graph, a local
#   templates/<State>/ folder next to app.py is used.
# ---------------------------------------------------------------------------
def graph_templates_root() -> str:
    cfg = _graph_config() or {}
    return str(cfg.get("templates_folder") or f"{graph_archive_root()}/Templates").strip("/")


def _form_key(name: str) -> str:
    """'[1][FORM XVII' / 'Form XVII.xlsx' / 'form-xvii' all give 'formxvii'."""
    text = re.sub(r"\.xls[xm]$", "", str(name).strip(), flags=re.IGNORECASE)
    text = re.sub(r"^\s*(?:\[\d+\])+", "", text)
    return re.sub(r"[^a-z0-9]", "", text.lower())


def _sheet1_form_names(state: str) -> list[str]:
    try:
        rules = load_master_data()[2]
    except Exception:
        return []
    names = []
    for i in range(rules.shape[0]):
        if pd.notna(rules.iloc[i, 0]) and str(rules.iloc[i, 0]).strip().upper() == str(state).strip().upper() and pd.notna(rules.iloc[i, 1]):
            names.append(str(rules.iloc[i, 1]).strip())
    return names


@st.cache_data(ttl=300, show_spinner=False)
def _list_template_files(state: str) -> list[tuple[str, str]]:
    """[(file name, source)] for one state's templates: 'onedrive:<path>' or 'local:<path>'."""
    found: list[tuple[str, str]] = []
    cfg = _graph_config()
    if cfg and state:
        folder = f"{graph_templates_root()}/{state}"
        try:
            _, files = _graph_children_raw(cfg, _graph_token(cfg), folder)
            found = [(f["name"], f"onedrive:{folder}/{f['name']}") for f in files
                     if f["name"].lower().endswith((".xlsx", ".xlsm")) and not f["name"].startswith("~$")]
        except Exception:
            found = []
    if not found and state:
        local = TEMPLATES_DIR / str(state)
        if local.is_dir():
            found = [(p.name, f"local:{p}") for p in sorted(local.iterdir())
                     if p.suffix.lower() in (".xlsx", ".xlsm") and not p.name.startswith("~$")]
    return found


def get_state_templates(state: str | None) -> dict[str, str]:
    """{form name: template source} for a state. A file is matched to its Sheet1 form name
    ignoring case, spaces, dashes and '.xlsx', so 'FORM XVII.xlsx' serves '[1][FORM XVII'."""
    if not state or state == "All":
        return {}
    by_key = {_form_key(n): n for n in _sheet1_form_names(state)}
    forms: dict[str, str] = {}
    for file_name, source in _list_template_files(state):
        form = by_key.get(_form_key(file_name), re.sub(r"\.xls[xm]$", "", file_name, flags=re.IGNORECASE))
        forms.setdefault(form, source)
    return dict(sorted(forms.items()))


@st.cache_data(ttl=300, show_spinner=False)
def load_template_bytes(source: str) -> bytes:
    if source.startswith("local:"):
        return Path(source[len("local:"):]).read_bytes()
    cfg = _graph_config()
    if not cfg:
        raise RuntimeError("Microsoft Graph is not configured, so templates cannot be read from OneDrive")
    rel = source[len("onedrive:"):]
    resp = requests.get(_graph_path_url(cfg, rel, "/content"), headers={"Authorization": f"Bearer {_graph_token(cfg)}"}, timeout=60)
    if resp.status_code == 404:
        raise RuntimeError(f"Template not found in OneDrive: {rel}")
    resp.raise_for_status()
    return _require_xlsx(resp.content, f"Template {rel}")


@st.cache_data(ttl=3600, show_spinner=False)
def load_logo_data_uri() -> str:
    """Logo from OneDrive <Templates>/logo.png (or a local logo.png next to app.py)."""
    import base64
    content = b""
    local = BASE_DIR / "logo.png"
    if local.exists():
        content = local.read_bytes()
    else:
        cfg = _graph_config()
        if cfg:
            for name in ("logo.png", "logo.jpg", "logo.jpeg"):
                try:
                    resp = requests.get(_graph_path_url(cfg, f"{graph_templates_root()}/{name}", "/content"),
                                        headers={"Authorization": f"Bearer {_graph_token(cfg)}"}, timeout=30)
                    if resp.ok and resp.content:
                        content = resp.content
                        break
                except Exception:
                    break
    if not content:
        return ""
    mime = "image/png" if content[:4] == b"\x89PNG" else "image/jpeg"
    return f"data:{mime};base64,{base64.b64encode(content).decode()}"


def _month_sort_key(month_year: str) -> tuple:
    try:
        dt = datetime.strptime(month_year, "%B-%Y")
        return (dt.year, dt.month)
    except ValueError:
        return (0, 0)


@st.cache_data(ttl=120, show_spinner="Reading all generated forms from OneDrive...")
def graph_list_all_archived_forms(root: str) -> list[dict]:
    """Every generated form under <root>/<State>/<Outlet>/<Month-Year>/, one dict per file."""
    from concurrent.futures import ThreadPoolExecutor

    cfg = _graph_config()
    if not cfg:
        return []
    token = _graph_token(cfg)
    states, _ = _graph_children_raw(cfg, token, root)
    states = [s for s in states if s != "Conso_Backups"]
    with ThreadPoolExecutor(max_workers=8) as pool:
        unit_lists = list(pool.map(lambda s: _graph_children_raw(cfg, token, f"{root}/{s}")[0], states))
        unit_paths = [(s, u) for s, units in zip(states, unit_lists) for u in units]
        month_lists = list(pool.map(lambda su: _graph_children_raw(cfg, token, f"{root}/{su[0]}/{su[1]}")[0], unit_paths))
        month_paths = [(s, u, m) for (s, u), months in zip(unit_paths, month_lists) for m in months]
        file_lists = list(pool.map(lambda sum_: _graph_children_raw(cfg, token, "/".join((root,) + sum_))[1], month_paths))
    rows = []
    for (state, unit, month), files in zip(month_paths, file_lists):
        prefix, suffix = f"{state}_{unit}_", f"_{month}.xlsx"
        for f in files:
            if not f["name"].lower().endswith(".xlsx"):
                continue
            form = f["name"]
            form = form[len(prefix):] if form.startswith(prefix) else form
            form = form[: -len(suffix)] if form.endswith(suffix) else form.removesuffix(".xlsx")
            rows.append({"State": state, "Outlet": unit, "Month": month, "Form": form, **f})
    rows.sort(key=lambda r: (r["State"], r["Outlet"], tuple(-x for x in _month_sort_key(r["Month"])), r["Form"]))
    return rows


def render_onedrive_archive() -> None:
    """Generated Forms tab: every form in OneDrive, grouped by State > Outlet > Month, with links."""
    root = graph_archive_root()
    st.caption(f"Reading live from OneDrive: `{root}/<State>/<Outlet>/<Month-Year>/`")
    if st.button("🔄 Refresh from OneDrive", key="od_refresh"):
        graph_list_all_archived_forms.clear()
        graph_list_children.clear()
    try:
        rows = graph_list_all_archived_forms(root)
    except Exception as exc:
        st.error(f"Could not read OneDrive: {exc}")
        return
    if not rows:
        st.info("No archived forms found in OneDrive yet. Generate a form and it will appear here.")
        return

    all_states = sorted({r["State"] for r in rows})
    all_months = sorted({r["Month"] for r in rows}, key=_month_sort_key, reverse=True)
    f1, f2, f3, f4 = st.columns([1.2, 1.2, 1, 1.2])
    pick_states = f1.multiselect("State", all_states, key="od_f_state", placeholder="All states")
    outlet_pool = sorted({r["Outlet"] for r in rows if not pick_states or r["State"] in pick_states})
    pick_outlets = f2.multiselect("Outlet", outlet_pool, key="od_f_outlet", placeholder="All outlets")
    pick_months = f3.multiselect("Month", all_months, key="od_f_month", placeholder="All months")
    search = f4.text_input("Search form", key="od_f_search", placeholder="e.g. Form XXII").strip().lower()
    shown = [
        r for r in rows
        if (not pick_states or r["State"] in pick_states)
        and (not pick_outlets or r["Outlet"] in pick_outlets)
        and (not pick_months or r["Month"] in pick_months)
        and (not search or search in r["Form"].lower())
    ]
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Forms", len(shown))
    m2.metric("States", len({r["State"] for r in shown}))
    m3.metric("Outlets", len({(r["State"], r["Outlet"]) for r in shown}))
    m4.metric("Months", len({r["Month"] for r in shown}))
    if not shown:
        st.info("No forms match these filters.")
        return

    link_cols = {
        "Open": st.column_config.LinkColumn("Open", display_text="☁️ Open in OneDrive"),
        "Download": st.column_config.LinkColumn("Download", display_text="📥 Download"),
        "Size (KB)": st.column_config.NumberColumn("Size (KB)", format="%.1f"),
    }
    view = st.radio("View", ["Grouped by state", "One table"], horizontal=True, key="od_view", label_visibility="collapsed")
    if view == "One table":
        st.dataframe(
            pd.DataFrame([{
                "State": r["State"], "Outlet": r["Outlet"], "Month": r["Month"], "Form": r["Form"],
                "Last Updated": r["modified"], "Size (KB)": r["size_kb"],
                "Open": r["web_url"], "Download": r["download_url"],
            } for r in shown]),
            column_config=link_cols, use_container_width=True, hide_index=True,
            height=min(38 * (len(shown) + 1) + 4, 720),
        )
        return

    expand_all = len({r["State"] for r in shown}) == 1
    for state in sorted({r["State"] for r in shown}):
        state_rows = [r for r in shown if r["State"] == state]
        outlets = sorted({r["Outlet"] for r in state_rows})
        with st.expander(f"📁 {state}  ·  {len(outlets)} outlet(s)  ·  {len(state_rows)} form(s)", expanded=expand_all):
            for outlet in outlets:
                outlet_rows = [r for r in state_rows if r["Outlet"] == outlet]
                st.markdown(f"**🏬 {outlet}**")
                st.dataframe(
                    pd.DataFrame([{
                        "Month": r["Month"], "Form": r["Form"], "Last Updated": r["modified"],
                        "Size (KB)": r["size_kb"], "Open": r["web_url"], "Download": r["download_url"],
                    } for r in outlet_rows]),
                    column_config=link_cols, use_container_width=True, hide_index=True,
                    height=min(38 * (len(outlet_rows) + 1) + 4, 420),
                )


def archive_rel_path(selected_state, selected_unit, active_month_year, filename: str = "") -> str:
    parts = [graph_archive_root(), str(selected_state), str(selected_unit), str(active_month_year)]
    if filename:
        parts.append(filename)
    return "/".join(parts)


def download_master_bytes(share_url: str) -> bytes:
    """Graph when configured (errors are shown, no silent fallback); otherwise the share link."""
    if _graph_config():
        return _require_xlsx(graph_download_master(), "OneDrive (Microsoft Graph)")
    return _require_xlsx(fetch_onedrive_file_with_retry(share_url), "The OneDrive share link")


def upload_master_to_cloud(file_bytes: bytes, filename: str = "Master_CONSO_DATA_ALL_UNITS.XLSX") -> tuple[bool, str]:
    """Put the master workbook back in OneDrive. Uses Microsoft Graph when [graph] is configured
    (binary upload, nothing in between can mangle the file); otherwise falls back to the old
    email -> Power Automate route."""
    cfg = _graph_config()
    if not cfg:
        ok, msg = email_file_to_outlook(file_bytes, filename)
        return ok, msg + " (via email; set up [graph] in secrets to upload directly)"
    ok, info = graph_upload_file(cfg["master_path"], file_bytes)
    return (True, "Uploaded to OneDrive directly via Microsoft Graph.") if ok else (False, info)



_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _date_style_index(styles_xml: str) -> tuple[str, int]:
    """Index of a cellXfs entry that formats dates (adds one if the workbook has none)."""
    custom = {m.group(1): m.group(2) for m in re.finditer(r'<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"', styles_xml)}
    date_ids = {"14", "15", "16", "17", "22"} | {k for k, v in custom.items() if re.search(r"[dy]", v.lower()) and "h" not in v.lower()}
    m = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", styles_xml, re.DOTALL)
    xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", m.group(1), re.DOTALL)
    for idx, xf in enumerate(xfs):
        fmt = re.search(r'numFmtId="(\d+)"', xf)
        if fmt and fmt.group(1) in date_ids:
            return styles_xml, idx
    new_xf = '<xf numFmtId="15" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    block = m.group(0)
    new_block = block.replace("</cellXfs>", new_xf + "</cellXfs>")
    new_block = re.sub(r'count="\d+"', f'count="{len(xfs) + 1}"', new_block, count=1)
    return styles_xml.replace(block, new_block, 1), len(xfs)


def _conso_sheet_data_xml(new_df: pd.DataFrame, date_style: int) -> tuple[str, str]:
    """<sheetData> for Conso_Data (row 1 column letters, row 2 headers, data from row 3)."""
    epoch = datetime(1899, 12, 30)

    def text_cell(ref: str, text: str) -> str:
        text = _XML_ILLEGAL_RE.sub("", text)
        return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{_xml_escape(text)}</t></is></c>'

    def value_cell(ref: str, value) -> str:
        if value is None:
            return ""
        if isinstance(value, float) and pd.isna(value):
            return ""
        if value is pd.NaT:
            return ""
        if isinstance(value, bool):
            return f'<c r="{ref}" t="b"><v>{int(value)}</v></c>'
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return f'<c r="{ref}"><v>{repr(float(value)) if isinstance(value, float) else value}</v></c>'
        if hasattr(value, "item") and not isinstance(value, str):  # numpy scalar
            return value_cell(ref, value.item())
        if isinstance(value, (pd.Timestamp, datetime)):
            ts = pd.Timestamp(value).to_pydatetime().replace(tzinfo=None)
            serial = (ts - epoch).total_seconds() / 86400
            return f'<c r="{ref}" s="{date_style}"><v>{serial:.10g}</v></c>'
        return text_cell(ref, str(value))

    columns = list(new_df.columns)
    rows = []
    rows.append('<row r="1">' + "".join(text_cell(f"{get_column_letter(i)}1", get_column_letter(i)) for i in range(1, len(columns) + 1)) + "</row>")
    rows.append('<row r="2">' + "".join(text_cell(f"{get_column_letter(i)}2", str(c)) for i, c in enumerate(columns, start=1)) + "</row>")
    letters = [get_column_letter(i) for i in range(1, len(columns) + 1)]
    for r_idx, row in enumerate(new_df.itertuples(index=False, name=None), start=3):
        cells = "".join(value_cell(f"{letters[c]}{r_idx}", v) for c, v in enumerate(row))
        rows.append(f'<row r="{r_idx}">{cells}</row>')
    last_ref = f"{get_column_letter(max(len(columns), 1))}{len(new_df) + 2}"
    return "<sheetData>" + "".join(rows) + "</sheetData>", last_ref


def write_conso_data_sheet(master_path: str, new_df: pd.DataFrame) -> None:
    """Replace the Conso_Data sheet's cells inside the .xlsx package. Every other part of the
    workbook (Sheet1 rules, Units_Master, Coloums, Excel-online metadata) is copied byte for
    byte, so the file keeps opening in Excel Online (the old openpyxl full re-save did not)."""
    with open(master_path, "rb") as f:
        original = f.read()
    zin = zipfile.ZipFile(io.BytesIO(original))
    sheet_path = _sheet_xml_path(zin, "Conso_Data")
    sheet_xml = zin.read(sheet_path).decode("utf-8")
    styles_xml = zin.read("xl/styles.xml").decode("utf-8")
    styles_xml, date_style = _date_style_index(styles_xml)

    data_xml, last_ref = _conso_sheet_data_xml(new_df, date_style)
    sd = re.search(r"<sheetData\s*/>|<sheetData\b[^>]*>.*?</sheetData>", sheet_xml, re.DOTALL)
    new_sheet = sheet_xml[: sd.start()] + data_xml + sheet_xml[sd.end():]
    new_sheet = re.sub(r'<dimension ref="[^"]*"\s*/>', f'<dimension ref="A1:{last_ref}"/>', new_sheet, count=1)
    # cell-level extras that pointed at the old rows would no longer line up
    for tag in ("mergeCells", "conditionalFormatting", "dataValidations", "hyperlinks"):
        new_sheet = re.sub(rf"<{tag}\b.*?</{tag}>", "", new_sheet, flags=re.DOTALL)
    new_sheet = re.sub(r"<autoFilter\b[^>]*?(?:/>|>.*?</autoFilter>)", "", new_sheet, flags=re.DOTALL)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == "xl/calcChain.xml":
                continue  # Excel rebuilds it; a stale one makes Excel "repair" the file
            if item.filename == sheet_path:
                data = new_sheet.encode("utf-8")
            elif item.filename == "xl/styles.xml":
                data = styles_xml.encode("utf-8")
            elif item.filename == "[Content_Types].xml":
                data = re.sub(r'<Override[^>]*PartName="/xl/calcChain.xml"[^>]*/>', "", zin.read(item.filename).decode("utf-8")).encode("utf-8")
            elif item.filename == "xl/_rels/workbook.xml.rels":
                data = re.sub(r'<Relationship[^>]*Target="[^"]*calcChain.xml"[^>]*/>', "", zin.read(item.filename).decode("utf-8")).encode("utf-8")
            else:
                data = zin.read(item.filename)
            zout.writestr(item, data)
    new_bytes = out.getvalue()

    check = pd.read_excel(io.BytesIO(new_bytes), sheet_name="Conso_Data", skiprows=1, engine="openpyxl")
    if len(check) != len(new_df):
        raise RuntimeError(f"Verification failed: wrote {len(new_df)} rows, read back {len(check)}")

    tmp_path = f"{master_path}.tmp"
    with open(tmp_path, "wb") as f:
        f.write(new_bytes)
    os.replace(tmp_path, master_path)


def normalize_month_year(series: pd.Series) -> pd.Series:
    """Month-Year must be text like 'April-2026'. Excel turns that text into a date
    (2026-04-01 00:00:00) when the sheet is pasted or edited, which then shows up as an
    extra month in the filters. Dates and date-like text go back to 'April-2026'."""
    def fix(v):
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return v
        if isinstance(v, (datetime, pd.Timestamp)):
            return pd.Timestamp(v).strftime("%B-%Y")
        text = str(v).strip()
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}( 00:00:00)?", text):
            return pd.Timestamp(text[:10]).strftime("%B-%Y")
        m = re.fullmatch(r"([A-Za-z]+)[\s\-]+(\d{4})", text)
        if m:
            try:
                return datetime.strptime(m.group(1)[:3].title(), "%b").strftime("%B") + "-" + m.group(2)
            except ValueError:
                return text
        return text
    return series.map(fix)


def normalize_unit_key(value: object) -> str:
    return re.sub(r"[\s\-_]+", "", str(value)).strip().lower()


@st.cache_data(ttl=3600, show_spinner=False)
def load_master_data() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    try:
        if Path(MASTER_FILE_PATH).exists() and zipfile.is_zipfile(MASTER_FILE_PATH):
            with open(MASTER_FILE_PATH, "rb") as f:
                file_bytes = io.BytesIO(f.read())
        else:
            excel_url = st.secrets.get("EXCEL_FILE_URL") or ONEDRIVE_MASTER_URL
            content = download_master_bytes(excel_url)
            file_bytes = io.BytesIO(content)
            os.makedirs(os.path.dirname(MASTER_FILE_PATH), exist_ok=True)
            with open(MASTER_FILE_PATH, "wb") as f:
                f.write(content)

        df_conso = pd.read_excel(file_bytes, sheet_name="Conso_Data", skiprows=1, engine="openpyxl")
        df_units = pd.read_excel(file_bytes, sheet_name="Units_Master", skiprows=1, engine="openpyxl")
        df_mapping_rules = pd.read_excel(file_bytes, sheet_name="Sheet1", header=None, engine="openpyxl")
        df_col_ref = pd.read_excel(file_bytes, sheet_name="Coloums", skiprows=3, engine="openpyxl")

        def _try_load_optional_sheet(candidate_names: list[str]) -> pd.DataFrame:
            for candidate in candidate_names:
                try:
                    file_bytes.seek(0)
                    sheet_df = pd.read_excel(file_bytes, sheet_name=candidate, engine="openpyxl")
                    sheet_df.columns = sheet_df.columns.astype(str).str.strip()
                    return sheet_df
                except (ValueError, KeyError):
                    continue
            return pd.DataFrame()

        df_emp_master = _try_load_optional_sheet(["Emp_Master", "Employee_Master", "EmpMaster", "Emp Mast"])
        df_leave_register = _try_load_optional_sheet(["Leave_Register", "Leave_Reg", "LeaveReg", "Leave Reg"])
        df_attendance_register = _try_load_optional_sheet(["Attendance_Register", "Attd_Reg", "AttdReg", "Attd Reg"])
        file_bytes.seek(0)

        df_conso.columns = df_conso.columns.astype(str).str.strip()
        if "Month-Year" in df_conso.columns:
            df_conso["Month-Year"] = normalize_month_year(df_conso["Month-Year"])
        df_units.columns = df_units.columns.astype(str).str.strip()

        if "Unit" in df_conso.columns:
            df_conso["Unit"] = df_conso["Unit"].astype(str).str.strip()
            df_conso["Unit_Display"] = df_conso["Unit"].astype(str).str.strip()
            df_conso["Unit_Clean"] = df_conso["Unit"].apply(normalize_unit_key)
        else:
            df_conso["Unit"] = pd.Series(["" for _ in range(len(df_conso))])
            df_conso["Unit_Display"] = pd.Series(["" for _ in range(len(df_conso))])
            df_conso["Unit_Clean"] = ""

        if "Unit" in df_units.columns:
            df_units["Unit"] = df_units["Unit"].astype(str).str.strip()
            df_units["Unit_Clean"] = df_units["Unit"].apply(normalize_unit_key)
        else:
            df_units["Unit"] = pd.Series(["" for _ in range(len(df_units))])
            df_units["Unit_Clean"] = ""

        if "Unit_Clean" in df_conso.columns and "Unit_Clean" in df_units.columns:
            units_state_col = next(
                (c for c in ["State", "STATE", "State/Region", "Region"] if c in df_units.columns),
                None,
            )
            if units_state_col is not None:
                state_lookup = df_units[["Unit_Clean", units_state_col]].drop_duplicates(subset=["Unit_Clean"])
                if units_state_col != "State":
                    state_lookup = state_lookup.rename(columns={units_state_col: "State"})
                df_conso = df_conso.merge(state_lookup, on="Unit_Clean", how="left", suffixes=("", "_master"))
                if "State_master" in df_conso.columns:
                    df_conso["State"] = df_conso["State"].fillna(df_conso["State_master"])
                    df_conso.drop(columns=["State_master"], inplace=True)
            else:
                st.warning(
                    "Units_Master has no 'State' column, so outlets could not be matched to a "
                    "State this run. State-based filtering and form generation may be incomplete "
                    "until the 'State' column is restored."
                )

        return df_conso, df_units, df_mapping_rules, df_col_ref, df_emp_master, df_leave_register, df_attendance_register
    except Exception as exc:
        st.error(f"Failed to download master data from OneDrive: {exc}")
        st.stop()


@st.cache_data(show_spinner=False)
def build_merged_view() -> pd.DataFrame:
    df_conso, df_units, df_mapping_rules, df_col_ref, df_emp_master, df_leave_register, df_attendance_register = load_master_data()
    df = df_conso.copy()

    conso_code_col = next((c for c in df.columns if "code" in c.lower()), None)

    if not df_emp_master.empty and "Unit" in df.columns:
        code_col = next((c for c in df_emp_master.columns if "code" in c.lower()), None)
        if code_col and conso_code_col:
            df = df.merge(
                df_emp_master.add_suffix("_empmast").rename(columns={f"{code_col}_empmast": code_col}),
                left_on=conso_code_col,
                right_on=code_col,
                how="left",
                suffixes=("", "_empmast_dup"),
            )

    if df_attendance_register is not None and not df_attendance_register.empty:
        attendance_code_col = next((c for c in df_attendance_register.columns if "code" in c.lower()), None)
        if attendance_code_col and conso_code_col:
            df = df.merge(
                df_attendance_register.add_suffix("_attendance").rename(
                    columns={f"{attendance_code_col}_attendance": attendance_code_col}
                ),
                left_on=conso_code_col,
                right_on=attendance_code_col,
                how="left",
                suffixes=("", "_attendance_dup"),
            )

    if df_leave_register is not None and not df_leave_register.empty:
        leave_code_col = next((c for c in df_leave_register.columns if "code" in c.lower()), None)
        if leave_code_col and conso_code_col:
            df = df.merge(
                df_leave_register.add_suffix("_leave").rename(
                    columns={f"{leave_code_col}_leave": leave_code_col}
                ),
                left_on=conso_code_col,
                right_on=leave_code_col,
                how="left",
                suffixes=("", "_leave_dup"),
            )

    canonical_columns = {
        "Code": ["Empl_Code", "Code", "Employee Code", "Emp Code"],
        "Employee Name": ["Name_of_the_employee", "Employee Name", "Employee_Name", "Name"],
        "Father Name": ["Father_Name", "Father Name"],
        "Spouse Name": ["Spouce_Name", "Spouse Name", "Spouse_Name"],
        "UAN No": ["UAN No", "UAN", "UAN Number"],
        "PF No": ["PF No", "PF", "Provident Fund No"],
        "ESIC Old No": ["ESIC Old No", "ESIC No", "ESIC"],
        "PAN": ["PAN", "Pan"],
        "Joining_Date": ["Joining_Date", "Joining Date", "Join Date", "Joining_date"],
        "Exit_Date": ["Exit_Date", "Exit Date", "Exit_Date"],
        "Designation": ["Designation", "Designation Name"],
        "Department": ["Department", "Department Name"],
        "Days Paid": ["Days Paid", "Days_Paid"],
        "Days Present": ["Days Present", "Days_Present"],
        "Earned Basic": ["Earned Basic", "Earned_Basic", "Basic"],
        "Earned HRA": ["Earned HRA", "Earned_HRA", "HRA"],
        "Earned Gross Salary": ["Earned Gross Salary", "Earned_Gross_Salary", "Gross Salary", "Gross"],
        "Prov Fund": ["Prov Fund", "Prov_Fund", "PFund"],
        "ESIC": ["ESIC", "ESIC Amount"],
        "PTax": ["PTax", "Professional Tax"],
        "TDS": ["TDS", "Tax Deducted"],
        "Total Deductions": ["Total Deductions", "Total_Deductions", "Deduction", "Total Deduction"],
        "Net Paid": ["Net Paid", "Net_Paid", "Net Salary"],
    }

    for canonical_name, aliases in canonical_columns.items():
        matched_column = next((alias for alias in aliases if alias in df.columns), None)
        if matched_column is not None:
            df[canonical_name] = df[matched_column]
        else:
            df[canonical_name] = pd.Series(["" for _ in range(len(df))])

    state_candidate = next((col for col in ["State", "Region", "Location", "State/Region", "State_Region"] if col in df.columns), None)
    if state_candidate is not None:
        df["State"] = df[state_candidate].fillna("").astype(str).str.strip()
    else:
        df["State"] = pd.Series(["" for _ in range(len(df))])

    if "Unit" in df.columns:
        df["Unit_Raw"] = df["Unit"].astype(str).str.strip()
        df["Unit_Display"] = df["Unit_Raw"]
        df["Unit_Clean"] = df["Unit_Raw"].apply(normalize_unit_key)
    else:
        df["Unit_Raw"] = pd.Series(["" for _ in range(len(df))])
        df["Unit_Display"] = pd.Series(["" for _ in range(len(df))])
        df["Unit_Clean"] = pd.Series(["" for _ in range(len(df))])

    month_candidate = next((col for col in ["Month-Year", "Month Year", "Month", "Pay Month", "Month_Year", "Period", "For the Month", "Date"] if col in df.columns), None)
    if month_candidate is not None:
        df["Month-Year"] = df[month_candidate]
    else:
        df["Month Year"] = pd.Series(["" for _ in range(len(df))])

    for column in ["Employee Name", "Department", "Designation", "Unit_Raw", "Unit_Display", "State", "Month-Year"]:
        if column in df.columns:
            df[column] = df[column].fillna("")

    df["Net Paid"] = pd.to_numeric(df.get("Net Paid", pd.Series([0 for _ in range(len(df))])), errors="coerce").fillna(0)

    address_column = next(
        (c for c in ["Address", "Address1", "Address_1"] if c in df_units.columns),
        None,
    )
    if address_column and "Unit_Clean" in df_units.columns and "Unit_Clean" in df.columns:
        address_lookup = df_units[["Unit_Clean", address_column]].drop_duplicates(subset=["Unit_Clean"])
        address_dict = dict(
            zip(address_lookup["Unit_Clean"].astype(str).str.strip(), address_lookup[address_column])
        )
        df["Unit_Address"] = df["Unit_Clean"].map(address_dict)

    if "Unit_Clean" in df.columns and "Unit_Clean" in df_units.columns:
        unit_name_col = df_units.columns[2] if len(df_units.columns) > 2 else "Unit"
        if unit_name_col in df_units.columns and unit_name_col != "Unit_Clean":
            try:
                unit_lookup = df_units[["Unit_Clean", unit_name_col]].drop_duplicates(subset=["Unit_Clean"])
                unit_dict = dict(zip(unit_lookup["Unit_Clean"].astype(str).str.strip(), 
                                    unit_lookup[unit_name_col].astype(str).str.strip()))
                df["Unit_Display"] = df["Unit_Clean"].map(unit_dict).fillna(df["Unit_Raw"].astype(str).str.strip())
            except Exception as e:
                st.warning(f"Unit name lookup issue: {e}")

    return df


def normalize_header(value: object) -> str:
    if value is None:
        return ""
    return "".join(ch.lower() for ch in str(value) if ch.isalnum())


HEADER_KEYWORDS = ["employee", "code", "name", "father", "spouse", "designation", "department",
                    "days", "basic", "hra", "gross", "deduct", "net", "month", "period"]


def find_header_row(sheet) -> int:
    best_row = 10
    best_score = 0
    for row_idx in range(1, 26):
        row_values = [sheet.cell(row=row_idx, column=col_idx).value for col_idx in range(1, 26)]
        normalized_values = [normalize_header(value) for value in row_values if value is not None]
        distinct_matching_cells = sum(
            1 for value in normalized_values if any(keyword in value for keyword in HEADER_KEYWORDS)
        )
        if distinct_matching_cells >= 2 and distinct_matching_cells > best_score:
            best_score = distinct_matching_cells
            best_row = row_idx
    return best_row


def get_unit_master_details(df_units: pd.DataFrame | None, selected_unit: str | None) -> dict[str, str]:
    if df_units is None or selected_unit is None:
        return {"unit_name": "", "unit_address": "", "ward_circle": ""}

    df_units = df_units.copy()
    df_units.columns = df_units.columns.astype(str).str.strip()

    if "Unit_Clean" not in df_units.columns:
        if "Unit" in df_units.columns:
            df_units["Unit_Clean"] = df_units["Unit"].apply(normalize_unit_key)
        else:
            return {"unit_name": "", "unit_address": "", "ward_circle": ""}

    clean_target = normalize_unit_key(selected_unit)
    match = df_units[df_units["Unit_Clean"].apply(normalize_unit_key) == clean_target]
    if match.empty:
        return {"unit_name": str(selected_unit).strip(), "unit_address": "", "ward_circle": ""}

    row = match.iloc[0]

    addr_col = next((col for col in df_units.columns if "address" in str(col).lower()), None)
    unit_address = ""
    if addr_col and pd.notna(row[addr_col]):
        unit_address = str(row[addr_col]).strip()
    elif len(row) > 4 and pd.notna(row.iloc[4]):
        unit_address = str(row.iloc[4]).strip()

    ward_col = next((col for col in df_units.columns if any(w in str(col).lower() for w in ["ward", "circle"])), None)
    ward_circle = ""
    if ward_col and pd.notna(row[ward_col]):
        ward_circle = str(row[ward_col]).strip()
    elif len(row) > 12 and pd.notna(row.iloc[12]):
        ward_circle = str(row.iloc[12]).strip()

    return {
        "unit_name": str(row["Unit"]).strip() if "Unit" in row.index else str(selected_unit).strip(),
        "unit_address": unit_address,
        "ward_circle": ward_circle,
    }


def get_unit_master_column_value(df_units: pd.DataFrame | None, selected_unit: str | None, column_letter: str) -> object:
    if df_units is None or df_units.empty or not selected_unit or not column_letter:
        return ""
    df_units = df_units.copy()
    df_units.columns = df_units.columns.astype(str).str.strip()
    unit_col = next((c for c in df_units.columns if str(c).strip().lower().rstrip() == "unit"), None)
    if unit_col is None:
        return ""
    match = df_units[df_units[unit_col].apply(normalize_unit_key) == normalize_unit_key(selected_unit)]
    if match.empty:
        return ""
    col_idx0 = column_letter_to_index(column_letter) - 1
    if col_idx0 >= len(match.columns):
        return ""
    value = match.iloc[0, col_idx0]
    return "" if pd.isna(value) else value


def _lookup_col_ref_value(letter: str, df_col_ref: pd.DataFrame | None, row_data: dict) -> object:
    """Look up a Coloums registry entry by its short code (e.g. 'B', 'AT1', 'EN') and
    return the matching field's value from the current employee row. Matching is
    tolerant of stray whitespace, hyphens, and underscores in the registry's own code
    column ('AT-1' vs 'AT_1' vs 'AT1')."""
    if not letter:
        return None
    col_name = get_col_registry(df_col_ref).get(_clean_tag(letter))
    if col_name is not None and col_name in row_data:
        val = row_data.get(col_name, "")
        return val if not pd.isna(val) else ""
    return None


COL_PREFIX_RE = re.compile(r"^col[\s\-_]+", re.IGNORECASE)

# Physical first-data-row for each (State, Form Name) pair, verified directly against
# the real uploaded template for each. This MUST be keyed by state as well as form name:
# multiple states reuse the same form name/number (e.g. "FORM A" exists for both
# Chandigarh and Gujarat, "Form X"/"Form XI"/"Form XII" exist for both Telangana and
# West Bengal) with genuinely different physical row layouts. A flat form-name-only
# dict silently collides across states -- this was confirmed to have caused Gujarat's
# FORM A, Form M, and Form IV A to use Chandigarh/placeholder row numbers instead of
# their own verified ones.
FORM_START_ROWS_BY_STATE = {
    ("CHANDIGARH", "FORM A"): 19,
    ("CHANDIGARH", "FORM C"): 9,
    ("CHANDIGARH", "FORM D"): 8,
    ("CHANDIGARH", "FORM E"): 9,
    ("CHANDIGARH", "FORM IV"): 10,
    ("CHANDIGARH", "FORM V"): 11,
    ("GUJARAT", "FORM A"): 10,
    ("GUJARAT", "FORM P"): 13,
    ("GUJARAT", "FORM M"): 14,
    ("GUJARAT", "FORM IV A"): 10,
    ("GUJARAT", "FORM C"): 12,
    ("TELANGANA", "FORM X"): 7,
    ("TELANGANA", "FORM XI"): 8,
    ("TELANGANA", "FORM XII"): 6,
    ("TELANGANA", "FORM XXII"): 10,
    ("TELANGANA", "FORM XXIII"): 9,
    ("TELANGANA", "FORM XXV"): 10,
    ("TELANGANA", "FORM III"): 11,
    ("WEST BENGAL", "FORM J"): 9,
    ("WEST BENGAL", "FORM M"): 10,
    ("WEST BENGAL", "FORM U"): 10,
    ("WEST BENGAL", "FORM X"): 8,
    ("WEST BENGAL", "FORM XI"): 8,
    ("WEST BENGAL", "FORM XII"): 7,
    ("KARNATAKA", "FORM F"): 13,
    ("KARNATAKA", "FORM H"): 13,
    ("KARNATAKA", "FORM T"): 15,
    ("KARNATAKA", "FORM T MUSTER ROLL"): 13,
    ("HARYANA", "FORM C"): 12,
    ("HARYANA", "FORM D"): 12,
    ("HARYANA", "FORM E"): 12,
    ("HARYANA", "FORM X"): 11,
    ("MAHARASHTRA", "FORM I"): 12,
    ("MAHARASHTRA", "FORM II"): 13,
    ("MAHARASHTRA", "FORM III"): 9,
    ("MAHARASHTRA", "FORM II DAMAGE OR LOSS"): 9,
    ("MAHARASHTRA", "FORM II WAGES REGISTER"): 12,
    ("MAHARASHTRA", "FORM IV OVERTIME REGISTER"): 10,
    ("MAHARASHTRA", "FORM IV REGISTER OF ADVANCE"): 13,
    ("MAHARASHTRA", "FORM 'O'"): 13,
    ("MAHARASHTRA", "FORM 10"): 8,
    ("DELHI", "FORM-G"): 14,
    ("DELHI", "FORM-H"): 10,
    ("DELHI", "FORM I REGISTER  OF LEAVE"): 9,
    ("DELHI", "FORM I REGISTER OF FINE.XLSX"): 7,
    ("DELHI", "FORM-II"): 8,
    ("DELHI", "FORM-IV"): 8,
    ("WEST BENGAL", "FORM V"): 9,
    ("WEST BENGAL", "FORM W"): 12,
    ("UTTARPRADESH", "FORM D"): 10,
    ("UTTARPRADESH", "FORM G"): 13,
    ("UTTARPRADESH", "FORM H"): 11,
    ("UTTARPRADESH", "FORM XIV"): 11,
    ("UTTARPRADESH", "[1][FORM XVII"): 10,
}


def detect_data_start_row(sheet, header_row: int, max_cols: int = 60) -> int:
    """First row under the column-header block (multi-row headers, sub-headers and the
    1,2,3... numbering row) that is empty across the table, i.e. where employee data
    belongs. Rows covered by a merged header cell count as part of the header."""
    covered: dict[int, set] = {}
    for rng in sheet.merged_cells.ranges:
        if rng.max_row < header_row or rng.min_row > header_row + 12:
            continue
        for r in range(rng.min_row, rng.max_row + 1):
            covered.setdefault(r, set()).update(range(rng.min_col, rng.max_col + 1))
    width = 0
    for c in range(1, max_cols + 1):
        if sheet.cell(row=header_row, column=c).value not in (None, "") or c in covered.get(header_row, ()):
            width = c
    width = max(width, 3)

    def row_has_content(r: int) -> bool:
        if covered.get(r) and any(c <= width for c in covered[r]):
            return True
        return any(str(sheet.cell(row=r, column=c).value or "").strip() for c in range(1, width + 1))

    r = header_row + 1
    while r <= header_row + 12 and row_has_content(r):
        r += 1
    return r


# Forms whose first data row cannot be read off the template (special layouts).
FORM_START_ROW_OVERRIDES = {
    ("MAHARASHTRA", "FORM 10"): 8,        # maternity: data replaces the template's NIL row
    ("UTTARPRADESH", "FORM G"): 13,       # template carries sample rows in BB..BJ
    ("CHANDIGARH", "FORM A"): 18,         # rows under 'Other Persons' (young persons block above)
}


def resolve_data_start_row(sheet, header_row: int, selected_state: str | None, form_name: str | None) -> int:
    """First employee row: straight under the template's header and numbering rows, so no
    blank rows are left above the data."""
    key = (str(selected_state or "").strip().upper(), str(form_name or "").strip().upper())
    if key in FORM_START_ROW_OVERRIDES:
        return FORM_START_ROW_OVERRIDES[key]
    return detect_data_start_row(sheet, header_row)


def get_form_start_row(selected_state: str | None, form_name: str | None, default: int = 9) -> int:
    state_key = str(selected_state).strip().upper() if selected_state else ""
    form_key = str(form_name).strip().upper() if form_name else ""
    return FORM_START_ROWS_BY_STATE.get((state_key, form_key), default)


def _looks_like_numbering_row(sheet, row_idx: int, max_col_scan: int = 5) -> bool:
    """Detect a legend/numbering row (e.g. '1','2','3'... or 'Sr. No.') sitting at
    start_row, so employee data never gets pasted directly on top of it. A genuine
    legend row is purely small sequential numeric markers with no real text -- if
    any of the first few columns holds actual text (an employee name, a real
    multi-digit code, etc.), this bails out immediately and treats it as real data,
    not a legend, to avoid ever skipping a genuine first employee row."""
    numeric_hits = 0
    label_hits = 0
    for col_idx in range(1, max_col_scan + 1):
        val = sheet.cell(row=row_idx, column=col_idx).value
        if val is None:
            continue
        text = str(val).strip()
        if not text:
            continue
        normalized = normalize_header(text)
        if normalized in ("srno", "slno", "sino", "serialno"):
            label_hits += 1
            continue
        if re.fullmatch(r"\d{1,2}(\.0)?", text):
            numeric_hits += 1
            continue
        return False
    return (numeric_hits + label_hits) >= 2


INTERNAL_ANNOTATION_PATTERNS = ["salreg", "empmast", "emplmast", "empmaster", "salaryreg"]


def _clear_internal_annotation_row(sheet, row_idx: int, max_col_scan: int = 60) -> None:
    """Clear cells containing known internal build-note annotations (like 'Sal Reg' or
    'Emp Mast' -- leftover data-source notes from template construction) without
    touching genuine statutory sub-headers or numbering legends that might share the
    same row. Deliberately does NOT blank the whole row -- only cells whose text
    matches one of these specific known junk patterns, unlike the old blanket
    reference-row-clearing logic that was removed earlier in this project for
    destroying real sub-headers."""
    if row_idx < 1:
        return
    for col_idx in range(1, max_col_scan + 1):
        cell = sheet.cell(row=row_idx, column=col_idx)
        if cell.value is None:
            continue
        normalized = normalize_header(cell.value)
        if any(pattern in normalized for pattern in INTERNAL_ANNOTATION_PATTERNS):
            safe_write(sheet, cell.coordinate, None)


def _is_col_prefixed(rule_text: str) -> bool:
    return bool(COL_PREFIX_RE.match(rule_text.strip()))

def _extract_col_letter(token: str) -> str:
    token = token.strip()
    token = COL_PREFIX_RE.sub("", token)
    match = re.match(r"[A-Za-z0-9]+", token)
    return match.group(0).upper() if match else ""


EMBEDDED_COL_REF_RE = re.compile(r"\{\s*col[\s\-_]*([a-zA-Z0-9]+)\s*\}", re.IGNORECASE)


def _substitute_embedded_col_refs(text: str, df_col_ref: pd.DataFrame | None, row_data: dict) -> str:
    def _replace(match: re.Match) -> str:
        letter = match.group(1).upper()
        value = _lookup_col_ref_value(letter, df_col_ref, row_data)
        return "" if value in (None, "") else str(value)
    return EMBEDDED_COL_REF_RE.sub(_replace, text)


# ---------------------------------------------------------------------------
# Tag registry + arithmetic formula engine
# ---------------------------------------------------------------------------
_COL_REF_CACHE: dict = {}


def _clean_tag(value: object) -> str:
    return re.sub(r"[\s\-_]+", "", str(value)).strip().upper()


def get_col_registry(df_col_ref: pd.DataFrame | None) -> dict[str, str]:
    """{CLEAN_TAG: conso column name} built once per Coloums DataFrame (first match wins)."""
    if df_col_ref is None or df_col_ref.empty or df_col_ref.shape[1] < 2:
        return {}
    cached = _COL_REF_CACHE.get(id(df_col_ref))
    if cached is not None and cached[0] is df_col_ref:
        return cached[1]
    registry: dict[str, str] = {}
    for code, name in zip(df_col_ref.iloc[:, 0], df_col_ref.iloc[:, 1]):
        if pd.isna(code) or pd.isna(name):
            continue
        key = _clean_tag(code)
        if key and key not in registry:
            registry[key] = str(name).strip()
    if len(_COL_REF_CACHE) > 8:
        _COL_REF_CACHE.clear()
    _COL_REF_CACHE[id(df_col_ref)] = (df_col_ref, registry)
    return registry


# "Col_BU", "Col _BC", "COL-ES", "Col - CQ", "Col BU" ...
_FORMULA_COL_TAG_RE = re.compile(r"col[\s_\-]*([A-Za-z]{1,3}\d{0,2})(?![A-Za-z0-9])", re.IGNORECASE)
_FORMULA_BARE_TAG_RE = re.compile(r"([A-Za-z]{1,3}\d{0,2})(?![A-Za-z0-9])")
_FORMULA_NUM_RE = re.compile(r"\d+(?:\.\d+)?")
_FORMULA_LONE_COL_RE = re.compile(r"col(?![A-Za-z0-9])", re.IGNORECASE)


def tokenize_col_formula(rule_text: str, registry: dict[str, str] | None = None) -> tuple[list, list[str]]:
    """Turn a rule like 'Col_BU -( Col _BC + Col _BD)' into tokens.
    Returns (tokens, notes). Tokens: ('tag','BU') ('num',1.0) ('op','+') ('(',) (')',).
    Parsing stops at the first piece of descriptive text after a complete operand
    (e.g. 'Col_B Code' or 'Col_N Date of entry into service:')."""
    registry = registry or {}
    text = str(rule_text).replace("\xa0", " ").replace("{", "(").replace("}", ")").replace("[", "(").replace("]", ")")
    text = text.replace("–", "-").replace("—", "-").replace("×", "*")
    tokens: list = []
    notes: list[str] = []
    pos = 0
    expect_operand = True
    while pos < len(text):
        ch = text[pos]
        if ch.isspace():
            pos += 1
            continue
        if expect_operand:
            if ch == "(":
                tokens.append(("(",)); pos += 1; continue
            if ch in "+-":  # unary sign
                tokens.append(("num", 0.0)); tokens.append(("op", ch)); pos += 1; continue
            m = _FORMULA_COL_TAG_RE.match(text, pos)
            if m:
                tokens.append(("tag", _clean_tag(m.group(1)))); pos = m.end(); expect_operand = False; continue
            m = _FORMULA_LONE_COL_RE.match(text, pos)
            if m:  # 'COL (BU - ...)' -- the word Col wrapping a group
                pos = m.end(); continue
            m = _FORMULA_NUM_RE.match(text, pos)
            if m:
                tokens.append(("num", float(m.group(0)))); pos = m.end(); expect_operand = False; continue
            m = _FORMULA_BARE_TAG_RE.match(text, pos)
            if m and _clean_tag(m.group(1)) in registry and tokens:
                tokens.append(("tag", _clean_tag(m.group(1)))); pos = m.end(); expect_operand = False; continue
            break
        else:
            if ch in "+-*/":
                tokens.append(("op", ch)); pos += 1; expect_operand = True; continue
            if ch == ")":
                tokens.append((")",)); pos += 1; continue
            if ch == "(":  # 'Col_BU ( Col BO+Col BI )' -- missing operator, read as subtraction
                tokens.append(("op", "-")); tokens.append(("(",)); pos += 1; expect_operand = True
                notes.append("missing operator before '(' read as '-'")
                continue
            break  # trailing descriptive text
    # drop a dangling operator / balance parentheses
    while tokens and tokens[-1][0] == "op":
        tokens.pop()
    depth = 0
    cleaned = []
    for tok in tokens:
        if tok[0] == "(":
            depth += 1
        elif tok[0] == ")":
            if depth == 0:
                continue
            depth -= 1
        cleaned.append(tok)
    cleaned.extend([(")",)] * depth)
    return cleaned, notes


def _to_number(value: object):
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return None if pd.isna(value) else float(value)
    text = str(value).strip().replace(",", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def evaluate_col_formula(tokens: list, get_value) -> tuple[object, list[str]]:
    """Evaluate tokens with + - * / and parentheses (no eval()). get_value(tag) -> raw value.
    Missing / non-numeric operands count as 0. Returns (result, problems); result is ''
    when every operand was blank."""
    problems: list[str] = []
    seen_any = [False]
    pos = [0]

    def peek():
        return tokens[pos[0]] if pos[0] < len(tokens) else None

    def parse_expr():
        val = parse_term()
        while peek() and peek()[0] == "op" and peek()[1] in "+-":
            op = tokens[pos[0]][1]; pos[0] += 1
            rhs = parse_term()
            val = val + rhs if op == "+" else val - rhs
        return val

    def parse_term():
        val = parse_atom()
        while peek() and peek()[0] == "op" and peek()[1] in "*/":
            op = tokens[pos[0]][1]; pos[0] += 1
            rhs = parse_atom()
            if op == "*":
                val *= rhs
            elif rhs == 0:
                problems.append("division by zero -> 0"); val = 0.0
            else:
                val /= rhs
        return val

    def parse_atom():
        tok = peek()
        if tok is None:
            return 0.0
        pos[0] += 1
        if tok[0] == "num":
            return tok[1]
        if tok[0] == "tag":
            raw = get_value(tok[1])
            number = _to_number(raw)
            if raw is None:
                problems.append(f"tag {tok[1]} not found")
            if number is None:
                return 0.0
            seen_any[0] = True
            return number
        if tok[0] == "(":
            val = parse_expr()
            if peek() and peek()[0] == ")":
                pos[0] += 1
            return val
        return 0.0

    result = parse_expr()
    if not seen_any[0]:
        return "", problems
    result = round(result, 2)
    if result == int(result):
        result = int(result)
    return result, problems


def resolve_formula_rule(rule_text: str, df_col_ref: pd.DataFrame | None, row_data: dict) -> object:
    """Resolve a Col-prefixed rule: a single tag (raw value returned) or an arithmetic expression."""
    registry = get_col_registry(df_col_ref)
    tokens, _ = tokenize_col_formula(rule_text, registry)
    tags = [t for t in tokens if t[0] == "tag"]
    if not tags:
        return ""
    if len(tokens) == 1:  # plain single tag
        value = _lookup_col_ref_value(tags[0][1], df_col_ref, row_data)
        return value if value is not None else ""
    return evaluate_col_formula(tokens, lambda tag: _lookup_col_ref_value(tag, df_col_ref, row_data))[0]



def _refresh_month_in_text(text: str, active_month: str | None, selected_year: int | None) -> str:
    """Fixed-text rules such as 'During wage month June 2026' carry a stale month.
    Re-point 'wage month / period / month of <Month YYYY>' to the selected month."""
    if not text or active_month in {"All", "", None}:
        return text
    year_value = selected_year if selected_year is not None else datetime.now().year
    try:
        month_name = datetime(int(year_value), datetime.strptime(str(active_month)[:3], "%b").month, 1).strftime("%B")
    except ValueError:
        return text
    pattern = re.compile(r"((?:wage\s+)?(?:month|period)(?:\s+of|\s+ending)?\s*[:\-]*\s*)" + MONTH_NAME_ALTERNATION + r"[\s,\-]*(\d{4}|\d{2})\b", re.IGNORECASE)
    return pattern.sub(lambda m: f"{m.group(1)}{month_name} {year_value}", text)


# '(Fixed Text)', '(Fix Text)', '- Fixed Text', '(FT)', '( FT )' and a trailing ' FT' all mean "print the text only"
FIXED_TEXT_MARKER_RE = re.compile(
    r"[\(\-]?\s*\bfix(?:ed)?\s*text\b\s*\)?|\s*\(\s*ft\s*\)|(?:\s+|\s*-\s*)ft\s*$", re.IGNORECASE
)
# '1st Day of Month', 'First Date of the month', 'Fist Day of Month' (typo), 'Last Date of the month'
FIRST_DAY_RULE_RE = re.compile(r"\b(?:1st|first|fist)\s+(?:day|date)\b")
LAST_DAY_RULE_RE = re.compile(r"\blast\s+(?:day|date)\b")


def _format_time_value(value: dt_time) -> str:
    """Excel time (working hours) -> '11:30 AM', not '11:30:00'."""
    return value.strftime("%I:%M %p").lstrip("0")


def _active_month_number(active_month: str | None, selected_year: int | None) -> tuple[int, int]:
    active_month_name = active_month if active_month not in {"All", "", None} else "July"
    year_value = int(selected_year if selected_year is not None else datetime.now().year)
    try:
        month_num = datetime.strptime(active_month_name[:3], "%b").month
    except ValueError:
        month_num = datetime.now().month
    return year_value, month_num


def _month_day_rule_value(lowered_rule: str, active_month: str | None, selected_year: int | None) -> datetime | None:
    """First/last day of the selected month (or of the previous month, for rules that say
    'previous month') as a real date, shown as DD/MM/YYYY; None if the rule is not one."""
    if "month" not in lowered_rule:
        return None
    is_first = bool(FIRST_DAY_RULE_RE.search(lowered_rule))
    is_last = bool(LAST_DAY_RULE_RE.search(lowered_rule))
    if not (is_first or is_last):
        return None
    year_value, month_num = _active_month_number(active_month, selected_year)
    if "previous" in lowered_rule or "prev " in lowered_rule:
        month_num -= 1
        if month_num == 0:
            month_num, year_value = 12, year_value - 1
    day = 1 if is_first else calendar.monthrange(year_value, month_num)[1]
    return datetime(year_value, month_num, day)


def _wage_period_text(active_month: str | None, selected_year: int | None) -> str:
    """'Wage Period' rule -> '01/04/2026 To 30/04/2026'."""
    year_value, month_num = _active_month_number(active_month, selected_year)
    last = calendar.monthrange(year_value, month_num)[1]
    return f"01/{month_num:02d}/{year_value} To {last:02d}/{month_num:02d}/{year_value}"


# 'Col_O (If blank: Not Applicable)' -> the ESIC number, or 'Not Applicable' when the employee has none
IF_BLANK_RULE_RE = re.compile(r"\(?\s*if\s+(?:blank|empty)\s*[:\-]?\s*(.*?)\s*\)?\s*$", re.IGNORECASE)


_ONES = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve",
         "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"]
_TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"]


def _words_below_1000(n: int) -> str:
    parts = []
    if n >= 100:
        parts.append(f"{_ONES[n // 100]} Hundred")
        n %= 100
    if n >= 20:
        parts.append(_TENS[n // 10] + (f" {_ONES[n % 10]}" if n % 10 else ""))
    elif n:
        parts.append(_ONES[n])
    return " ".join(parts)


def amount_in_words(amount) -> str:
    """Rupee amount in Indian words, e.g. 20908 -> 'Twenty Thousand Nine Hundred Eight Only'."""
    try:
        rupees = int(round(float(amount)))
    except (TypeError, ValueError):
        return ""
    if rupees == 0:
        return "Zero Only"
    words = []
    for size, name in ((10_000_000, "Crore"), (100_000, "Lakh"), (1000, "Thousand")):
        if rupees >= size:
            words.append(f"{_words_below_1000(rupees // size) if name != 'Crore' else amount_in_words(rupees // size).removesuffix(' Only')} {name}")
            rupees %= size
    if rupees:
        words.append(_words_below_1000(rupees))
    return " ".join(words) + " Only"


IN_WORDS_RULE_RE = re.compile(r"\bin\s*words\b", re.IGNORECASE)


def _outlet_short_name(unit_name: str) -> str:
    """'Delhi Saket' -> 'Saket', 'Delhi-Aerocity' -> 'Aerocity', 'Mumbai BKC Jio World' -> 'BKC Jio World'."""
    parts = re.split(r"[\s\-]+", str(unit_name or "").strip(), maxsplit=1)
    return parts[1].strip() if len(parts) == 2 and parts[1].strip() else str(unit_name or "").strip()


def _fill_outlet_placeholders(text: str, selected_unit: str | None) -> str:
    """'{Outlet}' -> outlet short name, '{Unit}' -> full unit name, in fixed-text rules."""
    if "{" not in text:
        return text
    text = re.sub(r"\{\s*outlet\s*\}", _outlet_short_name(selected_unit), text, flags=re.IGNORECASE)
    return re.sub(r"\{\s*unit\s*\}", str(selected_unit or "").strip(), text, flags=re.IGNORECASE)


def resolve_col_rule(
    rule_str: object,
    df_col_ref: pd.DataFrame | None,
    row_data: dict,
    idx: int = 0,
    active_month: str | None = None,
    selected_year: int | None = None,
    df_units: pd.DataFrame | None = None,
    selected_unit: str | None = None,
) -> object:
    if rule_str is None:
        return ""

    rule_text = str(rule_str).strip()
    if not rule_text:
        return ""
    rule_text = _fill_outlet_placeholders(rule_text, selected_unit)

    blank_match = IF_BLANK_RULE_RE.search(rule_text)
    if blank_match and blank_match.start() > 0:
        fallback = FIXED_TEXT_MARKER_RE.sub("", blank_match.group(1)).strip(" -")
        value = resolve_col_rule(rule_text[: blank_match.start()], df_col_ref, row_data, idx, active_month,
                                 selected_year, df_units, selected_unit)
        if value is None or (isinstance(value, float) and pd.isna(value)) or str(value).strip() in ("", "-", "nan", "NaN", "0"):
            return fallback
        return value

    if EMBEDDED_COL_REF_RE.search(rule_text):
        rule_text = _substitute_embedded_col_refs(rule_text, df_col_ref, row_data)

    lowered_rule = rule_text.lower()

    if FIXED_TEXT_MARKER_RE.search(rule_text):
        cleaned = FIXED_TEXT_MARKER_RE.sub("", rule_text).strip(" -")
        # '1st Day of Month (FT)' still means the date, not the words
        month_day = _month_day_rule_value(cleaned.lower(), active_month, selected_year)
        if month_day is not None:
            return month_day
        return _refresh_month_in_text(cleaned, active_month, selected_year)

    if lowered_rule == "auto_generated" or lowered_rule.startswith("auto"):
        return idx + 1

    if lowered_rule in ("wage period", "wage month period", "leave allowed period"):
        return _wage_period_text(active_month, selected_year)

    if lowered_rule == "wage month":
        month_value = active_month if active_month not in {"All", "", None} else "July"
        year_value = selected_year if selected_year is not None else datetime.now().year
        return f"{month_value[:3]}-{str(year_value)[-2:]}"

    active_month_name = active_month if active_month not in {"All", "", None} else "July"
    year_value = selected_year if selected_year is not None else datetime.now().year
    try:
        month_num = datetime.strptime(active_month_name[:3], "%b").month
    except ValueError:
        month_num = datetime.now().month
    days_in_month = calendar.monthrange(int(year_value), month_num)[1]

    month_day = _month_day_rule_value(lowered_rule, active_month, selected_year)
    if month_day is not None:
        return month_day
    if "days in cal" in lowered_rule:
        return days_in_month

    if "unit master" in lowered_rule and "col" in lowered_rule:
        parts = re.split(r"\s*\+\s*", rule_text)
        resolved_parts = []
        for part in parts:
            match = re.search(r"col_([a-z]+)", part.strip(), flags=re.IGNORECASE)
            if match:
                value = get_unit_master_column_value(df_units, selected_unit, match.group(1))
                if isinstance(value, dt_time):
                    value = _format_time_value(value)
                elif isinstance(value, str) and re.fullmatch(r"\s*\d{1,2}[.:]\d{2}\s*[ap]\.?m\.?\s*", value, flags=re.IGNORECASE):
                    value = re.sub(r"(?i)\s*(\d{1,2})[.:](\d{2})\s*([ap])\.?m\.?\s*", lambda m: f"{m.group(1)}:{m.group(2)} {m.group(3).upper()}M", value)
                if value not in (None, ""):
                    resolved_parts.append(str(value).strip())
        return ", ".join(resolved_parts)

    if _is_col_prefixed(rule_text):
        return resolve_formula_rule(rule_text, df_col_ref, row_data)

    if rule_text.isalpha() and rule_text.isupper() and 1 <= len(rule_text) <= 3:
        value = _lookup_col_ref_value(rule_text, df_col_ref, row_data)
        if value is not None:
            return value

    return rule_text


def get_value_for_header(
    header_value: object,
    row: dict,
    unit_master_details: dict[str, str] | None = None,
    df_mapping_rules: pd.DataFrame | None = None,
    df_col_ref: pd.DataFrame | None = None,
    idx: int = 0,
    df_units: pd.DataFrame | None = None,
    selected_unit: str | None = None,
) -> object:
    normalized = normalize_header(header_value)

    if df_mapping_rules is not None and not df_mapping_rules.empty:
        for _, rule_row in df_mapping_rules.iterrows():
            values = [str(value).strip() for value in rule_row.dropna().tolist() if str(value).strip()]
            if len(values) < 2:
                continue
            if normalize_header(values[0]) == normalized:
                return resolve_col_rule(
                    values[1], df_col_ref, row, idx, df_units=df_units, selected_unit=selected_unit
                )

    # ---------------------------------------------------------------------
    # ULTIMATE FAILSAFE: If Excel Sheet1 rules are empty or fail to read, 
    # Python forcefully catches the Form E and Form IV headers directly here.
    # ---------------------------------------------------------------------
    if "wagespayable" in normalized:
        for key in ["Fixed Monthly Gross", "Earned Gross Salary", "Gross Salary", "Net Paid"]:
            if key in row and pd.notna(row[key]) and str(row[key]).strip() != "":
                return row[key]
                
    if "normalearnings" in normalized or "totalearning" in normalized:
        for key in ["Earned Gross Salary", "Fixed Monthly Gross", "Gross Salary", "Net Paid"]:
            if key in row and pd.notna(row[key]) and str(row[key]).strip() != "":
                return row[key]
                
    if "amountdeducted" in normalized:
        for key in ["Total Deductions", "Deduction", "Total Deduction"]:
            if key in row and pd.notna(row[key]) and str(row[key]).strip() != "":
                return row[key]

    if "lwf" in normalized:
        for key in ["Employer LWF", "Employee LWF", "LWF Employer", "LWF Employee", "LWF"]:
            if key in row and pd.notna(row[key]) and str(row[key]).strip() != "":
                return row[key]

    if "overtime" in normalized:
        for key in ["Overtime", "Over Time", "O_TIME_HRS", "OT_WAGERATE_PERHR"]:
            if key in row and pd.notna(row[key]) and str(row[key]).strip() != "":
                return row[key]
    # ---------------------------------------------------------------------

    if "code" in normalized:
        return row.get("Code", "")
    if any(keyword in normalized for keyword in ["srno", "slno", "sino", "serialno"]):
        return idx + 1
    if any(keyword in normalized for keyword in ["name", "employee"]) and "father" not in normalized and "spouse" not in normalized:
        return row.get("Employee Name", "")
    if "father" in normalized:
        return row.get("Father Name", "")
    if "spouse" in normalized:
        return row.get("Spouse Name", "")
    if "uan" in normalized:
        return row.get("UAN No", "")
    if "pf" in normalized and "no" in normalized:
        return row.get("PF No", "")
    if "esic" in normalized and "old" in normalized:
        return row.get("ESIC Old No", "")
    if "pan" in normalized:
        return row.get("PAN", "")
    if "join" in normalized or "appoint" in normalized:
        return row.get("Joining_Date", "")
    if "exit" in normalized:
        return row.get("Exit_Date", "")
    if "design" in normalized:
        return row.get("Designation", "")
    if "depart" in normalized:
        return row.get("Department", "")
    if "day" in normalized and "paid" in normalized:
        return row.get("Days Paid", "")
    if "day" in normalized and "present" in normalized:
        return row.get("Days Present", "")
    if "basic" in normalized:
        return row.get("Earned Basic", "")
    if "hra" in normalized:
        return row.get("Earned HRA", "")
    if "gross" in normalized:
        return row.get("Earned Gross Salary", "")
    if "prov" in normalized or "provident" in normalized:
        return row.get("Prov Fund", "")
    if "esic" in normalized:
        return row.get("ESIC", "")
    if "ptax" in normalized or "tax" in normalized and "professional" in normalized:
        return row.get("PTax", "")
    if "tds" in normalized:
        return row.get("TDS", "")
    if "deduct" in normalized or "totaldeduct" in normalized:
        return row.get("Total Deductions", "")
    if "net" in normalized or "salary" in normalized:
        return row.get("Net Paid", "")
    if "month" in normalized or "period" in normalized:
        return row.get("Month-Year", "")
    return ""


def column_letter_to_index(column_letter: str) -> int:
    column_letter = column_letter.upper()
    total = 0
    for char in column_letter:
        total = total * 26 + (ord(char) - ord("A") + 1)
    return total


def _coerce_numeric_for_write(value):
    """Turn numeric-looking values into real int/float so Excel treats them as
    numbers instead of text, and whole numbers display cleanly (no trailing
    '.0'). Leaves genuinely non-numeric text and leading-zero codes untouched,
    since those must stay text (e.g. an employee code '0102')."""
    if isinstance(value, bool) or value is None:
        return value
    if isinstance(value, float):
        return int(value) if value.is_integer() else value
    if isinstance(value, int):
        return value
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped:
            return value
        unsigned = stripped[1:] if stripped.startswith("-") else stripped
        if re.fullmatch(r"\d+", unsigned) and (not unsigned.startswith("0") or unsigned == "0"):
            try:
                return int(stripped)
            except ValueError:
                return value
        if re.fullmatch(r"\d+\.\d+", unsigned):
            try:
                as_float = float(stripped)
                return int(as_float) if as_float.is_integer() else as_float
            except ValueError:
                return value
        return value
    # numpy int64/float64 and similar numeric-but-not-Python-native types
    try:
        as_float = float(value)
    except (TypeError, ValueError):
        return value
    return int(as_float) if as_float.is_integer() else as_float


def safe_write(sheet, cell_coordinate: str, value) -> None:
    cell = sheet[cell_coordinate]
    value = _coerce_numeric_for_write(value)
    if isinstance(value, float):
        value = round(value, 2)

    # Prevent scientific notation (e.g., 1.7991E+15) for large IDs like UAN/Accounts/Signatures,
    # and give whole numbers a clean '0' display format (no decimals, no thousands separator,
    # so a narrow column shows the real digits instead of "##").
    is_whole_number = isinstance(value, int) and not isinstance(value, bool)
    is_long_number = value is not None and str(value).strip().lstrip('-').isdigit() and len(str(value).strip().lstrip('-')) >= 10
    # keep the template's own number format (e.g. #,##0.00); only replace General/text/date formats
    keeps_template_format = _is_plain_number_format(cell.number_format)
    if is_long_number or (is_whole_number and not keeps_template_format):
        cell.number_format = '0'
    elif isinstance(value, float) and not keeps_template_format:
        cell.number_format = '0.##'

    if isinstance(cell, MergedCell):
        for merged_range in sheet.merged_cells.ranges:
            if cell_coordinate in merged_range:
                top_left_coord = merged_range.coord.split(":")[0]
                sheet[top_left_coord].value = value
                if is_whole_number or is_long_number:
                    sheet[top_left_coord].number_format = '0'
                elif isinstance(value, float):
                    sheet[top_left_coord].number_format = '0.##'
                _apply_date_only_format(sheet[top_left_coord], value)
                return
    cell.value = value
    _apply_date_only_format(cell, value)


def _is_plain_number_format(fmt) -> bool:
    """True for a real numeric display format worth keeping (not General, text, or a date)."""
    fmt = str(fmt or "General")
    if fmt in ("General", "@"):
        return False
    return not re.search(r"[dmyhs]", re.sub(r'"[^"]*"|\[[^\]]*\]', "", fmt).lower())


DATE_DISPLAY_FORMAT = "DD/MM/YYYY"  # every date in every form: 01/04/2026


def _is_date_only(value) -> bool:
    return isinstance(value, datetime) and (value.hour, value.minute, value.second, value.microsecond) == (0, 0, 0, 0)


def _set_number_format(sheet, coordinate: str, fmt: str) -> None:
    cell = sheet[coordinate]
    if isinstance(cell, MergedCell):
        for merged_range in sheet.merged_cells.ranges:
            if coordinate in merged_range:
                sheet.cell(merged_range.min_row, merged_range.min_col).number_format = fmt
                return
    cell.number_format = fmt


# '05-Mar-1996', '2025-04-10', '10/04/2025', '10-04-2025' typed as text in the payroll file
_TEXT_DATE_FORMATS = ("%d-%b-%Y", "%d-%b-%y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d %H:%M:%S")


def _parse_text_date(value):
    """A data value that is a date written as text becomes a real date (shown DD/MM/YYYY)."""
    if not isinstance(value, str):
        return value
    text = value.strip()
    if not (6 <= len(text) <= 19) or not re.fullmatch(r"[0-9A-Za-z\-/. :]+", text) or not re.search(r"\d{4}|\d{2}$", text):
        return value
    for fmt in _TEXT_DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return value


def _apply_date_only_format(cell, value) -> None:
    """A midnight datetime shows as DD/MM/YYYY, not 'yyyy-mm-dd h:mm:ss'. Title-block cells
    with their own date format (e.g. a month shown as Apr-26) keep it; data cells are always
    set to DD/MM/YYYY by generate_dynamic_form."""
    if not _is_date_only(value):
        return
    fmt = str(cell.number_format or "General")
    if fmt in ("General", "@") or "h" in fmt.lower() or _is_plain_number_format(fmt):
        cell.number_format = DATE_DISPLAY_FORMAT


TEMPLATE_MARKER_FILLS = {"FFBDD6EE", "FFFFFF00", "FF9CC2E5"}

def is_reference_cell(cell) -> bool:
    fill = cell.fill
    if fill and fill.fgColor and fill.fgColor.type == "rgb":
        return fill.fgColor.rgb == "FFFFFF00"
    return False

def detect_table_end_row(sheet, start_row: int, max_scan: int = 500) -> int:
    for row_idx in range(start_row, start_row + max_scan):
        if row_idx > sheet.max_row:
            break
        for col_idx in range(1, 11):
            value = sheet.cell(row=row_idx, column=col_idx).value
            if value is not None and "TOTAL" in str(value).strip().upper():
                return row_idx
        # the template's own pre-printed total row further right ('Total' | =SUM(AM11:AM81) ...),
        # e.g. Delhi Form-H AL82 / Form-IV M80: it is part of the template table, so it gets cleared
        row_values = [sheet.cell(row=row_idx, column=c).value for c in range(11, sheet.max_column + 1)]
        if any(str(v).strip().upper().rstrip(" :=") in ("TOTAL", "GRAND TOTAL") for v in row_values if v is not None) \
                and any(str(v).replace(" ", "").upper().startswith("=SUM(") for v in row_values if v is not None):
            return row_idx

    last_marked_row = start_row
    blank_streak = 0
    for row_idx in range(start_row, start_row + max_scan):
        if row_idx > sheet.max_row:
            break
        row_has_marker = False
        for col_idx in range(1, sheet.max_column + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)
            fill = cell.fill
            if fill and fill.fgColor and fill.fgColor.type == "rgb" and fill.fgColor.rgb in TEMPLATE_MARKER_FILLS:
                row_has_marker = True
                break
        if row_has_marker:
            last_marked_row = row_idx
            blank_streak = 0
        else:
            blank_streak += 1
            if blank_streak >= 5:
                break
    return last_marked_row


def copy_cell_style(source_cell, target_cell) -> None:
    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.border = copy(source_cell.border)
        target_cell.fill = copy(source_cell.fill)
        target_cell.number_format = copy(source_cell.number_format)
        target_cell.alignment = copy(source_cell.alignment)


MONTH_NAME_ALTERNATION = r"(January|February|March|April|May|June|July|August|September|October|November|December)"
DATE_IN_TEXT_RE = re.compile(MONTH_NAME_ALTERNATION + r"[\s\-]*\d{2,4}", re.IGNORECASE)

MONTH_NAMES_LOWER = {
    "january", "february", "march", "april", "may", "june", "july",
    "august", "september", "october", "november", "december",
}


# ---------------------------------------------------------------------------
# Header injection (establishment name / address / month)
# ---------------------------------------------------------------------------
COMPANY_LEGAL_NAME = "Hunger Pangs Private Limited"
# 'company'      -> "Hunger Pangs Private Limited"
# 'unit'         -> "Ahmedabad Palladium"
# 'company_unit' -> "Hunger Pangs Private Limited - Ahmedabad Palladium"
ESTABLISHMENT_NAME_STYLE = "company"

_LABEL_SPLIT_RE = re.compile(r"\s*(?:[:：]\s*[-–—]*|\s[-–—]+\s*|[-–—]+\s)\s*")


def _split_label_value(text: str) -> tuple[str, str | None, str]:
    """'Name of establishment :- Old' -> ('Name of establishment', 'Old', ' :- ').
    No separator -> (text, None, '')."""
    m = _LABEL_SPLIT_RE.search(text)
    if not m or m.start() == 0:
        return text.strip(), None, ""
    return text[: m.start()].strip(), text[m.end():].strip(), text[m.start(): m.end()]


def _classify_header_label(label: str) -> str | None:
    """Which injectable field is this template label asking for?
    Returns 'est_name', 'est_name_address', 'address', 'employer_address', 'registration' or None.
    Table column headers are never passed in (callers only scan rows above the table)."""
    n = normalize_header(label)
    if not n or len(n) > 80:
        return None
    has_addr = "address" in n
    is_est = any(k in n for k in ("establishment", "nameoftheshop", "nameofshop", "shopname", "nameoffactory", "factoryname"))
    is_emp = any(k in n for k in ("employer", "manager", "occupier", "owner"))
    if is_emp:
        return "employer_address" if has_addr else None
    if is_est and has_addr and n.startswith(("nameof", "nameand")) :
        return "est_name_address"
    if is_est and not has_addr and (n.startswith(("nameof", "name")) or n in ("establishmentname", "theestablishmentname")
                                    or "establishmentname" in n or "nameofthe" in n):
        return "est_name"
    if has_addr and (n.startswith("address") or n.startswith("addressofthe")):
        return "address"
    if n.startswith(("registrationno", "registationno", "regnno", "regdno")):
        return "registration"
    return None


_KNOWN_LABEL_RE = re.compile(
    r"^\s*(name\s+of\s+(?:the\s+)?(?:establishment|shop|factory)|address\s+of\s+(?:the\s+)?establishment"
    r"|regis?tration\s+no\.?|regn\.?\s*no\.?)(.*)$",
    re.IGNORECASE | re.DOTALL,
)


def _split_known_label(label: str) -> tuple[str, str]:
    """A label with no ':' whose text runs on past a known label:
    'Name of the establishment OLD NAME' -> ('Name of the establishment', 'OLD NAME'),
    'Registration No........' -> ('Registration No', '........'). Otherwise (label, '')."""
    m = _KNOWN_LABEL_RE.match(label)
    if not m:
        return label, ""
    tail = m.group(2).strip()
    if not tail or re.match(r"(?:and\b|&|/|or\b|with\b|\()", tail, re.IGNORECASE) or "address" in tail.lower():
        return label, ""
    return m.group(1).strip(), tail


def _merged_end_col(sheet, row: int, col: int) -> int:
    for rng in sheet.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return rng.max_col
    return col


_EDN_ANCHOR_RE = re.compile(r"^\s*_edn(?:ref)?\d+\s*$", re.IGNORECASE)
_FOOTNOTE_MARK_RE = re.compile(r"\s*\[\d+\]\s*")


def _clean_template_artefacts(sheet, header_row: int, form_name: str | None) -> None:
    """Word-to-Excel leftovers in the blank templates: a cell holding only '_edn1' / '_ednref1'
    (row-1 title -> the form name, e.g. 'FORM XVII'; anywhere else -> cleared) and '[1]' footnote
    markers inside the title block (' [1][See Rules 12(8)...]' -> '[See Rules 12(8)...]')."""
    form_title = _FOOTNOTE_MARK_RE.sub("", str(form_name or "")).strip(" [")  # '[1][FORM XVII' -> 'FORM XVII'
    for row in sheet.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell) or not isinstance(cell.value, str):
                continue
            if _EDN_ANCHOR_RE.match(cell.value):
                cell.hyperlink = None  # its internal link would put 'Google_Sheet_Link_...' back in the cell
                cell.value = form_title.upper() if cell.row == 1 and form_title else None
            elif cell.row < header_row and _FOOTNOTE_MARK_RE.search(cell.value):
                cell.value = _FOOTNOTE_MARK_RE.sub(" ", cell.value).strip() or None


def _template_table_width(sheet, header_row: int) -> int:
    """Last column of the data table: the right edge (incl. merged ranges) of the header block
    (header row + 2 sub-header/numbering rows). Falls back to the old 51-column cap."""
    width = 0
    for r in range(header_row, header_row + 3):
        for c in range(1, sheet.max_column + 1):
            if sheet.cell(row=r, column=c).value not in (None, ""):
                width = max(width, _merged_end_col(sheet, r, c))
    return width or min(sheet.max_column, 51)


def _find_value_cell(sheet, row: int, col: int, max_reach: int = 12, max_col: int | None = None):
    """The cell that holds (or should hold) the value for a label-only cell: the first
    non-empty plain value to the right of the label's merged range, otherwise the first
    empty writable cell. Stops at the next label (text ending in ':') and never goes past
    max_col (the table's right edge)."""
    start = _merged_end_col(sheet, row, col) + 1
    first_empty = None
    for c in range(start, min(sheet.max_column, max_col or sheet.max_column, start + max_reach) + 1):
        cell = sheet.cell(row=row, column=c)
        val = cell.value
        if val is None or (isinstance(val, str) and not val.strip()):
            if first_empty is None and not isinstance(cell, MergedCell):
                first_empty = cell
            continue
        if isinstance(val, str):
            lbl, existing, _sep = _split_label_value(val)
            if val.strip().endswith(":") or (existing is not None and _classify_header_label(lbl)):
                break
        return cell
    return first_empty


def get_header_values(unit_master_details: dict[str, str], df_units=None, selected_unit=None) -> dict[str, str]:
    unit = (unit_master_details.get("unit_name") or "").strip()
    address = (unit_master_details.get("unit_address") or "").strip()
    if ESTABLISHMENT_NAME_STYLE == "unit":
        est = unit
    elif ESTABLISHMENT_NAME_STYLE == "company_unit" and unit:
        est = f"{COMPANY_LEGAL_NAME} - {unit}"
    else:
        est = COMPANY_LEGAL_NAME
    # optional Units_Master override for the legal establishment name
    if df_units is not None and selected_unit:
        try:
            cols = {str(c).strip().lower(): c for c in df_units.columns}
            key = next((cols[k] for k in ("establishment name", "legal name", "legal entity", "company name") if k in cols), None)
            if key is not None:
                unit_col = next((c for c in df_units.columns if str(c).strip().lower() == "unit"), None)
                match = df_units[df_units[unit_col].apply(normalize_unit_key) == normalize_unit_key(selected_unit)]
                if not match.empty and pd.notna(match.iloc[0][key]) and str(match.iloc[0][key]).strip():
                    est = str(match.iloc[0][key]).strip()
        except Exception:
            pass
    employer = ""
    if df_units is not None and selected_unit:
        try:
            employer = str(get_unit_master_column_value(df_units, selected_unit, "N") or "").strip()
        except Exception:
            employer = ""
    registration = ""
    if df_units is not None and selected_unit:
        try:
            registration = str(get_unit_master_column_value(df_units, selected_unit, "L") or "").strip()
        except Exception:
            registration = ""
    return {"est_name": est, "address": address, "employer_address": employer or address, "unit": unit,
            "registration": registration}


def _header_write(sheet, coordinate: str, value) -> None:
    """safe_write for title-block values, always in black text (some templates mark the
    month placeholder in red)."""
    safe_write(sheet, coordinate, value)
    if isinstance(value, datetime) and value.day != 1:
        # a real date in the title block (period ending 30/04/2026); a 1st-of-month value is
        # the form's month and keeps the template's own month format (e.g. Apr-26)
        _set_number_format(sheet, coordinate, DATE_DISPLAY_FORMAT)
    cell = sheet[coordinate]
    if isinstance(cell, MergedCell):
        for rng in sheet.merged_cells.ranges:
            if coordinate in rng:
                cell = sheet.cell(rng.min_row, rng.min_col)
                break
    font = copy(cell.font)
    font.color = "FF000000"
    cell.font = font


def inject_dynamic_headers(sheet, unit_name, unit_address, selected_month, selected_year,
                           header_row: int | None = None, values: dict[str, str] | None = None,
                           max_col: int | None = None) -> list[str]:
    """Write establishment name / address (and employer name+address) into the sheet's title
    block. Works on the rows ABOVE the data-table header only, so table column headings such as
    'Name & Address of nominee' are never touched. Handles both layouts:
      * label and value in one cell  ('Address: old value')  -> replaced in place
      * label cell + separate value cell ('Address' | ... | 'old value') -> value cell written,
        label left exactly as the template has it.
    Returns a log of what was written (used by the diagnostics)."""
    if values is None:
        values = {"est_name": unit_name or "", "address": unit_address or "",
                  "employer_address": unit_address or "", "unit": unit_name or ""}
    limit = (header_row if header_row else 25)
    limit = max(1, min(limit, 25))
    log: list[str] = []

    # first pass: find the labels
    found = []
    for row_idx in range(1, limit):
        for col_idx in range(1, min(sheet.max_column, 30) + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)
            if isinstance(cell, MergedCell) or not isinstance(cell.value, str) or not cell.value.strip():
                continue
            label, existing, sep = _split_label_value(cell.value)
            kind = _classify_header_label(label)
            if kind:
                found.append((cell, label, existing, sep, kind))
    kinds_present = {k for *_, k in found}

    for cell, label, existing, sep, kind in found:
        if kind == "est_name_address":
            # a separate 'Address' label elsewhere gets the address; otherwise write both here
            value = values["est_name"] if "address" in kinds_present else f"{values['est_name']}, {values['address']}".strip(", ")
        else:
            value = values.get(kind, "")
        if not value:
            continue
        if kind == "employer_address":
            # templates already carry the employer's name/address -- only fill an empty slot
            if existing:
                continue
            target = _find_value_cell(sheet, cell.row, cell.column, max_col=max_col)
            if target is not None and target.value in (None, ""):
                _header_write(sheet, target.coordinate, value)
                log.append(f"{cell.coordinate}: {kind} -> {target.coordinate}")
            continue
        if existing:  # label + old value in one cell
            _header_write(sheet, cell.coordinate, f"{label}{sep if sep.strip() else ': '}{value}")
            log.append(f"{cell.coordinate}: {kind} (in place)")
            continue
        known_label, tail = _split_known_label(label)
        if tail:  # 'Name of the establishment OLD NAME' / 'Registration No.....' -> replaced in place
            _header_write(sheet, cell.coordinate, f"{known_label}: {value}")
            log.append(f"{cell.coordinate}: {kind} (tail replaced in place)")
            continue
        target = _find_value_cell(sheet, cell.row, cell.column, max_col=max_col)
        # an empty slot only takes the value when the label ends in ':'; else write in place
        if target is not None and (target.value not in (None, "") or sep.strip() or label.rstrip().endswith(":")):
            _header_write(sheet, target.coordinate, value)
            log.append(f"{cell.coordinate}: {kind} -> {target.coordinate}")
        else:
            _header_write(sheet, cell.coordinate, f"{label.rstrip(' :')}: {value}")
            log.append(f"{cell.coordinate}: {kind} (appended to label)")
    return log


def _first_of_month(selected_month: str, selected_year: int):
    try:
        month_num = datetime.strptime(str(selected_month)[:3], "%b").month
    except ValueError:
        month_num = datetime.now().month
    return datetime(int(selected_year), month_num, 1)


_DAY_MONTH_YEAR_RE = re.compile(r"\b(\d{1,2})(?:st|nd|rd|th)?\s+" + MONTH_NAME_ALTERNATION + r"[\s,]+(\d{4})\b", re.IGNORECASE)


_NUMERIC_DATE_RE = re.compile(r"\b(\d{1,2})([/\-.])(\d{1,2})([/\-.])(?:19|20)\d{2}\b")


def _ordinal(day: int) -> str:
    suffix = "th" if 10 <= day % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(day % 10, "th")
    return f"{day}{suffix}"


def _refresh_period_range_text(text: str, selected_month: str, selected_year: int) -> str:
    """Re-point 'From 1st June 2026 To 30th June 2026' style ranges to the selected month
    (days <= 15 become the 1st, later days become the last day of the month)."""
    first = _first_of_month(selected_month, selected_year)
    last_day = calendar.monthrange(first.year, first.month)[1]
    month_name = first.strftime("%B")

    def _sub(m: re.Match) -> str:
        day = _ordinal(1 if int(m.group(1)) <= 15 else last_day)
        return f"{day} {month_name} {first.year}"

    text = _DAY_MONTH_YEAR_RE.sub(_sub, text)

    def _sub_numeric(m: re.Match) -> str:  # 01/06/2026, 30-06-2026
        day = 1 if int(m.group(1)) <= 15 else last_day
        return f"{day:0{len(m.group(1))}d}{m.group(2)}{first.month:0{len(m.group(3))}d}{m.group(4)}{first.year}"

    return _NUMERIC_DATE_RE.sub(_sub_numeric, text)


def _month_in_style(original: str, selected_month: str, selected_year: int) -> str:
    """Write the selected month the way the template wrote its own: 'June 2026', 'June-26', 'Jun-2026'..."""
    first = _first_of_month(selected_month, selected_year)
    word = re.match(r"[A-Za-z]+", original.strip()).group(0)
    name = first.strftime("%B") if len(word) > 3 else first.strftime("%b")
    if word.isupper():
        name = name.upper()
    sep_match = re.search(r"[A-Za-z]+([\s\-]*)(\d+)", original)
    sep = sep_match.group(1) if sep_match else "-"
    digits = sep_match.group(2) if sep_match else "00"
    year = str(first.year) if len(digits) == 4 else str(first.year)[-2:]
    return f"{name}{sep or ' '}{year}"


def write_header_month(sheet, selected_month: str, selected_year: int | None = None, header_row: int | None = None) -> None:
    """Make every month / wage-period marker in the title block show the selected month:
      * text cells with an embedded 'Month-YY' / 'Month YYYY' -> that part is replaced
      * 'Month:' style labels with a separate value cell -> value cell written (never the label)
      * stale date cells (a 1st-of-month date left in the template) -> set to the 1st of the month
    Rows at/after the data-table header are never touched (a 'Month' data column stays intact)."""
    if selected_month in {"All", "", None}:
        selected_month = "July"
    if selected_year is None:
        selected_year = datetime.now().year
    keywords = ("month", "forperiod", "periodending", "wageperiod", "period")
    first_day = _first_of_month(selected_month, selected_year)
    month_label = first_day.strftime("%B %Y")
    limit = max(1, min(header_row if header_row else 12, 25))
    done_rows: set[int] = set()

    for row_idx in range(1, limit + 1):
        for col_idx in range(1, min(sheet.max_column, 60) + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)
            if isinstance(cell, MergedCell) or cell.value is None:
                continue
            value = cell.value
            if row_idx == limit:
                # the table-header row itself: only refresh explicit dates such as
                # 'For the Wage Period Ending : 30th June 2026' (a plain 'Month' column is left alone)
                if isinstance(value, str) and (_DAY_MONTH_YEAR_RE.search(value) or _NUMERIC_DATE_RE.search(value)):
                    _header_write(sheet, cell.coordinate, _refresh_period_range_text(value, selected_month, selected_year))
                elif isinstance(value, str) and DATE_IN_TEXT_RE.search(value) and any(k in normalize_header(value) for k in keywords):
                    m = DATE_IN_TEXT_RE.search(value)
                    _header_write(sheet, cell.coordinate, value[: m.start()] + _month_in_style(m.group(0), selected_month, selected_year) + value[m.end():])
                continue
            if isinstance(value, datetime):  # stale date left in the template
                if value.day == 1:
                    _header_write(sheet, cell.coordinate, first_day)
                continue
            if not isinstance(value, str):
                continue
            if _DAY_MONTH_YEAR_RE.search(value) or _NUMERIC_DATE_RE.search(value):  # 'From: 1st June 2026  To: 30th June 2026'
                refreshed = _refresh_period_range_text(value, selected_month, selected_year)
                if refreshed != value:
                    _header_write(sheet, cell.coordinate, refreshed)
                continue
            norm = normalize_header(value)
            if not any(k in norm for k in keywords) or len(norm) > 120 or "auto" in norm:
                # no month label, but an explicit 'June 2026' in the title block
                # (e.g. 'Name of the employer : ...      JUNE 2026', 'Year: June 2026')
                full = re.search(MONTH_NAME_ALTERNATION + r"[\s,\-]*(?:19|20)\d{2}\b", value, re.IGNORECASE)
                if full and "auto" not in norm:
                    _header_write(sheet, cell.coordinate, value[: full.start()] + _month_in_style(full.group(0), selected_month, selected_year) + value[full.end():])
                continue
            m = DATE_IN_TEXT_RE.search(value)
            if m:
                _header_write(sheet, cell.coordinate, value[: m.start()] + _month_in_style(m.group(0), selected_month, selected_year) + value[m.end():])
                continue
            mn = re.search(r"\b" + MONTH_NAME_ALTERNATION + r"\b", value, re.IGNORECASE)
            if mn:  # 'Month: June Year: 2026' -> month name and the year are separate
                new_text = value[: mn.start()] + _first_of_month(selected_month, selected_year).strftime("%B") + value[mn.end():]
                new_text = re.sub(r"\b(19|20)\d{2}\b", str(selected_year), new_text)
                _header_write(sheet, cell.coordinate, new_text)
                continue
            if row_idx in done_rows:
                continue
            # label-only cell: find the month value cell to its right (outside any merge)
            label_text, existing, sep = _split_label_value(value)
            if len(norm) > 30 and not existing:
                # a title such as 'Muster Roll cum Wages Register for the month of' -> month appended
                if re.search(r"\bmonth\s+of\s*[:\-–]*\s*$", value, re.IGNORECASE):
                    _header_write(sheet, cell.coordinate, f"{value.rstrip()} {month_label}")
                    done_rows.add(row_idx)
                continue
            if existing:  # 'Month: <something not a month>' -> overwrite value
                _header_write(sheet, cell.coordinate, f"{label_text}{sep if sep.strip() else ': '}{month_label}")
                done_rows.add(row_idx)
                continue
            start = _merged_end_col(sheet, row_idx, col_idx) + 1
            for c in range(start, min(sheet.max_column, start + 8) + 1):
                probe = sheet.cell(row=row_idx, column=c)
                pv = probe.value
                if pv is None or (isinstance(pv, str) and not pv.strip()):
                    if isinstance(probe, MergedCell):
                        continue
                    _header_write(sheet, probe.coordinate, month_label)
                    done_rows.add(row_idx)
                    break
                if isinstance(pv, datetime):
                    _header_write(sheet, probe.coordinate, first_day)
                    done_rows.add(row_idx)
                    break
                ptxt = str(pv).strip()
                if ptxt.lower().rstrip(".") in MONTH_NAMES_LOWER or DATE_IN_TEXT_RE.search(ptxt):
                    _header_write(sheet, probe.coordinate, selected_month if ptxt.lower().rstrip(".") in MONTH_NAMES_LOWER else month_label)
                    # separate year cell after a month-name cell
                    for yc in range(c + 1, min(sheet.max_column, c + 4) + 1):
                        ycell = sheet.cell(row=row_idx, column=yc)
                        if re.fullmatch(r"\d{4}(\.0)?", str(ycell.value or "").strip()):
                            _header_write(sheet, ycell.coordinate, selected_year)
                            break
                    done_rows.add(row_idx)
                    break
                if isinstance(pv, str) and pv.strip().endswith(":"):
                    break


def inject_form_dates(sheet, form_name: str, selected_month: str, selected_year: int,
                      selected_state: str | None = None) -> None:
    """Form-specific title dates. The Form A/E/IV/V branches below were written for Chandigarh;
    other states reuse those form names with different layouts, so they only run for Chandigarh."""
    if selected_month in {"All", "", None}:
        selected_month = "July"
    year_suffix = str(selected_year)[-2:]
    month_label = f"{selected_month[:3]}-{year_suffix}"
    state_key = str(selected_state).strip().upper() if selected_state else ""

    if state_key == "WEST BENGAL" and str(form_name).strip().upper() == "FORM V":
        # 'For the period ending - ' | <date>: the period END is the last day of the month
        first = _first_of_month(selected_month, selected_year)
        last_day = datetime(first.year, first.month, calendar.monthrange(first.year, first.month)[1])
        for row_idx in range(1, 8):
            label_cell = sheet.cell(row=row_idx, column=1)
            if isinstance(label_cell.value, str) and "period ending" in label_cell.value.lower():
                target = _find_value_cell(sheet, row_idx, 1)
                if target is not None:
                    _header_write(sheet, target.coordinate, last_day)
                break
        return
    if selected_state is not None and state_key != "CHANDIGARH":
        return

    if form_name == "Form A":
        cell_a8 = sheet["A8"]
        current_text = str(cell_a8.value or "")
        marker = "shall take effect from (date)"
        marker_idx = current_text.find(marker)
        if marker_idx != -1:
            prefix = current_text[: marker_idx + len(marker)]
            first = _first_of_month(selected_month, selected_year)
            new_text = f"{prefix} {first:%d/%m/%Y}"
        else:
            new_text = current_text
        safe_write(sheet, "A8", new_text)
    elif form_name == "Form E":
        safe_write(sheet, "A5", f"Wage Period- {selected_month}-{selected_year}")
    elif form_name == "Form IV":
        safe_write(sheet, "A4", f"Month Ending -{selected_month.upper()} {year_suffix}")
    elif form_name == "Form V":
        safe_write(sheet, "A5", f"For the period ending - {selected_month}-{selected_year}")


def verify_generated_form(
    file_path: str | os.PathLike[str],
    form_name: str | None = None,
    known_codes: set[str] | None = None,
    selected_state: str | None = None,
) -> list[str]:
    errors: list[str] = []
    try:
        workbook = load_workbook(file_path, data_only=True)
        sheet = workbook.active
    except Exception as exc:
        return [f"Unable to open generated workbook for QA: {exc}"]

    start_row = resolve_data_start_row(sheet, find_header_row(sheet), selected_state, form_name)
    known_codes = known_codes or set()

    for row_idx in range(1, start_row):
        for col_idx in range(1, 15):
            value = str(sheet.cell(row=row_idx, column=col_idx).value or "")
            if not value.strip():
                continue
            if "ALL-" in value.upper() or "ALL 20" in value.upper():
                errors.append(f"Invalid date string '{value}' found at row {row_idx}, col {col_idx}")
            if "empl_code" in value.lower():
                errors.append(f"Leaked column-header text '{value}' found in header block at row {row_idx}, col {col_idx}")
            elif value.strip() in known_codes:
                errors.append(f"Leaked employee-code value '{value}' found in header block at row {row_idx}, col {col_idx}")

    name_found = False
    for col_idx in range(1, 6):
        candidate_value = str(sheet.cell(row=start_row, column=col_idx).value or "").strip()
        if candidate_value:
            name_found = True
            break
    if not name_found:
        errors.append(f"Employee Name missing at starting row {start_row}")

    for row_idx in range(start_row, min(start_row + 3, sheet.max_row + 1)):
        row_has_data = any(str(sheet.cell(row=row_idx, column=col_idx).value or "").strip() for col_idx in range(1, 8))
        if row_has_data:
            first_value = str(sheet.cell(row=row_idx, column=1).value or "").strip()
            second_value = str(sheet.cell(row=row_idx, column=2).value or "").strip()
            third_value = str(sheet.cell(row=row_idx, column=3).value or "").strip()
            if not any([first_value, second_value, third_value]):
                errors.append(f"Empty employee row detected at row {row_idx}")

    return errors


def find_form_rule_row(df_mapping_rules: pd.DataFrame | None, form_name: str | None, selected_state: str | None) -> int | None:
    if df_mapping_rules is None or df_mapping_rules.empty or form_name is None:
        return None
    if df_mapping_rules.shape[1] < 2:
        return None
    target = str(form_name).strip().upper()
    target_state = str(selected_state).strip().upper() if selected_state is not None else ""
    for row_idx in range(df_mapping_rules.shape[0]):
        candidate = df_mapping_rules.iloc[row_idx, 1]
        state_candidate = df_mapping_rules.iloc[row_idx, 0]
        state_value = str(state_candidate).strip().upper() if pd.notna(state_candidate) else ""
        if pd.notna(candidate) and str(candidate).strip().upper() == target and state_value == target_state:
            return row_idx
    return None

def _is_numeric_or_formula_value_for_totals(value: object) -> bool:
    if isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return True
    if isinstance(value, str):
        if value.startswith("="):
            return True
        candidate = value.strip().replace(",", "")
        if candidate:
            try:
                float(candidate)
                return True
            except ValueError:
                return False
    return False

NON_SUMMABLE_HEADER_TOKENS = {
    "signature", "account", "aadhar", "aadhaar", "pan", "uan", "regn",
    "registration", "licence", "license", "mobile", "phone", "ward", "circle",
    "number", "code", "serial", "ticket", "badge", "token",
}
# per-hour / per-day / monthly rates (Normal rate, Over-time rate, Rate of wages) mean nothing summed;
# earnings columns titled 'Rate of H.R.A.' / 'Rate of D.A.' / allowances are real amounts and stay summed
_RATE_HEADER_RE = re.compile(r"\brate\b", re.IGNORECASE)
_RATE_AMOUNT_HEADER_RE = re.compile(r"h\.?\s*r\.?\s*a\b|\bd\.?\s*a\b|allowance", re.IGNORECASE)

def _is_identifier_header(header_value: object) -> bool:
    header_raw = str(header_value or "").lower()
    tokens = set(re.findall(r"[a-z]+", header_raw))
    is_rate = bool(_RATE_HEADER_RE.search(header_raw)) and not _RATE_AMOUNT_HEADER_RE.search(header_raw)
    return bool(tokens & NON_SUMMABLE_HEADER_TOKENS) or "a/c" in header_raw or is_rate

def write_totals_row(sheet, header_row: int, start_row: int, last_data_row: int, data_col_count: int,
                     skip_cols: set[int] | None = None) -> int:
    """Bold SUM row under the data. Returns the totals row, or last_data_row when no column
    has anything to sum (then no 'Total' row is written at all)."""
    totals_row_idx = last_data_row + 1
    label_written = False

    sum_columns = set()
    populated_columns = set()
    for col_idx in range(3, data_col_count + 1):
        header_text = sheet.cell(row=header_row, column=col_idx).value
        is_identifier_column = _is_identifier_header(header_text) or col_idx in (skip_cols or set())

        column_values = [
            sheet.cell(row=r, column=col_idx).value for r in range(start_row, last_data_row + 1)
        ]
        populated_values = [v for v in column_values if v is not None and str(v).strip() != ""]
        if populated_values:
            populated_columns.add(col_idx)

        if (
            not is_identifier_column
            and populated_values
            and all(_is_numeric_or_formula_value_for_totals(v) for v in populated_values)
        ):
            sum_columns.add(col_idx)
    if not sum_columns:
        return last_data_row

    for col_idx in range(1, data_col_count + 1):
        col_letter = get_column_letter(col_idx)
        target_cell = sheet.cell(row=totals_row_idx, column=col_idx)
        source_cell = sheet.cell(row=last_data_row, column=col_idx)

        copy_cell_style(source_cell, target_cell)
        target_cell.fill = PatternFill(fill_type=None)
        target_cell.value = None

        if col_idx <= 2:
            continue

        if col_idx in sum_columns:
            target_cell.value = f"=SUM({col_letter}{start_row}:{col_letter}{last_data_row})"
            target_cell.font = Font(name=source_cell.font.name, size=source_cell.font.size, bold=True)
        elif not label_written and col_idx in populated_columns:
            target_cell.value = "Total"
            target_cell.font = Font(name=source_cell.font.name, size=source_cell.font.size, bold=True)
            label_written = True

    return totals_row_idx


def _column_header_labels(sheet, header_row: int, start_row: int, data_col_count: int) -> dict[int, str]:
    """{col: 'Part II › Sl No'}: every header row's text above a column, merged headings included."""
    anchors = {}
    for rng in sheet.merged_cells.ranges:
        if rng.max_row >= header_row and rng.min_row < start_row:
            anchors[(rng.min_row, rng.min_col, rng.max_row, rng.max_col)] = sheet.cell(rng.min_row, rng.min_col).value
    labels = {}
    for c in range(1, data_col_count + 1):
        parts = []
        for r in range(header_row, start_row):
            v = sheet.cell(r, c).value
            if v is None:
                for (r1, c1, r2, c2), val in anchors.items():
                    if r1 <= r <= r2 and c1 <= c <= c2:
                        v = val
                        break
            text = re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""
            if text and not re.fullmatch(r"\(?-?\d{1,3}(?:\.0)?[A-Za-z]?\)?", text) and text not in parts:
                parts.append(text)  # the 1, 2, 3 / (10) numbering row is not part of a heading
        labels[c] = " › ".join(parts)
    return labels


# a column whose own heading is a serial number, a year or a date is never added up
_SERIAL_LABEL_RE = re.compile(r"(?:^|›\s*)(?:s\.?\s*l\.?|s\.?\s*r\.?|sr|si|serial)\.?\s*no\.?\s*$|(?:^|›\s*)year\s*$", re.IGNORECASE)


def _non_summable_columns(sheet, header_row: int, start_row: int, data_col_count: int) -> set[int]:
    labels = _column_header_labels(sheet, header_row, start_row, data_col_count)
    return {c for c, label in labels.items() if label and _SERIAL_LABEL_RE.search(label)}


THIN_SIDE = Side(style="thin", color="FF000000")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _table_font(sheet, header_row: int, start_row: int, data_col_count: int) -> tuple[str | None, float | None]:
    """The font most used in the template's table body cells (first data row), else the header."""
    from collections import Counter
    for r in (start_row, header_row):
        counts = Counter()
        for c in range(1, data_col_count + 1):
            f = sheet.cell(r, c).font
            if f is not None and f.name:
                counts[(f.name, f.sz)] += 1
        if counts:
            return counts.most_common(1)[0][0]
    return None, None


def finish_table_layout(sheet, header_row: int, start_row: int, last_content_row: int, data_col_count: int,
                        font_name: str | None = None, font_size: float | None = None) -> None:
    """Thin border on every cell of the data and total rows (all columns of the table), one
    font name and size for the whole table body, and no empty bordered template rows left
    hanging under the table."""
    if font_name is None:
        font_name, font_size = _table_font(sheet, header_row, start_row, data_col_count)
    for r in range(start_row, last_content_row + 1):
        for c in range(1, data_col_count + 1):
            cell = sheet.cell(r, c)
            if isinstance(cell, MergedCell):
                continue
            cell.border = THIN_BORDER
            f = cell.font
            cell.font = Font(name=font_name or f.name, size=font_size or f.sz, bold=f.bold,
                             italic=f.italic, color=f.color)
    # merged cells inside the table: border on every covered cell so the outline is complete
    for rng in sheet.merged_cells.ranges:
        if rng.min_row >= start_row and rng.max_row <= last_content_row:
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, min(rng.max_col, data_col_count) + 1):
                    sheet.cell(r, c).border = THIN_BORDER
    # empty rows straight after the table that only carry template borders: clear the borders
    for r in range(last_content_row + 1, last_content_row + 300):
        if r > sheet.max_row:
            break
        cells = [sheet.cell(r, c) for c in range(1, data_col_count + 1)]
        if any(not isinstance(cell, MergedCell) and cell.value not in (None, "") for cell in cells):
            break
        for cell in cells:
            if not isinstance(cell, MergedCell):
                cell.border = Border()


# page layout wanted per form (Chandigarh Form A prints portrait)
FORM_PAGE_SETUP = {("CHANDIGARH", "FORM A"): "portrait"}


def apply_page_setup(sheet, selected_state: str | None, form_name: str | None) -> None:
    key = (str(selected_state or "").strip().upper(), str(form_name or "").strip().upper())
    orientation = FORM_PAGE_SETUP.get(key)
    if not orientation:
        return
    sheet.page_setup.orientation = orientation
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0


def _split_column_groups(sheet) -> None:
    """openpyxl keeps <col min=2 max=5> as one entry keyed 'B'; widening 'C' then writes an
    overlapping entry and Excel/LibreOffice show the wrong widths. Give every column its own."""
    from openpyxl.worksheet.dimensions import ColumnDimension
    for key, dim in list(sheet.column_dimensions.items()):
        lo, hi = dim.min or 0, dim.max or 0
        if lo and hi and hi > lo:
            for idx in range(lo + 1, hi + 1):
                letter = get_column_letter(idx)
                new = ColumnDimension(sheet, index=letter, width=dim.width, hidden=dim.hidden,
                                      customWidth=dim.customWidth, bestFit=dim.bestFit, outlineLevel=dim.outlineLevel)
                new.min = new.max = idx
                sheet.column_dimensions[letter] = new
            dim.max = lo


def _display_length(cell) -> int:
    """How many characters a value takes on screen, so a column is never too narrow ('####')."""
    val = cell.value
    if val is None:
        return 0
    if isinstance(val, datetime):
        return 10
    if isinstance(val, dt_time):
        return 8
    if isinstance(val, bool):
        return 5
    if isinstance(val, (int, float)):
        fmt = str(cell.number_format or "General")
        decimals = 2 if ("0.00" in fmt or (isinstance(val, float) and val != int(val))) else 0
        text = f"{val:,.{decimals}f}" if "," in fmt else f"{val:.{decimals}f}"
        return len(text)
    if isinstance(val, str) and val.startswith("="):
        return 10
    return max(len(line) for line in str(val).split("\n"))


def apply_smart_formatting(sheet, start_row: int, last_content_row: int, data_col_count: int) -> None:
    """
    Dynamically adjusts column widths and row heights based ONLY on the data rows.
    This prevents ###### errors without destroying the rotated header layouts of Gov forms.
    Also normalizes font weight and computes an explicit fallback row height, since not
    every spreadsheet application (Google Sheets, LibreOffice) auto-calculates wrapped-text
    row height the way Excel does when height is left as None.
    """
    if last_content_row < start_row:
        return

    column_widths: dict[int, float] = {}
    _split_column_groups(sheet)
    merged_cols = {}
    for rng in sheet.merged_cells.ranges:
        if rng.max_row >= start_row and rng.min_row <= last_content_row and rng.max_col > rng.min_col:
            merged_cols[(rng.min_row, rng.min_col)] = rng

    for col_idx in range(1, data_col_count + 1):
        col_letter = get_column_letter(col_idx)
        max_data_len = 0
        max_fixed_len = 0  # numbers and dates cannot wrap: the column must fit them

        # Scan only the DATA rows to determine required width
        for row_idx in range(start_row, last_content_row + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)

            # Force wrap text on data cells to allow vertical expansion
            if cell.alignment:
                cell.alignment = Alignment(
                    horizontal=cell.alignment.horizontal,
                    vertical=cell.alignment.vertical,
                    wrap_text=True,
                    text_rotation=cell.alignment.text_rotation
                )
            else:
                cell.alignment = Alignment(wrap_text=True)

            # Normalize font weight so a data row can't inherit stray bold/non-bold
            # inconsistency from whichever column happened to be used as the style
            # reference. Data rows are always regular weight; the totals row is
            # bolded separately by write_totals_row, which runs after this.
            if cell.font:
                cell.font = Font(
                    name=cell.font.name,
                    size=cell.font.size,
                    bold=False,
                    italic=cell.font.italic,
                    color=cell.font.color,
                )

            val = cell.value
            if val is not None and str(val).strip() != "" and (row_idx, col_idx) not in merged_cols:
                length = _display_length(cell)
                max_data_len = max(max_data_len, length)
                if not isinstance(val, str) or val.startswith("="):
                    max_fixed_len = max(max_fixed_len, length)

        # Gently adjust column width if the data is wide, capping at 35 so it doesn't stretch infinitely
        current_width = sheet.column_dimensions[col_letter].width
        if current_width is None:
            current_width = 8.5  # Excel default
        if max_data_len > 0:
            required_width = max(min(max_data_len + 1.2, 35), max_fixed_len + 2)
            if required_width > current_width:
                current_width = required_width
                sheet.column_dimensions[col_letter].width = current_width
        column_widths[col_idx] = current_width

    # Row height: let Excel auto-fit where it can (height=None), but also compute an
    # explicit fallback so wrapped multi-line text still displays correctly in viewers
    # that don't recalculate wrapped-row height on open.
    for row_idx in range(start_row, last_content_row + 1):
        max_lines_needed = 1
        for col_idx in range(1, data_col_count + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)
            val = cell.value
            if val is None or str(val).strip() == "":
                continue
            width = max(column_widths.get(col_idx, 8.5), 1)
            if (row_idx, col_idx) in merged_cols or not isinstance(val, str):
                continue  # numbers and dates sit on one line; merged cells span wider columns
            for line in str(val).split('\n'):
                lines_needed = max(1, -(-len(line) // max(int(width) - 1, 1)))  # ceiling division
                max_lines_needed = max(max_lines_needed, lines_needed)
        sheet.row_dimensions[row_idx].height = max(15, max_lines_needed * 15)


def run_diagnostic_mapping_test(form_name, filtered_df, df_mapping_rules, df_col_ref, template_bytes, selected_state=None):
    if filtered_df.empty:
        st.error("No employees found to test mapping.")
        return None

    row = filtered_df.iloc[0].to_dict()
    template_bytes.seek(0)
    workbook = load_workbook(template_bytes)
    sheet = workbook.active
    
    header_row = find_header_row(sheet)
    header_cells = [sheet.cell(row=header_row, column=col_idx).value for col_idx in range(1, 52)]
    
    start_row = resolve_data_start_row(sheet, header_row, selected_state, form_name)
    form_rule_row = find_form_rule_row(df_mapping_rules, form_name, selected_state)
    
    logs = []
    
    for col_idx in range(1, 25):
        col_letter = get_column_letter(col_idx)
        header_val = str(header_cells[col_idx-1]).replace("\n", " ") if col_idx <= len(header_cells) else ""
        source_cell = sheet.cell(row=start_row, column=col_idx)
        
        is_ref = is_reference_cell(source_cell)
        is_formula = isinstance(source_cell.value, str) and source_cell.value.startswith("=")
        
        rule = ""
        if form_rule_row is not None:
            rule_col_index = col_idx + 6
            if rule_col_index < df_mapping_rules.shape[1]:
                rule_candidate = df_mapping_rules.iloc[form_rule_row, rule_col_index]
                if pd.notna(rule_candidate):
                    rule = str(rule_candidate).strip()
                    if rule == 'nan': rule = ""
                
        mapped_target = ""
        extracted_value = ""
        note = ""

        if is_ref:
            extracted_value = "[SKIPPED: YELLOW TEMPLATE CELL]"
            note = f"Protected template constant: {source_cell.value}"
        elif is_formula:
            extracted_value = "[SKIPPED: TEMPLATE FORMULA]"
            note = f"Protected template constant: {source_cell.value}"
        elif _is_col_prefixed(rule):
            registry = get_col_registry(df_col_ref)
            tokens, parse_notes = tokenize_col_formula(rule, registry)
            sub_letters = [t[1] for t in tokens if t[0] == "tag"]
            mapped_target = " ".join(
                (t[1] if t[0] in ("tag", "op") else str(t[1]) if t[0] == "num" else t[0]) for t in tokens
            )
            missing_letters = [l for l in sub_letters if l not in registry]

            resolved_value = resolve_col_rule(rule, df_col_ref, row, 0)
            if resolved_value not in (None, ""):
                extracted_value = str(resolved_value)
                note = "✅ Exact match successful" if len(tokens) == 1 else "✅ Formula evaluated"
            elif missing_letters:
                note = f"❌ Rule letter(s) {', '.join(missing_letters)} not found in Coloums mapping sheet!"
            else:
                extracted_value = "BLANK"
                note = f"❌ TARGET '{mapped_target}' resolved but this employee's data is blank for it."
            if parse_notes:
                note += " (" + "; ".join(parse_notes) + ")"
        elif rule:
            resolved_value = resolve_col_rule(rule, df_col_ref, row, 0)
            extracted_value = str(resolved_value) if resolved_value not in (None, "") else "BLANK"
            note = f"Evaluated via manual rule: {rule}"
        else:
            extracted_value = "..."
            note = "Fallback to direct header matching"

        logs.append({
            "Excel Column": f"{col_letter} ({col_idx})",
            "Template Header": header_val[:35] + "..." if len(header_val) > 35 else header_val,
            "Sheet1 Rule": rule,
            "Mapped To (Coloums)": mapped_target,
            "Value Found in Data": extracted_value,
            "Diagnostic Note": note
        })
        
    logs_df = pd.DataFrame(logs)
    st.markdown("This table shows exactly how the code is matching data to the template columns for the first employee. Use this to spot misspelled headers or missing data.")
    st.dataframe(logs_df, use_container_width=True)
    return logs_df


def generate_dynamic_form(
    filtered_df: pd.DataFrame,
    template_source: io.BytesIO,
    selected_month: str,
    selected_year: int,
    form_name: str | None = None,
    selected_state: str | None = None,
    df_mapping_rules: pd.DataFrame | None = None,
    df_col_ref: pd.DataFrame | None = None,
    df_units: pd.DataFrame | None = None,
    selected_unit: str | None = None,
) -> BytesIO:
    template_source.seek(0)
    workbook = load_workbook(template_source)
    sheet = workbook.active

    selected_month = selected_month.split("-")[0] if selected_month not in {"All", "", None} else "July"

    unit_master_details = get_unit_master_details(df_units, selected_unit)
    header_row = find_header_row(sheet)
    table_width = _template_table_width(sheet, header_row)
    _clean_template_artefacts(sheet, header_row, form_name)

    write_header_month(sheet, selected_month, selected_year, header_row=header_row)
    inject_dynamic_headers(
        sheet,
        unit_master_details.get("unit_name", ""),
        unit_master_details.get("unit_address", ""),
        selected_month,
        selected_year,
        header_row=header_row,
        values=get_header_values(unit_master_details, df_units, selected_unit),
        max_col=table_width,
    )
    if form_name:
        inject_form_dates(sheet, form_name, selected_month, selected_year, selected_state)

    header_cells = [sheet.cell(row=header_row, column=col_idx).value for col_idx in range(1, table_width + 1)]

    form_key = str(form_name).strip().upper() if form_name else ""
    start_row = resolve_data_start_row(sheet, header_row, selected_state, form_name)
    _clear_internal_annotation_row(sheet, start_row - 1)
    table_end_row = detect_table_end_row(sheet, start_row)

    # Maternity register (e.g. Maharashtra Form 10): only women who took maternity leave.
    # None -> no rows and no totals; the template's own 'No eligible employee | NIL' row stays.
    keep_template_rows = False
    title_text = " ".join(
        str(sheet.cell(row=r, column=c).value or "") for r in range(1, header_row) for c in range(1, 6)
    ).lower()
    if "maternity" in title_text and "Gender" in filtered_df.columns:
        is_female = filtered_df["Gender"].astype(str).str.strip().str.upper().str.startswith("F")
        if "Maternity Leave" in filtered_df.columns:
            is_female &= pd.to_numeric(filtered_df["Maternity Leave"], errors="coerce").fillna(0) > 0
        filtered_df = filtered_df[is_female]
        keep_template_rows = filtered_df.empty
    row_count = len(filtered_df)

    active_month = (selected_month.split("-")[0] if selected_month not in {"All", "", None} else "July")
    month_label = f"{active_month[:3]}-{str(selected_year)[-2:]}"
    # Chandigarh only: UP 'Form D' column F is the deduction amount, not a wage month
    wage_month_columns = (
        {"Form E": "E", "Form D": "F"} if str(selected_state or "").strip().upper() in ("", "CHANDIGARH") else {}
    )
    form_rule_row = find_form_rule_row(df_mapping_rules, form_name, selected_state)

    data_col_count = table_width
    serial_cols: set[int] = set()

    for offset in range(row_count):
        row = filtered_df.iloc[offset].to_dict()
        row_idx = start_row + offset
        for col_idx in range(1, data_col_count + 1):
            target_cell = sheet.cell(row=row_idx, column=col_idx)
            source_cell = sheet.cell(row=start_row, column=col_idx)
            copy_cell_style(source_cell, target_cell)

            if is_reference_cell(source_cell):
                continue

            if isinstance(target_cell.value, str) and target_cell.value.startswith("="):
                continue

            rule_value = ""
            if df_mapping_rules is not None and not df_mapping_rules.empty and form_rule_row is not None:
                rule_col_index = col_idx + 6
                if rule_col_index < df_mapping_rules.shape[1]:
                    candidate = df_mapping_rules.iloc[form_rule_row, rule_col_index]
                    if isinstance(candidate, dt_time):  # a time typed straight into Sheet1 (MH Form II H/J/K)
                        rule_value = _format_time_value(candidate)
                    elif pd.notna(candidate) and str(candidate).strip():
                        rule_value = str(candidate).strip()

            if rule_value and rule_value.lower().startswith("auto"):
                serial_cols.add(col_idx)
            if rule_value and IN_WORDS_RULE_RE.search(rule_value):
                amount = (resolve_formula_rule(IN_WORDS_RULE_RE.sub("", rule_value).replace("convert", "").replace("Convert", "").strip(), df_col_ref, row)
                          if _is_col_prefixed(re.sub(r"(?i)^\s*convert\s*", "", rule_value)) else sheet.cell(row=row_idx, column=col_idx - 1).value)
                cell_value = amount_in_words(amount) if amount not in (None, "") else ""
            elif rule_value:
                cell_value = resolve_col_rule(
                    rule_value,
                    df_col_ref,
                    row,
                    offset,
                    active_month=active_month,
                    selected_year=selected_year,
                    df_units=df_units,
                    selected_unit=selected_unit,
                )
            else:
                header_value = header_cells[col_idx - 1] if col_idx <= len(header_cells) else None
                cell_value = get_value_for_header(
                    header_value,
                    row,
                    unit_master_details=unit_master_details,
                    df_mapping_rules=df_mapping_rules,
                    df_col_ref=df_col_ref,
                    idx=offset,
                    df_units=df_units,
                    selected_unit=selected_unit,
                )

            cell_value = _parse_text_date(cell_value)
            coordinate = f"{get_column_letter(col_idx)}{row_idx}"
            safe_write(sheet, coordinate, cell_value)
            if _is_date_only(cell_value):
                _set_number_format(sheet, coordinate, DATE_DISPLAY_FORMAT)

        if form_name in wage_month_columns:
            month_col_letter = wage_month_columns[form_name]
            month_col_idx = column_letter_to_index(month_col_letter)
            month_cell = sheet.cell(row=row_idx, column=month_col_idx)
            copy_cell_style(sheet.cell(row=start_row, column=month_col_idx), month_cell)
            safe_write(sheet, month_cell.coordinate, month_label)

    # ADD TOTALS ROW SAFELY
    totals_row_idx = start_row - 1
    if row_count > 0:
        last_data_row = start_row + row_count - 1
        totals_row_idx = write_totals_row(sheet, header_row, start_row, last_data_row, data_col_count,
                                          skip_cols=serial_cols | _non_summable_columns(sheet, header_row, start_row, data_col_count))

    # Clear remaining unused template rows inside the blue/yellow boundary (Leaves footers untouched)
    clear_start_row = totals_row_idx + 1
    if table_end_row >= clear_start_row and not keep_template_rows:
        amount_to_delete = table_end_row - clear_start_row + 1
        sheet.delete_rows(clear_start_row, amount_to_delete)

    # VISUAL FIX 2: Smart Auto-Fit (Prevents ###### without destroying headers)
    last_content_row = totals_row_idx if row_count > 0 else start_row - 1
    apply_smart_formatting(sheet, start_row, last_content_row, data_col_count)

    # VISUAL FIX 3: Strip Background Colors Only (Preserves Text Rotation!)
    for row_idx in range(start_row, last_content_row + 1):
        for col_idx in range(1, data_col_count + 1):
            cell = sheet.cell(row=row_idx, column=col_idx)
            # Remove the yellow/blue highlights
            cell.fill = PatternFill(fill_type=None)

    # VISUAL FIX 4: every table cell gets a border, one font for the whole table body,
    # and empty bordered template rows left under the table are cleared
    if row_count > 0:
        finish_table_layout(sheet, header_row, start_row, last_content_row, data_col_count)
    apply_page_setup(sheet, selected_state, form_name)

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


# ---------------------------------------------------------------------------
# Mapping Editor helpers (template header <-> Conso Data header -> Sheet1 rule)
# ---------------------------------------------------------------------------
RULE_KIND_KEEP = "Keep current rule"
RULE_KIND_CONSO = "Conso Data column"
RULE_KIND_FORMULA = "Formula (Conso columns with + - × ÷)"
RULE_KIND_FIXED = "Fixed text"
RULE_KIND_AUTO = "Serial number (auto)"
RULE_KIND_WAGE_MONTH = "Wage month"
RULE_KIND_UNIT = "Unit Master column(s)"
RULE_KIND_BLANK = "Blank (clear rule)"
RULE_KINDS = [RULE_KIND_KEEP, RULE_KIND_CONSO, RULE_KIND_FORMULA, RULE_KIND_FIXED,
              RULE_KIND_AUTO, RULE_KIND_WAGE_MONTH, RULE_KIND_UNIT, RULE_KIND_BLANK]
FORMULA_OPERATORS = {"+": "+", "−": "-", "×": "*", "÷": "/"}


def conso_header_options(df_col_ref: pd.DataFrame | None) -> dict[str, str]:
    """{tag: 'BU · Earned Gross Salary'} in Coloums-sheet order, skipping separator rows."""
    options: dict[str, str] = {}
    if df_col_ref is None or df_col_ref.empty or df_col_ref.shape[1] < 2:
        return options
    for code, name in zip(df_col_ref.iloc[:, 0], df_col_ref.iloc[:, 1]):
        if pd.isna(code) or pd.isna(name):
            continue
        tag = _clean_tag(code)
        label = str(name).strip()
        if not tag or label in {":", ""} or tag in options:
            continue
        options[tag] = f"{tag} · {label}"
    return options


def build_rule_string(kind: str, *, tags: list[str] | None = None, operators: list[str] | None = None,
                      text: str = "", unit_letters: list[str] | None = None) -> str:
    """The exact text stored in Sheet1 for a UI selection (round-trips through resolve_col_rule)."""
    if kind == RULE_KIND_CONSO and tags:
        return f"Col_{tags[0]}"
    if kind == RULE_KIND_FORMULA and tags:
        parts = [f"Col_{tags[0]}"]
        for op, tag in zip(operators or [], tags[1:]):
            parts.append(f"{FORMULA_OPERATORS.get(op, op)} Col_{tag}")
        return " ".join(parts)
    if kind == RULE_KIND_FIXED:
        return f"{text.strip()} (Fixed Text)" if text.strip() else ""
    if kind == RULE_KIND_AUTO:
        return "Auto_generated"
    if kind == RULE_KIND_WAGE_MONTH:
        return "Wage Month"
    if kind == RULE_KIND_UNIT and unit_letters:
        return " + ".join(f"Unit Master_Col_{l}" for l in unit_letters)
    return ""


def describe_rule(rule: object, df_col_ref: pd.DataFrame | None) -> str:
    """Human readable version of a stored rule, e.g. 'Col_BU - Col_BC' -> 'Earned Gross Salary − Earned Basic'."""
    text = "" if rule is None or (not isinstance(rule, str) and pd.isna(rule)) else str(rule).strip()
    if not text:
        return ""
    if not _is_col_prefixed(text):
        return text
    registry = get_col_registry(df_col_ref)
    tokens, _ = tokenize_col_formula(text, registry)
    pretty = {"+": "+", "-": "−", "*": "×", "/": "÷"}
    out = []
    for tok in tokens:
        if tok[0] == "tag":
            out.append(registry.get(tok[1], f"?{tok[1]}"))
        elif tok[0] == "op":
            out.append(pretty[tok[1]])
        elif tok[0] == "num":
            out.append(f"{tok[1]:g}")
        else:
            out.append(tok[0])
    return " ".join(out)


def suggest_conso_tag(template_label: str, conso_options: dict[str, str]) -> str | None:
    """Best-guess Conso Data tag for a template header (shown as a hint, never applied automatically)."""
    import difflib
    target = normalize_header(template_label.split("›")[-1])
    if not target or target in {"noheader"}:
        return None
    best_tag, best_score = None, 0.0
    for tag, label in conso_options.items():
        name = normalize_header(label.split("·", 1)[-1])
        if not name:
            continue
        score = difflib.SequenceMatcher(None, target, name).ratio()
        if name in target or target in name:
            score = max(score, 0.75)
        if score > best_score:
            best_tag, best_score = tag, score
    return best_tag if best_score >= 0.6 else None


def get_template_columns(template_bytes, selected_state: str | None, form_name: str | None, max_cols: int = 51) -> list[dict]:
    """Template column list [{'col': 1, 'letter': 'A', 'label': 'Code'}, ...] built from the
    table's header rows (merged parent headings are joined with their sub-headings)."""
    template_bytes.seek(0)
    sheet = load_workbook(template_bytes).active
    header_row = find_header_row(sheet)
    start_row = resolve_data_start_row(sheet, header_row, selected_state, form_name)
    last_header_row = max(header_row, start_row - 1)
    if last_header_row > header_row and _looks_like_numbering_row(sheet, last_header_row):
        last_header_row -= 1
    anchors = {}
    for rng in sheet.merged_cells.ranges:
        anchors[(rng.min_row, rng.min_col, rng.max_row, rng.max_col)] = sheet.cell(rng.min_row, rng.min_col).value

    def text_at(r: int, c: int):
        cell = sheet.cell(r, c)
        if cell.value is not None:
            return cell.value
        for (r1, c1, r2, c2), val in anchors.items():
            if r1 <= r <= r2 and c1 <= c <= c2:
                return val
        return None

    columns = []
    last_col = max(min(sheet.max_column, max_cols), _template_table_width(sheet, header_row))
    for c in range(1, last_col + 1):
        parts: list[str] = []
        for r in range(header_row, last_header_row + 1):
            v = text_at(r, c)
            if v is None:
                continue
            t = re.sub(r"\s+", " ", str(v)).strip()
            if not t or re.fullmatch(r"\d{1,2}(\.0)?", t) or t in parts:
                continue
            parts.append(t)
        columns.append({"col": c, "letter": get_column_letter(c), "label": " › ".join(parts) or "(no header)"})
    while columns and columns[-1]["label"] == "(no header)":
        columns.pop()
    return columns


def get_rule_for_column(df_mapping_rules: pd.DataFrame, rule_row: int, col_idx: int) -> str:
    j = col_idx + 6
    if j >= df_mapping_rules.shape[1]:
        return ""
    v = df_mapping_rules.iloc[rule_row, j]
    return "" if pd.isna(v) else str(v).strip()


def _sheet_xml_path(zf: zipfile.ZipFile, sheet_name: str) -> str:
    """Zip path of a worksheet's XML (e.g. 'xl/worksheets/sheet4.xml') looked up by sheet name."""
    wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
    rels_xml = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = re.search(r'<(?:\w+:)?sheet\b[^>]*\bname="' + re.escape(sheet_name) + r'"[^>]*/?>', wb_xml)
    if not m:
        raise KeyError(f"Sheet '{sheet_name}' not found in workbook")
    rid = re.search(r'\br:id="([^"]+)"', m.group(0)) or re.search(r'\bid="([^"]+)"', m.group(0))
    rel = re.search(r'<Relationship\b[^>]*\bId="' + re.escape(rid.group(1)) + r'"[^>]*>', rels_xml)
    target = re.search(r'\bTarget="([^"]+)"', rel.group(0)).group(1)
    target = target.lstrip("/")
    return target if target.startswith("xl/") else "xl/" + target


def _xml_escape(text: str) -> str:
    return (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;"))


def _col_number(ref: str) -> int:
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def _patch_sheet_xml(xml: str, row_num: int, cells: dict[int, str]) -> str:
    """Set text cells in one row of a worksheet XML without touching anything else."""
    def cell_xml(col: int, text: str, style: str | None) -> str:
        ref = f"{get_column_letter(col)}{row_num}"
        s_attr = f' s="{style}"' if style else ""
        if text == "":
            return f'<c r="{ref}"{s_attr}/>'
        return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{_xml_escape(text)}</t></is></c>'

    row_re = re.compile(r'<row\b[^>]*\br="' + str(row_num) + r'"[^>]*?(?:/>|>.*?</row>)', re.DOTALL)
    m = row_re.search(xml)
    if m is None:  # row missing: insert it before the first later row (or at the end of sheetData)
        new_row = f'<row r="{row_num}">' + "".join(cell_xml(c, t, None) for c, t in sorted(cells.items())) + "</row>"
        for later in re.finditer(r'<row\b[^>]*\br="(\d+)"', xml):
            if int(later.group(1)) > row_num:
                return xml[: later.start()] + new_row + xml[later.start():]
        return xml.replace("</sheetData>", new_row + "</sheetData>", 1) if "</sheetData>" in xml else xml.replace("<sheetData/>", f"<sheetData>{new_row}</sheetData>", 1)

    row_xml = m.group(0)
    if row_xml.endswith("/>"):
        row_open, body, row_close = row_xml[:-2] + ">", "", "</row>"
    else:
        open_end = row_xml.index(">") + 1
        row_open, body, row_close = row_xml[:open_end], row_xml[open_end:-len("</row>")], "</row>"
    cell_re = re.compile(r'<c\b[^>]*\br="([A-Z]+)' + str(row_num) + r'"[^>]*?(?:/>|>.*?</c>)', re.DOTALL)
    existing = [(mm.start(), mm.end(), _col_number(mm.group(1)), mm.group(0)) for mm in cell_re.finditer(body)]
    todo = dict(cells)
    out, pos = [], 0
    for start, end, col, cxml in existing:
        # insert new cells that belong before this one
        for c in sorted(k for k in todo if k < col):
            out.append(body[pos:start]); pos = start
            out.append(cell_xml(c, todo.pop(c), None))
        out.append(body[pos:start])
        if col in todo:
            style = re.search(r'\bs="(\d+)"', cxml)
            out.append(cell_xml(col, todo.pop(col), style.group(1) if style else None))
        else:
            out.append(cxml)
        pos = end
    out.append(body[pos:])
    for c in sorted(todo):
        out.append(cell_xml(c, todo[c], None))
    # keep the row's spans attribute (if any) wide enough
    max_col = max([col for _, _, col, _ in existing] + list(cells))
    row_open = re.sub(r'\bspans="(\d+):(\d+)"', lambda sm: f'spans="{sm.group(1)}:{max(int(sm.group(2)), max_col)}"', row_open)
    return xml[: m.start()] + row_open + "".join(out) + row_close + xml[m.end():]


def save_rule_edits(master_path: str, rule_row: int, edits: dict[int, str]) -> bytes:
    """Write {template_col_idx: rule_text} into Sheet1 of the master workbook and return the
    saved file's bytes.

    Only Sheet1's XML is patched inside the .xlsx package; every other part of the file
    (Conso_Data, Units_Master, Coloums, comments, Excel-online metadata) is copied byte for
    byte. Re-saving the whole workbook through openpyxl dropped parts Excel Online relies on
    and left a file SharePoint refused to open ("file format may not be matching")."""
    with open(master_path, "rb") as f:
        original = f.read()
    zin = zipfile.ZipFile(io.BytesIO(original))
    sheet_path = _sheet_xml_path(zin, "Sheet1")
    sheet_xml = zin.read(sheet_path).decode("utf-8")
    cells = {col_idx + 7: ("" if rule_text in (None, "") else str(rule_text)) for col_idx, rule_text in edits.items()}
    patched = _patch_sheet_xml(sheet_xml, rule_row + 1, cells)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = patched.encode("utf-8") if item.filename == sheet_path else zin.read(item.filename)
            zout.writestr(item, data)
    new_bytes = out.getvalue()

    # sanity check before replacing the master: must re-open and hold the new values
    check = load_workbook(io.BytesIO(new_bytes), read_only=True)["Sheet1"]
    row_vals = next(check.iter_rows(min_row=rule_row + 1, max_row=rule_row + 1, values_only=True))
    for col, text in cells.items():
        got = row_vals[col - 1] if col - 1 < len(row_vals) else None
        if (got or "") != text:
            raise RuntimeError(f"Verification failed for column {get_column_letter(col)}: wrote {text!r}, read {got!r}")

    tmp_path = f"{master_path}.tmp"
    with open(tmp_path, "wb") as f:
        f.write(new_bytes)
    os.replace(tmp_path, master_path)
    return new_bytes



# ---------------------------------------------------------------------------
# New payroll layout: move Coloums letters and Sheet1 tags with the columns
# ---------------------------------------------------------------------------
_REMAP_COL_TAG_RE = re.compile(r"(col[\s_\-]*)([A-Z]{1,2})(?![A-Za-z0-9])", re.IGNORECASE)
_REMAP_BARE_AFTER_OP_RE = re.compile(r"(?<=[+\-*/(])(\s*)([A-Z]{1,2})(?![A-Za-z0-9])")


def remap_rule_letters(text: object, letter_map: dict[str, str]) -> object:
    """'Col_BU - (Col_BC + Col_BD)' -> 'Col_BW - (Col_BD + Col_BE)' for {old letter: new letter}.
    Unit Master rules, aliases (AT1, LVO, LWF1) and plain words are left alone."""
    if not isinstance(text, str) or "unit master" in text.lower():
        return text
    spans = [(m.start(2), m.end(2), m.group(2)) for m in _REMAP_COL_TAG_RE.finditer(text) if m.group(2).isupper()]
    if _is_col_prefixed(text):
        for m in _REMAP_BARE_AFTER_OP_RE.finditer(text):
            if not any(a <= m.start(2) < b for a, b, _ in spans):
                spans.append((m.start(2), m.end(2), m.group(2)))
    elif re.fullmatch(r"\s*[A-Z]{1,3}\s*", text):
        return letter_map.get(text.strip(), text)
    out, pos = [], 0
    for a, b, letter in sorted(spans):
        out.append(text[pos:a]); out.append(letter_map.get(letter, letter)); pos = b
    out.append(text[pos:])
    return "".join(out)


def _replace_sheet_data(sheet_xml: str, sheet_data: str, last_ref: str) -> str:
    sd = re.search(r"<sheetData\s*/>|<sheetData\b[^>]*>.*?</sheetData>", sheet_xml, re.DOTALL)
    sheet_xml = sheet_xml[: sd.start()] + sheet_data + sheet_xml[sd.end():]
    sheet_xml = re.sub(r'<dimension ref="[^"]*"\s*/>', f'<dimension ref="A1:{last_ref}"/>', sheet_xml, count=1)
    for tag in ("mergeCells", "conditionalFormatting", "dataValidations", "hyperlinks"):
        sheet_xml = re.sub(rf"<{tag}\b.*?</{tag}>", "", sheet_xml, flags=re.DOTALL)
    return sheet_xml


def relayout_tag_letters(master_path: str, old_columns: list[str], new_columns: list[str]) -> tuple[int, dict[str, str]]:
    """After Conso_Data gets a new column order (columns added in the payroll file), rewrite the
    Coloums registry letters and every Sheet1 Col tag so each tag still points at the same
    column NAME. Returns (number of Sheet1 cells changed, {old letter: new letter} that moved)."""
    new_pos = {name: i for i, name in enumerate(new_columns)}
    letter_map = {get_column_letter(i + 1): get_column_letter(new_pos[name] + 1)
                  for i, name in enumerate(old_columns) if name in new_pos}
    moved = {k: v for k, v in letter_map.items() if k != v}
    if not moved and len(new_columns) == len(old_columns):
        return 0, {}

    with open(master_path, "rb") as f:
        original = f.read()
    zin = zipfile.ZipFile(io.BytesIO(original))

    # Coloums: rows 1-2 and the letter list follow the new layout; aliases (AT1.., LVO, LWF1..) are kept
    reg = pd.read_excel(io.BytesIO(original), sheet_name="Coloums", skiprows=4, header=None, engine="openpyxl")
    old_letters = {get_column_letter(i + 1) for i in range(len(old_columns))}
    aliases = []
    for code, name in zip(reg.iloc[:, 0], reg.iloc[:, 1] if reg.shape[1] > 1 else [None] * len(reg)):
        if pd.isna(code) or str(code).strip() in old_letters:
            continue
        aliases.append((str(code).strip(), "" if pd.isna(name) else name))

    def tcell(ref, v):
        if v is None or v == "":
            return ""
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return f'<c r="{ref}"><v>{v}</v></c>'
        return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{_xml_escape(str(v))}</t></is></c>'

    rows = ['<row r="1">' + "".join(tcell(f"{get_column_letter(i)}1", get_column_letter(i)) for i in range(1, len(new_columns) + 1)) + "</row>",
            '<row r="2">' + "".join(tcell(f"{get_column_letter(i)}2", n) for i, n in enumerate(new_columns, 1)) + "</row>",
            '<row r="4">' + tcell("A4", "Column") + tcell("B4", "Field_of_Information") + "</row>"]
    r = 5
    for i, name in enumerate(new_columns, 1):
        rows.append(f'<row r="{r}">' + tcell(f"A{r}", get_column_letter(i)) + tcell(f"B{r}", name) + "</row>"); r += 1
    for code, name in aliases:
        rows.append(f'<row r="{r}">' + tcell(f"A{r}", code) + tcell(f"B{r}", name) + "</row>"); r += 1
    col_path = _sheet_xml_path(zin, "Coloums")
    col_xml = _replace_sheet_data(zin.read(col_path).decode("utf-8"), "<sheetData>" + "".join(rows) + "</sheetData>",
                                  f"{get_column_letter(max(len(new_columns), 2))}{r - 1}")

    # Sheet1: every rule cell from column C on
    rules = pd.read_excel(io.BytesIO(original), sheet_name="Sheet1", header=None, engine="openpyxl")
    s1_path = _sheet_xml_path(zin, "Sheet1")
    s1_xml = zin.read(s1_path).decode("utf-8")
    changed = 0
    for i in range(rules.shape[0]):
        cells = {}
        for j in range(2, rules.shape[1]):
            v = rules.iat[i, j]
            nv = remap_rule_letters(v, letter_map)
            if isinstance(v, str) and nv != v:
                cells[j + 1] = nv
        if cells:
            s1_xml = _patch_sheet_xml(s1_xml, i + 1, cells)
            changed += len(cells)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == col_path:
                data = col_xml.encode("utf-8")
            elif item.filename == s1_path:
                data = s1_xml.encode("utf-8")
            else:
                data = zin.read(item.filename)
            zout.writestr(item, data)
    new_bytes = out.getvalue()
    load_workbook(io.BytesIO(new_bytes), read_only=True)  # must still open
    tmp_path = f"{master_path}.tmp"
    with open(tmp_path, "wb") as f:
        f.write(new_bytes)
    os.replace(tmp_path, master_path)
    return changed, moved


# ---------------------------------------------------------------------------
# Notice register (OneDrive Excel file, replaces the old Google Apps Script page)
#   <archive_folder>/Notices/Notice_Register.xlsx - sheet "Notices" (one row per notice) and sheet "Replies"
#   (one row per reply sent, any number per notice); attachments in Notices/Attachments/<Notice ID>/ and the
#   reply documents in Notices/Attachments/<Notice ID>/Replies/.
# ---------------------------------------------------------------------------
NOTICE_COLUMNS = ["Notice ID", "Date Received", "State", "Outlet", "Authority", "Notice Ref No", "Subject",
                  "Due Date", "Status", "Closed On", "Remarks", "Attachment", "Closure Attachment", "Logged By", "Last Updated"]
REPLY_COLUMNS = ["Notice ID", "Reply Date", "Reply Ref No", "Summary", "Attachment", "Logged By", "Logged At"]
NOTICE_STATUSES = ["Open", "In Progress", "Closed"]
NOTICE_LOCAL_PATH = "data/Notice_Register.xlsx"
NOTICE_FILE_TYPES = ["pdf", "png", "jpg", "jpeg", "xlsx", "docx"]


def _notice_register_path() -> str:
    return f"{graph_archive_root()}/Notices/Notice_Register.xlsx"


def _download_notice_book() -> bytes:
    cfg = _graph_config()
    if cfg:
        resp = requests.get(_graph_path_url(cfg, _notice_register_path(), "/content"),
                            headers={"Authorization": f"Bearer {_graph_token(cfg)}"}, timeout=60)
        if resp.status_code == 404:
            return b""
        resp.raise_for_status()
        return resp.content
    if Path(NOTICE_LOCAL_PATH).exists():
        return Path(NOTICE_LOCAL_PATH).read_bytes()
    return b""


def _tidy_sheet(df: pd.DataFrame | None, columns: list[str], date_cols: tuple[str, ...]) -> pd.DataFrame:
    df = pd.DataFrame(columns=columns) if df is None else df.copy()
    for col in columns:
        if col not in df.columns:
            df[col] = None
    for col in date_cols:
        df[col] = [v.date() if pd.notna(v) else None for v in pd.to_datetime(df[col], errors="coerce", dayfirst=True)]
    df = df[columns + [c for c in df.columns if c not in columns]].astype(object)
    return df.where(pd.notna(df), None)


def load_notice_book() -> tuple[pd.DataFrame, pd.DataFrame]:
    """(notices, replies) from Notice_Register.xlsx. A register made before the reply log simply has no Replies sheet."""
    content = _download_notice_book()
    if not content:
        return (_tidy_sheet(None, NOTICE_COLUMNS, ("Date Received", "Due Date", "Closed On")),
                _tidy_sheet(None, REPLY_COLUMNS, ("Reply Date",)))
    sheets = pd.read_excel(io.BytesIO(_require_xlsx(content, "The notice register")), sheet_name=None, engine="openpyxl")
    notices = sheets.get("Notices")
    if notices is None:   # an older file: the notices are on its first sheet
        notices = next(iter(sheets.values()))
    return (_tidy_sheet(notices, NOTICE_COLUMNS, ("Date Received", "Due Date", "Closed On")),
            _tidy_sheet(sheets.get("Replies"), REPLY_COLUMNS, ("Reply Date",)))


def load_notice_register() -> pd.DataFrame:
    return load_notice_book()[0]


def _write_sheet(writer, name: str, df: pd.DataFrame, date_cols: tuple[str, ...]) -> None:
    df.to_excel(writer, sheet_name=name, index=False)
    ws = writer.sheets[name]
    for i, col in enumerate(df.columns, start=1):
        ws.column_dimensions[get_column_letter(i)].width = 14 if col in date_cols or col == "Status" else 24
        if col in date_cols:
            for r in range(2, len(df) + 2):
                ws.cell(r, i).number_format = DATE_DISPLAY_FORMAT
    ws.freeze_panes = "A2"


def save_notice_book(notices: pd.DataFrame, replies: pd.DataFrame) -> tuple[bool, str]:
    """Writes both sheets back (the whole file, as before)."""
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        _write_sheet(writer, "Notices", notices, ("Date Received", "Due Date", "Closed On"))
        _write_sheet(writer, "Replies", replies, ("Reply Date",))
    data = out.getvalue()
    if _graph_config():
        return graph_upload_file(_notice_register_path(), data)
    os.makedirs(os.path.dirname(NOTICE_LOCAL_PATH), exist_ok=True)
    Path(NOTICE_LOCAL_PATH).write_bytes(data)
    return True, NOTICE_LOCAL_PATH


def _next_notice_id(df: pd.DataFrame) -> str:
    used = df["Notice ID"].dropna().astype(str).tolist()
    if _graph_config():   # also the attachment folders of deleted notices, so their files never join a new notice
        try:
            used += _graph_children_raw(_graph_config(), _graph_token(_graph_config()),
                                        f"{graph_archive_root()}/Notices/Attachments")[0]
        except Exception:
            pass
    nums = [int(m.group(1)) for v in used for m in [re.fullmatch(r"N-(\d+)", v.strip())] if m]
    return f"N-{(max(nums) + 1) if nums else 1:04d}"


def _upload_notice_file(notice_id: str, upload, sub_folder: str = "", prefix: str = "") -> tuple[bool, str]:
    """Puts an uploaded file under Notices/Attachments/<Notice ID>/[sub_folder/] and returns (ok, OneDrive link or error)."""
    if not _graph_config():
        return False, "OneDrive (Microsoft Graph) is not set up, so files cannot be kept"
    folder = f"{graph_archive_root()}/Notices/Attachments/{notice_id}" + (f"/{sub_folder}" if sub_folder else "")
    return graph_upload_file(f"{folder}/{prefix}{upload.name}", upload.getvalue(), keep_both=True)


def _links(value) -> list[str]:
    """The links in an Attachment cell: one per line (31 Dec 2026: a notice can carry several files)."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return []
    return [x.strip() for x in str(value).splitlines() if x.strip()]


def _upload_notice_files(notice_id: str, uploads, sub_folder: str = "") -> tuple[list[str], list[str]]:
    """Uploads every file; returns (links, error messages)."""
    links, errors = [], []
    for up in uploads or []:
        ok, res = _upload_notice_file(notice_id, up, sub_folder)
        (links if ok else errors).append(res if ok else f"{up.name}: {res}")
    return links, errors


NOTICE_FILE_KINDS = (("", "Notice file"), ("Closure", "Closure notice file"), ("Replies", "Reply document"))


@st.cache_data(ttl=300, show_spinner=False)
def notice_files(notice_id: str) -> list[dict]:
    """Every file kept in OneDrive for a notice: Attachments/<ID>/ (the notice), /Closure and /Replies."""
    cfg = _graph_config()
    if not cfg:
        return []
    token = _graph_token(cfg)
    base = f"{graph_archive_root()}/Notices/Attachments/{notice_id}"
    out = []
    for sub, kind in NOTICE_FILE_KINDS:
        _, files = _graph_children_raw(cfg, token, f"{base}/{sub}" if sub else base)
        out += [{**f, "kind": kind, "sub": sub} for f in files]
    return out


def notice_files_zip(files: list[dict]) -> bytes:
    """One zip of the notice's files, in folders Notice / Closure / Replies."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in files:
            resp = requests.get(f["download_url"], timeout=120)
            resp.raise_for_status()
            zf.writestr(f"{f['sub'] or 'Notice'}/{f['name']}", resp.content)
    return buf.getvalue()


def _reply_summary(notices: pd.DataFrame, replies: pd.DataFrame) -> pd.DataFrame:
    """Adds 'Replies' (how many) and 'Last Reply' (latest reply date) to each notice, for the list."""
    out = notices.copy()
    if replies.empty:
        out["Replies"], out["Last Reply"] = 0, None
        return out
    ids = replies["Notice ID"].astype(str)
    counts = ids.value_counts()
    last = pd.to_datetime(replies["Reply Date"], errors="coerce").groupby(ids).max()
    key = out["Notice ID"].astype(str)
    out["Replies"] = key.map(counts).fillna(0).astype(int)
    out["Last Reply"] = [v.date() if pd.notna(v) else None for v in key.map(last)]
    return out


def render_notice_register(df_units: pd.DataFrame) -> None:
    st.markdown("### Notice Register")
    st.caption(f"Notices from labour / shops & establishment authorities and the replies sent, saved in OneDrive `{_notice_register_path()}`.")
    try:
        notices, replies = load_notice_book()
    except Exception as exc:
        st.error(f"Could not read the notice register: {exc}")
        return
    if st.session_state.get("notice_saved_note"):
        st.success(st.session_state.pop("notice_saved_note"))
    if st.session_state.get("notice_saved_warn"):
        st.warning(st.session_state.pop("notice_saved_warn"))

    state_col = next((c for c in ["State", "STATE", "State/Region", "Region"] if c in df_units.columns), None)
    units = df_units[["Unit"] + ([state_col] if state_col else [])].dropna(subset=["Unit"]).drop_duplicates()
    states = sorted({str(v).strip() for v in units[state_col].dropna()}) if state_col else []

    today = datetime.now().date()
    open_mask = notices["Status"].astype(str).ne("Closed")
    due = pd.to_datetime(notices["Due Date"], errors="coerce")
    overdue = open_mask & due.notna() & (due < pd.Timestamp(today))
    closed = pd.to_datetime(notices["Closed On"], errors="coerce")
    replied_ids = set(replies["Notice ID"].dropna().astype(str))
    no_reply = open_mask & ~notices["Notice ID"].astype(str).isin(replied_ids)
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Open notices", int(open_mask.sum()))
    k2.metric("Overdue", int(overdue.sum()))
    k3.metric("Open, no reply yet", int(no_reply.sum()))
    k4.metric("Closed this month", int(((closed.dt.month == today.month) & (closed.dt.year == today.year)).sum()))
    k5.metric("Total logged", len(notices))

    with st.expander("➕ Log a new notice", expanded=notices.empty):
        c1, c2 = st.columns(2)
        with c1:
            n_state = st.selectbox("State", states or ["-"], key="nt_state")
            outlets = sorted(units.loc[units[state_col].astype(str).str.strip() == n_state, "Unit"].astype(str).unique()) if state_col else sorted(units["Unit"].astype(str).unique())
            n_outlet = st.selectbox("Outlet", outlets or ["-"], key="nt_outlet")
            n_received = st.date_input("Date received", value=today, format="DD/MM/YYYY", key="nt_received")
            n_due = st.date_input("Reply / compliance due by", value=None, format="DD/MM/YYYY", key="nt_due")
        with c2:
            n_authority = st.text_input("Issuing authority (e.g. Labour Inspector, Circle 16)", key="nt_authority")
            n_ref = st.text_input("Notice reference no.", key="nt_ref")
            n_subject = st.text_area("Subject / what the notice asks for", key="nt_subject", height=90)
            n_by = st.text_input("Logged by", key="nt_by")
        n_files = st.file_uploader("Attach the notice - one or more files (PDF / image, optional)", type=NOTICE_FILE_TYPES,
                                   accept_multiple_files=True, key="nt_file")
        if st.button("Save notice", type="primary", key="nt_save"):
            if not n_subject.strip() and not n_ref.strip():
                st.error("Enter at least the notice reference or the subject.")
            else:
                fresh, fresh_replies = load_notice_book()
                notice_id = _next_notice_id(fresh)
                link, warn = "", ""
                if n_files and not _graph_config():
                    warn = "OneDrive is not set up, so the attached files were not kept."
                elif n_files:
                    links, errors = _upload_notice_files(notice_id, n_files)
                    link = "\n".join(dict.fromkeys(links))
                    if errors:
                        warn = "The notice is saved, but these files did not upload: " + "; ".join(errors)
                row = {"Notice ID": notice_id, "Date Received": n_received, "State": n_state, "Outlet": n_outlet,
                       "Authority": n_authority.strip(), "Notice Ref No": n_ref.strip(), "Subject": n_subject.strip(),
                       "Due Date": n_due, "Status": "Open", "Closed On": None, "Remarks": "", "Attachment": link,
                       "Closure Attachment": "", "Logged By": n_by.strip(), "Last Updated": datetime.now().strftime("%d/%m/%Y %H:%M")}
                ok, msg = save_notice_book(pd.concat([fresh, pd.DataFrame([row])], ignore_index=True), fresh_replies)
                if ok:
                    st.session_state["notice_saved_note"] = f"✅ Notice {notice_id} saved."
                    if warn:
                        st.session_state["notice_saved_warn"] = warn
                    notice_files.clear()
                    st.rerun()
                st.error(f"❌ Could not save the notice register: {msg}")

    if notices.empty:
        st.info("No notices logged yet.")
        return

    f1, f2, f3 = st.columns(3)
    with f1:
        flt_state = st.selectbox("Filter: State", ["All"] + sorted(notices["State"].dropna().astype(str).unique()), key="nt_f_state")
    view = notices if flt_state == "All" else notices[notices["State"].astype(str) == flt_state]
    with f2:
        flt_outlet = st.selectbox("Filter: Outlet", ["All"] + sorted(view["Outlet"].dropna().astype(str).unique()), key="nt_f_outlet")
    if flt_outlet != "All":
        view = view[view["Outlet"].astype(str) == flt_outlet]
    with f3:
        # 31 Dec 2026 (user): every notice shows when the page opens - no default "Not closed" filter
        flt_status = st.selectbox("Filter: Status", ["All", "Not closed"] + NOTICE_STATUSES, key="nt_f_status")
    if flt_status == "Not closed":
        view = view[view["Status"].astype(str) != "Closed"]
    elif flt_status != "All":
        view = view[view["Status"].astype(str) == flt_status]
    view = _reply_summary(view, replies)
    view_due = pd.to_datetime(view["Due Date"], errors="coerce")
    view.insert(1, "Overdue", (view["Status"].astype(str) != "Closed") & view_due.notna() & (view_due < pd.Timestamp(today)))
    front = ["Notice ID", "Status", "Overdue", "Date Received", "State", "Outlet", "Authority", "Notice Ref No", "Subject",
             "Due Date", "Replies", "Last Reply"]
    view = view[front + [c for c in view.columns if c not in front]].reset_index(drop=True)
    n_files = view["Attachment"].map(lambda v: len(_links(v))) + view["Closure Attachment"].map(lambda v: len(_links(v)))
    view["Attachment"] = view["Attachment"].map(lambda v: (_links(v) or [None])[0])
    view["Closure Attachment"] = view["Closure Attachment"].map(lambda v: (_links(v) or [None])[0])
    view.insert(view.columns.get_loc("Attachment"), "Files", n_files + view["Replies"].astype(int))

    counts = view["Status"].astype(str).value_counts()
    st.markdown(
        f"<div class='nt-sum'>Showing <b>{len(view)}</b> of <b>{len(notices)}</b> notices"
        + "".join(f"<span class='nt-pill nt-{s.lower().replace(' ', '-')}'>{s}: {int(counts.get(s, 0))}</span>" for s in NOTICE_STATUSES)
        + (f"<span class='nt-pill nt-overdue'>Overdue: {int(view['Overdue'].sum())}</span>" if view["Overdue"].any() else "")
        + "</div>", unsafe_allow_html=True)

    STATUS_LOOK = {"Open": "background-color:#fde2e1;color:#a61b1b;font-weight:700",
                   "In Progress": "background-color:#fff1cc;color:#8a5a00;font-weight:700",
                   "Closed": "background-color:#dcf3e3;color:#17643a;font-weight:700"}

    def _row_look(row):
        tint = "background-color:#fff6f5" if row["Overdue"] else ""
        return [STATUS_LOOK.get(str(row["Status"]), "") if c == "Status" else tint for c in row.index]

    styled = view.style.apply(_row_look, axis=1)
    st.dataframe(
        styled, hide_index=True, use_container_width=True,
        height=min(38 + 35 * max(len(view), 1), 640),
        column_config={
            "Notice ID": st.column_config.TextColumn("Notice ID", width=90, pinned=True),
            "Status": st.column_config.TextColumn("Status", width=110, pinned=True),
            "Overdue": st.column_config.CheckboxColumn("Overdue", width=80),
            "Date Received": st.column_config.DateColumn("Received", format="DD/MM/YYYY", width=105),
            "State": st.column_config.TextColumn(width=130),
            "Outlet": st.column_config.TextColumn(width=200),
            "Authority": st.column_config.TextColumn(width=240),
            "Notice Ref No": st.column_config.TextColumn(width=180),
            "Subject": st.column_config.TextColumn(width=320),
            "Due Date": st.column_config.DateColumn(format="DD/MM/YYYY", width=105),
            "Replies": st.column_config.NumberColumn(width=75),
            "Last Reply": st.column_config.DateColumn(format="DD/MM/YYYY", width=105),
            "Closed On": st.column_config.DateColumn(format="DD/MM/YYYY", width=105),
            "Remarks": st.column_config.TextColumn(width=320),
            "Files": st.column_config.NumberColumn("Files", width=70, help="All files of the notice (notice, closure, replies) - see 📎 Files of a notice"),
            "Attachment": st.column_config.LinkColumn("Open notice file", display_text="Open", width=140),
            "Closure Attachment": st.column_config.LinkColumn("Closure Notice file", display_text="Open", width=150),
            "Logged By": st.column_config.TextColumn(width=150),
            "Last Updated": st.column_config.TextColumn(width=140),
        },
    )
    st.caption("Scroll the table sideways to see every column; hover a cell to read long text. Notice ID and Status stay pinned on the left. "
               "A notice with several files opens its first one here - all of them are in 📎 Files of a notice.")

    ids = notices["Notice ID"].dropna().astype(str).tolist()
    label = lambda i: f"{i} · " + " | ".join(
        str(v) for v in notices.loc[notices["Notice ID"].astype(str) == i, ["Outlet", "Notice Ref No", "Status"]].iloc[0].tolist())

    # ---- files (31 Dec 2026): every file of a notice, each to open, and all of them in one zip
    with st.expander("📎 Files of a notice - view & download all", expanded=False):
        f_pick = st.selectbox("Notice", ids, format_func=label, key="nt_f_pick")
        if not _graph_config():
            st.info("OneDrive is not set up here, so the files cannot be listed.")
        else:
            try:
                files = notice_files(f_pick)
                if st.button("🔄 Refresh the list", key=f"nt_f_refresh_{f_pick}"):
                    notice_files.clear()
                    files = notice_files(f_pick)
            except Exception as exc:
                files = None
                st.error(f"Could not read the notice's files from OneDrive: {exc}")
            if files == []:
                st.info("No files uploaded for this notice yet.")
            elif files:
                st.dataframe(
                    pd.DataFrame([{"Type": f["kind"], "File": f["name"], "Size (KB)": f["size_kb"], "Uploaded": f["modified"],
                                   "Open": f["web_url"]} for f in files]),
                    hide_index=True, use_container_width=True,
                    column_config={"File": st.column_config.TextColumn(width=360),
                                   "Open": st.column_config.LinkColumn("Open", display_text="Open", width=80)})
                zkey = f"nt_zip_{f_pick}_" + "|".join(f"{f['sub']}/{f['name']}/{f['modified']}" for f in files)
                if st.button(f"Prepare all {len(files)} files as one zip", key=f"nt_zip_btn_{f_pick}"):
                    with st.spinner("Collecting the files from OneDrive..."):
                        try:
                            st.session_state[zkey] = notice_files_zip(files)
                        except Exception as exc:
                            st.error(f"Could not collect the files: {exc}")
                if st.session_state.get(zkey):
                    st.download_button(f"⬇️ Download all files of {f_pick} (zip)", st.session_state[zkey],
                                       file_name=f"{f_pick} files.zip", mime="application/zip", type="primary",
                                       key=f"nt_zip_dl_{f_pick}")

    # ---- replies: log the reply sent for a notice, with its date and the reply document
    with st.expander("↩️ Replies to a notice - log a reply", expanded=False):
        r_pick = st.selectbox("Notice", ids, format_func=label, key="nt_r_pick")
        cur = notices[notices["Notice ID"].astype(str) == r_pick].iloc[0]
        st.caption(f"Received {cur['Date Received'].strftime('%d/%m/%Y') if cur['Date Received'] else '-'}"
                   f" · from {cur['Authority'] or '-'} · due {cur['Due Date'].strftime('%d/%m/%Y') if cur['Due Date'] else '-'}"
                   f" · {cur['Subject'] or ''}")
        these = replies[replies["Notice ID"].astype(str) == r_pick].sort_values("Reply Date", na_position="first")
        if these.empty:
            st.info("No reply logged for this notice yet.")
        else:
            st.dataframe(
                these.drop(columns=["Notice ID"]), hide_index=True, use_container_width=True,
                column_config={"Reply Date": st.column_config.DateColumn(format="DD/MM/YYYY"),
                               "Attachment": st.column_config.LinkColumn("Reply document", display_text="Open")},
            )
        st.markdown("**Log a reply sent**")
        r1, r2 = st.columns(2)
        with r1:
            r_date = st.date_input("Reply date", value=today, format="DD/MM/YYYY", key=f"nt_r_date_{r_pick}")
            r_ref = st.text_input("Reply reference / letter no. (optional)", key=f"nt_r_ref_{r_pick}")
        with r2:
            r_summary = st.text_area("What the reply says / documents sent", height=90, key=f"nt_r_sum_{r_pick}")
            r_by = st.text_input("Logged by", key=f"nt_r_by_{r_pick}")
        r_file = st.file_uploader("Attach the reply document", type=NOTICE_FILE_TYPES, key=f"nt_r_file_{r_pick}")
        if st.button("Save reply", type="primary", key=f"nt_r_save_{r_pick}"):
            if r_file is None:
                st.error("Attach the reply document.")
            elif r_date and cur["Date Received"] and r_date < cur["Date Received"]:
                st.error("The reply date is before the date the notice was received.")
            else:
                ok, link = _upload_notice_file(r_pick, r_file, "Replies", f"{r_date:%Y-%m-%d} ")
                if not ok:
                    st.error(f"❌ The reply was not saved - the document could not be uploaded: {link}")
                else:
                    fresh, fresh_replies = load_notice_book()
                    idx = fresh.index[fresh["Notice ID"].astype(str) == r_pick]
                    if len(idx) == 0:
                        st.error("That notice is no longer in the register (someone may have removed it).")
                    else:
                        now = datetime.now().strftime("%d/%m/%Y %H:%M")
                        reply = {"Notice ID": r_pick, "Reply Date": r_date, "Reply Ref No": r_ref.strip(), "Summary": r_summary.strip(),
                                 "Attachment": link, "Logged By": r_by.strip(), "Logged At": now}
                        i = idx[0]
                        if str(fresh.at[i, "Status"]) == "Open":   # a reply has gone out: the notice is being handled
                            fresh.at[i, "Status"] = "In Progress"
                        fresh.at[i, "Last Updated"] = now
                        ok, msg = save_notice_book(fresh, pd.concat([fresh_replies, pd.DataFrame([reply])], ignore_index=True))
                        if ok:
                            st.session_state["notice_saved_note"] = f"✅ Reply of {r_date:%d/%m/%Y} logged for notice {r_pick}."
                            notice_files.clear()
                            st.rerun()
                        st.error(f"❌ Could not save the notice register: {msg}")

    with st.expander("✏️ Update a notice"):
        pick = st.selectbox("Notice", ids, format_func=label, key="nt_pick")
        cur = notices[notices["Notice ID"].astype(str) == pick].iloc[0]
        u1, u2 = st.columns(2)
        with u1:
            u_status = st.selectbox("Status", NOTICE_STATUSES, index=NOTICE_STATUSES.index(cur["Status"]) if cur["Status"] in NOTICE_STATUSES else 0, key=f"nt_u_status_{pick}")
            u_closed = st.date_input("Closed on", value=cur["Closed On"] if pd.notna(cur["Closed On"]) else (today if u_status == "Closed" else None),
                                     format="DD/MM/YYYY", key=f"nt_u_closed_{pick}")
        with u2:
            u_due = st.date_input("Due by", value=cur["Due Date"] if pd.notna(cur["Due Date"]) else None, format="DD/MM/YYYY", key=f"nt_u_due_{pick}")
            u_remarks = st.text_area("Remarks / action taken", value="" if pd.isna(cur["Remarks"]) else str(cur["Remarks"]), key=f"nt_u_rem_{pick}")
        uf1, uf2 = st.columns(2)
        u_more = uf1.file_uploader("Add more notice files (optional)", type=NOTICE_FILE_TYPES, accept_multiple_files=True,
                                   key=f"nt_u_more_{pick}")
        u_files = uf2.file_uploader("Closure notice files (optional - replies go under 'Replies to a notice')",
                                    type=NOTICE_FILE_TYPES, accept_multiple_files=True, key=f"nt_u_file_{pick}")
        b1, b2 = st.columns([1, 1])
        if b1.button("Save changes", type="primary", key=f"nt_u_save_{pick}"):
            fresh, fresh_replies = load_notice_book()
            idx = fresh.index[fresh["Notice ID"].astype(str) == pick]
            if len(idx) == 0:
                st.error("That notice is no longer in the register (someone may have removed it).")
            else:
                i = idx[0]
                fresh.at[i, "Status"] = u_status
                fresh.at[i, "Closed On"] = (u_closed or today) if u_status == "Closed" else None
                fresh.at[i, "Due Date"] = u_due
                fresh.at[i, "Remarks"] = u_remarks.strip()
                fresh.at[i, "Last Updated"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                warn = ""
                if (u_more or u_files) and not _graph_config():
                    warn = "OneDrive is not set up, so the attached files were not kept."
                elif u_more or u_files:   # added to the files already there (31 Dec 2026)
                    errors = []
                    for col, ups, sub in (("Attachment", u_more, ""), ("Closure Attachment", u_files, "Closure")):
                        links, errs = _upload_notice_files(pick, ups, sub)
                        errors += errs
                        if links:
                            fresh.at[i, col] = "\n".join(dict.fromkeys(_links(fresh.at[i, col]) + links))
                    if errors:
                        warn = "The notice is updated, but these files did not upload: " + "; ".join(errors)
                ok, msg = save_notice_book(fresh, fresh_replies)
                if ok:
                    st.session_state["notice_saved_note"] = f"✅ Notice {pick} updated ({u_status})."
                    if warn:
                        st.session_state["notice_saved_warn"] = warn
                    notice_files.clear()
                    st.rerun()
                st.error(f"❌ Could not save the notice register: {msg}")
        if b2.button("Delete this notice", key=f"nt_u_del_{pick}"):
            st.session_state[f"nt_confirm_del_{pick}"] = True
        if st.session_state.get(f"nt_confirm_del_{pick}"):
            st.warning(f"Delete notice {pick} and its logged replies from the register? This cannot be undone from the app.")
            if st.button("Yes, delete it", key=f"nt_u_del_yes_{pick}"):
                fresh, fresh_replies = load_notice_book()
                ok, msg = save_notice_book(fresh[fresh["Notice ID"].astype(str) != pick],
                                           fresh_replies[fresh_replies["Notice ID"].astype(str) != pick])
                st.session_state.pop(f"nt_confirm_del_{pick}", None)
                if ok:
                    st.session_state["notice_saved_note"] = f"🗑️ Notice {pick} deleted."
                    st.rerun()
                st.error(f"❌ Could not save the notice register: {msg}")


st.set_page_config(page_title="HR Compliance Engine", layout="wide")


def check_password() -> bool:
    if st.session_state.get("authenticated", False):
        return True

    st.title("🔒 HR Compliance Portal - Secure Login")
    st.caption("Please enter your organization access code to open the dashboard.")
    password_input = st.text_input("Access Code", type="password", key="login_code")
    if st.button("Log In", type="primary"):
        correct_code = st.secrets.get("app_security", {}).get("access_code", "HungerPangs2026")
        if password_input == correct_code:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("❌ Incorrect Access Code. Please contact HR IT.")

    return False


if not check_password():
    st.stop()

st.markdown(custom_css, unsafe_allow_html=True)

if "forms_generated" not in st.session_state:
    st.session_state.forms_generated = False

if "generated_forms" not in st.session_state:
    st.session_state.generated_forms = {}

_logo_uri = load_logo_data_uri()
_logo_html = (f'<img src="{_logo_uri}" style="max-height: 120px; width: auto; object-fit: contain; margin-bottom: 12px; '
              'filter: drop-shadow(0 4px 6px rgba(0,0,0,0.1));">' if _logo_uri else "")
header_html = """
<div style="display: flex; flex-direction: column; align-items: center; justify-content: center; margin-bottom: 1.5rem;">
    """ + _logo_html + """
    <h1 style="color: #1d4ed8; font-family: 'Inter', sans-serif; font-weight: 800; font-size: 2.1rem; margin: 0; padding: 0; text-align: center;">
        HR Statutory Compliance Engine
    </h1>
</div>
"""
st.markdown(header_html, unsafe_allow_html=True)

# Load a cached/simple master view for uploader validation
try:
    df_master = get_active_master_data()
except Exception as e:
    st.error(f"❌ Failed to fetch or read Master Data from OneDrive: {e}")
    if st.button("🔄 Retry Connection to OneDrive"):
        if os.path.exists(MASTER_FILE_PATH):
            os.remove(MASTER_FILE_PATH)
        _GRAPH_TOKEN_CACHE.clear()
        st.cache_data.clear()
        st.rerun()
    st.stop()

# Sidebar: Update Master Data
st.sidebar.subheader("📥 Update Master Data")

if st.sidebar.button("🔄 Sync Live Mapping Rules", type="secondary"):
    with st.spinner("Fetching latest rules from OneDrive..."):
        try:
            content = download_master_bytes(ONEDRIVE_MASTER_URL)
            fresh_bytes = io.BytesIO(content)
            
            df_sheet1 = pd.read_excel(fresh_bytes, sheet_name="Sheet1", header=None, engine="openpyxl")
            df_coloums = pd.read_excel(fresh_bytes, sheet_name="Coloums", header=None, engine="openpyxl")
            
            local_wb = load_workbook(MASTER_FILE_PATH)
            
            if "Sheet1" in local_wb.sheetnames:
                del local_wb["Sheet1"]
            ws1 = local_wb.create_sheet("Sheet1")
            for r_idx, row in enumerate(df_sheet1.itertuples(index=False, name=None), 1):
                for c_idx, val in enumerate(row, 1):
                    ws1.cell(row=r_idx, column=c_idx, value=val if pd.notna(val) else None)
                    
            if "Coloums" in local_wb.sheetnames:
                del local_wb["Coloums"]
            wsc = local_wb.create_sheet("Coloums")
            for r_idx, row in enumerate(df_coloums.itertuples(index=False, name=None), 1):
                for c_idx, val in enumerate(row, 1):
                    wsc.cell(row=r_idx, column=c_idx, value=val if pd.notna(val) else None)
                    
            local_wb.save(MASTER_FILE_PATH)
            st.cache_data.clear()
            st.sidebar.success("✅ Rules synced perfectly! Run the diagnostic again.")
        except Exception as e:
            st.sidebar.error(f"❌ Sync failed: {e}")

months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
years = [2025, 2026, 2027, 2028, 2029, 2030]

upload_month = st.sidebar.selectbox("Select Data Month", months)
upload_year = st.sidebar.selectbox("Select Data Year", years, index=1)

_legacy_row_count = (
    int(df_master["Month-Year"].isna().sum()) if "Month-Year" in df_master.columns else len(df_master)
)
clear_legacy_rows = False
if _legacy_row_count:
    st.sidebar.warning(
        f"⚠️ {_legacy_row_count} existing rows have no Month-Year (from before monthly tracking was added). "
        "They'll be kept as-is unless cleared below."
    )
    clear_legacy_rows = st.sidebar.checkbox(
        f"Clear these {_legacy_row_count} untracked legacy rows on next upload",
        value=False,
        help="Leave unchecked to keep them untouched alongside every future monthly upload. "
             "Check this once your monthly uploads have caught up to replace them.",
    )

uploaded_file = st.sidebar.file_uploader("Upload Monthly Conso Data (.xlsx)", type=["xlsx"])
if uploaded_file and st.sidebar.button("Validate & Replace Master Data", type="primary"):
    try:
        uploaded_bytes = uploaded_file.getbuffer().tobytes()

        # --- Smart Header Detector ---
        new_conso_df = pd.read_excel(io.BytesIO(uploaded_bytes), sheet_name=0, engine="openpyxl")
        new_conso_df.columns = new_conso_df.columns.astype(str).str.strip()
        missing_cols_normal = set(df_master.columns) - set(new_conso_df.columns)

        if len(missing_cols_normal) > 5:
            new_conso_df_skip1 = pd.read_excel(
                io.BytesIO(uploaded_bytes), sheet_name=0, engine="openpyxl", skiprows=1
            )
            new_conso_df_skip1.columns = new_conso_df_skip1.columns.astype(str).str.strip()
            missing_cols_skip1 = set(df_master.columns) - set(new_conso_df_skip1.columns)

            if len(missing_cols_skip1) < len(missing_cols_normal):
                new_conso_df = new_conso_df_skip1
        # --- End Smart Header Detector ---

        new_conso_df["Year"] = int(upload_year)
        new_conso_df["Month-Year"] = f"{upload_month}-{upload_year}"
        new_conso_df["Month-Year"] = new_conso_df["Month-Year"].astype(str).str.strip()
    except Exception as e:
        st.sidebar.error(f"❌ Unable to read uploaded file: {e}")
        st.stop()

    _derived_cols = {"Year", "Month-Year", "Unit_Display", "Unit_Clean", "State", "Unit_Raw"}
    missing_cols = {c for c in set(df_master.columns) - set(new_conso_df.columns) if c not in _derived_cols}
    if len(missing_cols) > 10:
        st.sidebar.error(f"❌ This does not look like the monthly conso file. Missing columns: {sorted(missing_cols)}")
    else:
        if missing_cols:
            st.sidebar.warning(f"⚠️ Not in this file (kept blank for this month): {', '.join(sorted(missing_cols))}")
        try:
            existing_df = pd.read_excel(MASTER_FILE_PATH, sheet_name="Conso_Data", skiprows=1, engine="openpyxl")
            existing_df.columns = existing_df.columns.astype(str).str.strip()
            if "Month-Year" in existing_df.columns:
                existing_df["Month-Year"] = normalize_month_year(existing_df["Month-Year"])
        except Exception as e:
            st.sidebar.error(f"❌ Failed reading existing master data before append: {e}")
            st.stop()

        code_col = next((c for c in existing_df.columns if "code" in c.lower()), None)
        if code_col and code_col in new_conso_df.columns:
            existing_df[code_col] = existing_df[code_col].astype(str).str.strip()
            new_conso_df[code_col] = new_conso_df[code_col].astype(str).str.strip()

        target_month_year = new_conso_df["Month-Year"].iloc[0] if not new_conso_df.empty else f"{upload_month}-{upload_year}"

        if "Month-Year" in existing_df.columns:
            existing_my = existing_df["Month-Year"].astype(str).str.strip()
            is_legacy = existing_df["Month-Year"].isna() | existing_my.isin({"", "nan", "None"})
            is_target_month = (~is_legacy) & existing_my.eq(str(target_month_year).strip())
        else:
            is_legacy = pd.Series(True, index=existing_df.index)
            is_target_month = pd.Series(False, index=existing_df.index)

        keep_mask = ~is_target_month
        if clear_legacy_rows:
            keep_mask &= ~is_legacy
        existing_minus_month = existing_df[keep_mask]
        months_replaced = int(is_target_month.sum())
        legacy_cleared = int(is_legacy.sum()) if clear_legacy_rows else 0

        combined_df = pd.concat([existing_minus_month, new_conso_df], ignore_index=True, sort=False)
        # column order follows the uploaded file (new columns sit where payroll put them),
        # then columns only older months have, then Year / Month-Year
        upload_order = [c for c in new_conso_df.columns if c not in ("Year", "Month-Year")]
        rest = [c for c in existing_df.columns if c not in upload_order and c not in ("Year", "Month-Year")]
        combined_df = combined_df[upload_order + rest + ["Year", "Month-Year"]]

        try:
            write_conso_data_sheet(MASTER_FILE_PATH, combined_df)
        except Exception as e:
            st.sidebar.error(f"❌ Failed updating Conso_Data sheet in master workbook: {e}")
            st.stop()

        if list(existing_df.columns) != list(combined_df.columns):
            try:
                tags_moved, letters_moved = relayout_tag_letters(MASTER_FILE_PATH, list(existing_df.columns), list(combined_df.columns))
                new_cols = [c for c in combined_df.columns if c not in existing_df.columns]
                if new_cols:
                    st.sidebar.info(f"🆕 New columns added: {', '.join(new_cols)}")
                if letters_moved:
                    st.sidebar.info(f"🔁 Columns moved, so {tags_moved} Sheet1 tags and the Coloums list were updated to the new letters "
                                    f"(e.g. {', '.join(f'{a}→{b}' for a, b in list(letters_moved.items())[:4])}).")
            except Exception as e:
                st.sidebar.error(f"❌ The data was saved, but updating the tag letters failed: {e}")

        with open(MASTER_FILE_PATH, "rb") as f:
            updated_master_bytes = f.read()

        email_success_1, msg_1 = upload_master_to_cloud(updated_master_bytes)

        archive_buffer = BytesIO()
        with pd.ExcelWriter(archive_buffer, engine="openpyxl") as writer:
            new_conso_df.to_excel(writer, sheet_name="Conso_Data", index=False)
        archive_buffer.seek(0)
        backup_filename = f"CONSO_DATA_{upload_month}_{upload_year}.xlsx"
        if _graph_config():
            email_success_2, msg_2 = graph_upload_file(f"{graph_archive_root()}/Conso_Backups/{backup_filename}", archive_buffer.getvalue())
        else:
            email_success_2, msg_2 = email_file_to_outlook(archive_buffer.getvalue(), backup_filename)

        st.cache_data.clear()

        if email_success_1 and email_success_2:
            months_now = combined_df["Month-Year"].nunique() if "Month-Year" in combined_df.columns else 1
            replace_note = f" (replaced {int(months_replaced)} existing rows for this month)" if months_replaced else ""
            legacy_note = f" Cleared {legacy_cleared} untracked legacy rows." if legacy_cleared else ""
            st.sidebar.success(
                f"✅ Appended {target_month_year} ({len(new_conso_df)} employees){replace_note}.{legacy_note} "
                f"Master now holds {months_now} month(s), {len(combined_df)} total rows. Archived as {backup_filename}!"
            )
        else:
            st.sidebar.warning(f"⚠️ Updated locally, but OneDrive sync issue: {msg_1} | {msg_2}")

        st.rerun()

# --- Remove whole months from the master (e.g. old January / March payroll) ---
with st.sidebar.expander("🗑️ Remove months from master data"):
    try:
        _rm_df = pd.read_excel(MASTER_FILE_PATH, sheet_name="Conso_Data", skiprows=1, engine="openpyxl")
        _rm_df.columns = _rm_df.columns.astype(str).str.strip()
        _rm_months = normalize_month_year(_rm_df["Month-Year"]) if "Month-Year" in _rm_df.columns else pd.Series([], dtype=object)
    except Exception as e:
        _rm_df, _rm_months = None, pd.Series([], dtype=object)
        st.error(f"Could not read the master: {e}")
    if _rm_df is not None:
        _counts = _rm_months.fillna("(no month)").astype(str).value_counts()
        _options = sorted(_counts.index.tolist(), key=lambda m: _month_sort_key(m) if m != "(no month)" else (0, 0))
        st.caption("Rows per month: " + ", ".join(f"{m}: {_counts[m]}" for m in _options))
        _to_remove = st.multiselect("Months to delete", _options, key="months_to_remove")
        _confirm = st.checkbox("Yes, permanently delete these months' payroll rows", key="confirm_remove_months")
        if st.button("Delete selected months", disabled=not (_to_remove and _confirm), key="remove_months_btn"):
            _keep = ~_rm_months.fillna("(no month)").astype(str).isin(_to_remove)
            if not _keep.any():
                st.error("That would delete every row. Keep at least one month.")
            else:
                _kept_df = _rm_df[_keep].copy()
                _kept_df["Month-Year"] = _rm_months[_keep]
                try:
                    write_conso_data_sheet(MASTER_FILE_PATH, _kept_df)
                    with open(MASTER_FILE_PATH, "rb") as f:
                        _ok, _msg = upload_master_to_cloud(f.read())
                except Exception as e:
                    st.error(f"❌ Could not update the master: {e}")
                    st.stop()
                st.cache_data.clear()
                st.session_state["months_removed_note"] = (
                    f"✅ Deleted {int((~_keep).sum())} rows ({', '.join(_to_remove)}). {len(_kept_df)} rows left."
                    + ("" if _ok else f" ⚠️ OneDrive sync issue: {_msg}")
                )
                st.rerun()
    if st.session_state.get("months_removed_note"):
        st.success(st.session_state.pop("months_removed_note"))

[df_conso, df_units, df_mapping_rules, df_col_ref, df_emp_master, df_leave_register, df_attendance_register] = load_master_data()
merged_df = build_merged_view()
filtered_df = merged_df.copy()

if "generated_zip" not in st.session_state:
    st.session_state.generated_zip = None

if "last_generated_files" not in st.session_state:
    st.session_state.last_generated_files = []


def reset_forms():
    st.session_state.forms_generated = False
    st.session_state.generated_forms = {}
    st.session_state.generated_zip = None
    st.session_state.last_generated_files = []


def save_form_to_archive(
    form_bytes: BytesIO,
    selected_state: str,
    selected_unit: str,
    selected_month: str,
    selected_year: int,
    form_name: str,
) -> tuple[Path, Path]:
    active_month = (selected_month.split("-")[0] if selected_month != "All" else "July")
    active_month_year = f"{active_month}-{selected_year}"

    target_static_dir = STATIC_ARCHIVE_DIR / str(selected_state) / str(selected_unit) / active_month_year
    target_static_dir.mkdir(parents=True, exist_ok=True)
    static_file_path = target_static_dir / f"{selected_state}_{selected_unit}_{form_name}_{active_month_year}.xlsx"
    with open(static_file_path, "wb") as f:
        f.write(form_bytes.getvalue())

    if _graph_config():
        ok, info = graph_upload_file(
            archive_rel_path(selected_state, selected_unit, active_month_year, static_file_path.name), form_bytes.getvalue()
        )
        st.session_state.setdefault("onedrive_links", {})[form_name] = info if ok else ""
        if not ok:
            st.session_state.setdefault("onedrive_errors", {})[form_name] = info

    if ONEDRIVE_ARCHIVE_DIR:
        target_od_dir = ONEDRIVE_ARCHIVE_DIR / str(selected_state) / str(selected_unit) / active_month_year
        target_od_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(static_file_path, target_od_dir / static_file_path.name)
        return static_file_path, target_od_dir

    return static_file_path, target_static_dir


def compile_statutory_forms(
    form_names: list[str],
    filtered_df: pd.DataFrame,
    selected_state: str,
    selected_unit: str,
    selected_month: str,
    selected_year: int,
) -> tuple[dict[str, bytes], list[str], Path | None]:
    generated: dict[str, bytes] = {}
    errors: list[str] = []
    state_urls = get_state_templates(selected_state)
    archive_target_dir: Path | None = None
    if not state_urls:
        errors.append(f"No templates found in OneDrive {graph_templates_root()}/{selected_state}")
        return generated, errors, archive_target_dir

    active_month = (selected_month.split("-")[0] if selected_month not in {"All", "", None} else "July")

    for form_name in form_names:
        if form_name not in state_urls:
            errors.append(form_name)
            continue
        try:
            template_bytes = io.BytesIO(load_template_bytes(state_urls[form_name]))
            form_bytes = generate_dynamic_form(
                filtered_df,
                template_bytes,
                active_month,
                int(selected_year),
                form_name=form_name,
                selected_state=selected_state,
                df_mapping_rules=df_mapping_rules,
                df_col_ref=df_col_ref,
                df_units=df_units,
                selected_unit=selected_unit,
            )

            with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as temp_file:
                temp_file.write(form_bytes.getvalue())
                temp_path = temp_file.name

            known_codes = {
                str(c).strip()
                for c in filtered_df.get("Code", pd.Series(dtype=str)).tolist()
                if str(c).strip()
            }
            qa_errors = verify_generated_form(temp_path, form_name, known_codes=known_codes, selected_state=selected_state)
            os.remove(temp_path)
            if qa_errors:
                errors.append(f"{form_name} QA Warning: {', '.join(qa_errors)}")

            file_path, target_dir = save_form_to_archive(
                form_bytes,
                selected_state,
                selected_unit,
                selected_month,
                int(selected_year),
                form_name,
            )
            archive_target_dir = target_dir
            generated[form_name] = form_bytes.getvalue()
        except Exception as exc:
            errors.append(f"{form_name} ({exc})")

    return generated, errors, archive_target_dir


def build_archive_zip(file_paths: list[Path]) -> BytesIO:
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
        for path in file_paths:
            zip_file.write(path, arcname=path.name)
    zip_buffer.seek(0)
    return zip_buffer


tab1, tab2, tab3, tab4 = st.tabs(["⚡ Statutory Form Generator", "Generated Forms", "Notice Dashboard", "🧩 Mapping Editor"])

with tab1:
    st.markdown("### Selection Filters")
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        if "State" in merged_df.columns and not merged_df["State"].dropna().eq("").all():
            state_list = ["All"] + sorted(merged_df["State"].dropna().astype(str).unique().tolist())
            selected_state = st.selectbox("State / Region", state_list, key="selected_state", on_change=reset_forms)
        else:
            selected_state = "All"
            st.info("State / Region column not found in the workbook; showing all records.")

    with col2:
        if "Unit_Display" in merged_df.columns:
            if selected_state == "All":
                unit_options = sorted(merged_df["Unit_Display"].dropna().astype(str).unique().tolist())
            else:
                unit_options = sorted(
                    merged_df.loc[merged_df["State"].astype(str) == str(selected_state), "Unit_Display"]
                    .dropna()
                    .astype(str)
                    .unique()
                    .tolist()
                )
            selected_unit = st.selectbox("Outlet / Brand Unit", ["All"] + unit_options, key="selected_unit", on_change=reset_forms)
        else:
            selected_unit = "All"
            st.info("Unit column not found; using all records.")

    with col3:
        if "Month-Year" in merged_df.columns:
            month_list = ["All"] + sorted(merged_df["Month-Year"].dropna().astype(str).unique().tolist())
        else:
            month_list = ["All"]
        selected_month = st.selectbox("Month-Year", month_list, key="selected_month", on_change=reset_forms)

    with col4:
        current_year = datetime.now().year
        year_options = [str(year) for year in range(current_year - 2, current_year + 3)]
        selected_year = st.selectbox("Year", year_options, index=year_options.index(str(current_year)), key="selected_year", on_change=reset_forms)

    if selected_state != "All" and "State" in filtered_df.columns:
        filtered_df = filtered_df[filtered_df["State"].astype(str) == str(selected_state)]

    if selected_unit != "All" and "Unit_Display" in filtered_df.columns:
        filtered_df = filtered_df[filtered_df["Unit_Display"].astype(str) == str(selected_unit)]

    if selected_month not in {"All", "", None} and "Month-Year" in filtered_df.columns:
        filtered_df = filtered_df[filtered_df["Month-Year"].astype(str) == str(selected_month)]

    total_emps = len(filtered_df)
    kpi_html = f"""
    <div style="display: flex; gap: 20px; margin-bottom: 20px;">
        <div style="flex: 1; background: #ffffff; padding: 18px 24px; border-radius: 12px; border: 1px solid #e5e7eb; box-shadow: 0 4px 6px rgba(0,0,0,0.05);">
            <p style="margin: 0; color: #64748b; font-size: 0.85rem; font-weight: 600;">Total Employees</p>
            <h2 style="margin: 4px 0 0 0; color: #1d4ed8; font-size: 1.8rem; font-weight: 700;">{total_emps}</h2>
        </div>
    </div>
    """
    st.markdown(kpi_html, unsafe_allow_html=True)

    if selected_state == "All" or selected_unit == "All":
        st.warning("⚠️ Please select a specific State and Outlet/Brand Unit to enable form generation.")
    else:
        state_urls = get_state_templates(selected_state)
        available_forms = sorted(state_urls.keys())
        if state_urls:
            st.info(f"Available statutory form templates for {selected_state}: {', '.join(available_forms)}")
        else:
            st.warning(f"No statutory form templates found for {selected_state}. Put them in OneDrive "
                       f"`{graph_templates_root()}/{selected_state}/` (one .xlsx per form, named like the form).")

        gen_col1, gen_col2, debug_col = st.columns(3)
        with gen_col1:
            selected_form = st.selectbox(
                "Select Statutory Form",
                available_forms if available_forms else ["None"],
                key="selected_form",
            )
            if st.button("Generate Selected Form", key="generate_selected"):
                if selected_month in {"All", "", None}:
                    st.error("❌ Select a specific Month-Year before generating a statutory form - 'All' would mix multiple months' payroll for the same employee, which isn't a valid compliance form.")
                    st.stop()
                with st.status("⚡ Generating forms and pushing to cloud OneDrive...", expanded=True) as status:
                    status.write("📄 Compiling statutory form templates...")
                    generated, errors, archive_dir = compile_statutory_forms(
                        [selected_form],
                        filtered_df,
                        selected_state,
                        selected_unit,
                        selected_month,
                        int(selected_year),
                    )
                    status.write(f"☁️ Auto-pushed to OneDrive folder: `{archive_dir}`")
                    active_month = (selected_month.split("-")[0] if selected_month not in {"All", "", None} else "July")
                    active_month_year = f"{active_month}-{selected_year}"
                    filename = f"{selected_state}_{selected_unit}_{selected_form}_{active_month_year}.xlsx"
                    if selected_form in generated and _graph_config():
                        link = st.session_state.get("onedrive_links", {}).get(selected_form)
                        status.write("☁️ Uploaded to OneDrive via Microsoft Graph." if link else
                                     f"⚠️ {st.session_state.get('onedrive_errors', {}).get(selected_form, 'OneDrive upload failed')}")
                    elif selected_form in generated:
                        status.write("📧 Dispatching file to Outlook for cloud OneDrive sync...")
                        email_success, email_msg = email_file_to_outlook(
                            generated[selected_form], filename
                        )
                        if email_success:
                            status.write(f"☁️ {email_msg}")
                        else:
                            status.caption(f"⚠️ {email_msg}")
                    status.update(label="✅ Form generated and synced to OneDrive successfully!", state="complete")
                
                if errors:
                    for error in errors:
                        st.warning(error)
                if generated:
                    st.success(f"✅ Saved to OneDrive: `{archive_dir}`")
                    form_content = generated[selected_form]
                    st.download_button(
                        label=f"📄 Download {selected_form} (.xlsx)",
                        data=form_content,
                        file_name=filename,
                        mime="application/vnd.openxmlformats-officedocument-spreadsheetml.sheet",
                        key=f"dl_instant_{selected_form}",
                    )
                    od_link = st.session_state.get("onedrive_links", {}).get(selected_form)
                    if od_link:
                        st.link_button(f"☁️ Open {selected_form} in OneDrive", od_link)

        with gen_col2:
            if st.button("Generate All Forms (ZIP)", key="generate_bulk"):
                if selected_month in {"All", "", None}:
                    st.error("❌ Select a specific Month-Year before generating statutory forms - 'All' would mix multiple months' payroll for the same employee, which isn't a valid compliance form.")
                    st.stop()
                with st.status("⚡ Generating forms and pushing to cloud OneDrive...", expanded=True) as status:
                    status.write("📄 Compiling statutory form templates...")
                    state_urls = get_state_templates(selected_state)
                    all_forms = list(state_urls.keys())
                    generated, errors, archive_dir = compile_statutory_forms(
                        all_forms,
                        filtered_df,
                        selected_state,
                        selected_unit,
                        selected_month,
                        int(selected_year),
                    )
                    status.write(f"☁️ Auto-pushed to OneDrive folder: `{archive_dir}`")
                    active_month = (selected_month.split("-")[0] if selected_month not in {"All", "", None} else "July")
                    active_month_year = f"{active_month}-{selected_year}"
                    if generated:
                        zip_buffer = io.BytesIO()
                        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                            for form_name, content in generated.items():
                                zip_file.writestr(
                                    f"{selected_state}_{selected_unit}_{form_name}_{active_month_year}.xlsx",
                                    content,
                                )
                        zip_buffer.seek(0)
                        email_filename = f"HR_Compliance_{selected_state}_{selected_unit}_{active_month_year}.zip"
                        if _graph_config():
                            n_up = sum(1 for f in generated if st.session_state.get("onedrive_links", {}).get(f))
                            status.write(f"☁️ {n_up} of {len(generated)} form(s) uploaded to OneDrive via Microsoft Graph.")
                        else:
                            status.write("📧 Dispatching archive to Outlook for cloud OneDrive sync...")
                            email_success, email_msg = email_file_to_outlook(zip_buffer, email_filename)
                            if email_success:
                                status.write(f"☁️ {email_msg}")
                            else:
                                status.caption(f"⚠️ {email_msg}")
                    status.update(label="✅ All forms generated and synced to OneDrive successfully!", state="complete")
                
                if errors:
                    for error in errors:
                        st.warning(error)
                if generated:
                    zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                        for form_name, content in generated.items():
                            zip_file.writestr(
                                f"{selected_state}_{selected_unit}_{form_name}_{active_month_year}.xlsx",
                                content,
                            )
                    zip_buffer.seek(0)
                    st.session_state.forms_generated = True
                    st.session_state.generated_forms = generated
                    st.session_state.generated_zip = zip_buffer.getvalue()
                    st.success(f"✅ All forms generated and archived in OneDrive: `{archive_dir}`")
                    st.download_button(
                        label="📦 Download All Generated Forms (ZIP)",
                        data=zip_buffer.getvalue(),
                        file_name=f"HR_Compliance_{selected_state}_{selected_unit}_{active_month_year}.zip",
                        mime="application/zip",
                        key="dl_instant_zip",
                    )
                    with st.expander("Individual Form Downloads"):
                        for form_name, content in generated.items():
                            st.download_button(
                                label=f"Download {form_name}",
                                data=content,
                                file_name=f"{selected_state}_{selected_unit}_{form_name}_{active_month_year}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument-spreadsheetml.sheet",
                                key=f"dl_individual_{form_name}",
                            )
                            od_link = st.session_state.get("onedrive_links", {}).get(form_name)
                            if od_link:
                                st.markdown(f"[☁️ Open {form_name} in OneDrive]({od_link})")
        
        with debug_col:
            if st.button("🛠️ Run Diagnostic Data Test (All Forms)", key="run_diagnostic"):
                if selected_month in {"All", "", None}:
                    st.error("❌ Select a specific Month-Year to run the diagnostic test.")
                    st.stop()

                state_urls = get_state_templates(selected_state)
                if not state_urls:
                    st.error(f"No templates found in OneDrive {graph_templates_root()}/{selected_state}.")
                    st.stop()

                diagnostic_frames: dict[str, pd.DataFrame] = {}

                for form_name, template_url in state_urls.items():
                    try:
                        template_bytes = io.BytesIO(load_template_bytes(template_url))
                    except Exception as exc:
                        st.warning(f"⚠️ Could not download template for {form_name}: {exc}")
                        continue

                    st.markdown(f"### Diagnostic Trace for {form_name}")
                    logs_df = run_diagnostic_mapping_test(
                        form_name,
                        filtered_df,
                        df_mapping_rules,
                        df_col_ref,
                        template_bytes,
                        selected_state,
                    )
                    if logs_df is not None and not logs_df.empty:
                        diagnostic_frames[form_name] = logs_df

                if diagnostic_frames:
                    diagnostic_excel = io.BytesIO()
                    used_sheet_names: set[str] = set()
                    with pd.ExcelWriter(diagnostic_excel, engine="openpyxl") as writer:
                        for form_name, logs_df in diagnostic_frames.items():
                            sheet_name = re.sub(r'[\[\]:*?/\\]', "_", form_name).strip()[:31] or "Diagnostic"
                            base_sheet_name = sheet_name
                            suffix = 1
                            while sheet_name in used_sheet_names:
                                suffix_str = f"_{suffix}"
                                sheet_name = f"{base_sheet_name[: 31 - len(suffix_str)]}{suffix_str}"
                                suffix += 1
                            used_sheet_names.add(sheet_name)
                            logs_df.to_excel(writer, sheet_name=sheet_name, index=False)
                    diagnostic_excel.seek(0)

                    active_month_diag = (
                        selected_month.split("-")[0] if selected_month not in {"All", "", None} else "July"
                    )
                    diagnostic_filename = (
                        f"Diagnostic_{selected_state}_{selected_unit}_"
                        f"{active_month_diag}-{selected_year}.xlsx"
                    )
                    st.download_button(
                        label="📥 Download Diagnostic Report (All Forms, .xlsx)",
                        data=diagnostic_excel.getvalue(),
                        file_name=diagnostic_filename,
                        mime="application/vnd.openxmlformats-officedocument-spreadsheetml.sheet",
                        key="dl_diagnostic_all_forms",
                    )

with tab2:
    st.markdown("### Generated Forms in OneDrive")
    if _graph_config():
        render_onedrive_archive()
    else:
        if st.button("🗑️ Clear All OneDrive Archived Forms", key="clear_all_archive_forms"):
            clear_archive_directory(STATIC_ARCHIVE_DIR)
            if ONEDRIVE_ARCHIVE_DIR:
                clear_archive_directory(ONEDRIVE_ARCHIVE_DIR)
            st.success("All OneDrive archived forms were removed. Refresh the app to confirm the archive is empty.")

        archived_states = sorted([d.name for d in STATIC_ARCHIVE_DIR.iterdir() if d.is_dir()])
        if not archived_states:
            st.info("No archived forms found in OneDrive.")
        else:
            selected_archive_state = st.selectbox("Select Archived State", archived_states, key="archive_state")
            archive_state_dir = STATIC_ARCHIVE_DIR / selected_archive_state
            archived_units = sorted([d.name for d in archive_state_dir.iterdir() if d.is_dir()])
            if not archived_units:
                st.info("No outlets found for the selected archived state.")
            else:
                selected_archive_unit = st.selectbox("Select Archived Outlet", archived_units, key="archive_unit")
                archive_unit_dir = archive_state_dir / selected_archive_unit
                archived_months = sorted([d.name for d in archive_unit_dir.iterdir() if d.is_dir()])
                if not archived_months:
                    st.info("No wage-month folders found for the selected outlet.")
                else:
                    selected_archive_month = st.selectbox("Select Month-Year", archived_months, key="archive_month")
                    archive_month_dir = archive_unit_dir / selected_archive_month
                    archived_files = sorted([f for f in archive_month_dir.glob("*.xlsx") if f.is_file()])
                    if not archived_files:
                        st.info("No archived forms found for this selection.")
                    else:
                        archive_df = pd.DataFrame(
                            [
                                {
                                    "Form Name": archive_file.stem.replace(
                                        f"{selected_archive_state}_{selected_archive_unit}_", ""
                                    ),
                                    "State / Region": selected_archive_state,
                                    "Outlet / Brand Unit": selected_archive_unit,
                                    "Wage Month": selected_archive_month,
                                    "File Size (KB)": round(archive_file.stat().st_size / 1024, 1),
                                }
                                for archive_file in archived_files
                            ]
                        )

                        st.dataframe(archive_df, use_container_width=True, hide_index=True)

                        st.markdown("#### Download Archived Forms")
                        od_files = graph_list_folder(archive_rel_path(selected_archive_state, selected_archive_unit, selected_archive_month)) if _graph_config() else {}
                        for archive_file in archived_files:
                            form_label = archive_file.stem.replace(f"{selected_archive_state}_{selected_archive_unit}_", "")
                            dl_col1, od_col, dl_col2 = st.columns([3, 1, 1])
                            with dl_col1:
                                st.write(f"📄 {form_label}")
                            with od_col:
                                if od_files.get(archive_file.name):
                                    st.link_button("☁️ OneDrive", od_files[archive_file.name])
                            with dl_col2:
                                st.download_button(
                                    label="📥 Download",
                                    data=archive_file.read_bytes(),
                                    file_name=archive_file.name,
                                    mime="application/vnd.openxmlformats-officedocument-spreadsheetml.sheet",
                                    key=f"archive_dl_{selected_archive_state}_{selected_archive_unit}_{selected_archive_month}_{archive_file.name}",
                                )

with tab3:
    render_notice_register(df_units)


with tab4:
    st.markdown("### Mapping Editor")
    st.caption(
        "Pair each column of a statutory template with a Conso Data header (or a formula built from "
        "Conso Data headers). Saving writes the matching tag into the Sheet1 rules for you - no more "
        "hand-typing Col_XX tags."
    )

    def _is_rule_row(i: int) -> bool:
        """A real Sheet1 rule row: column A is a state name and column B a form name
        (payroll rows pasted into Sheet1 by mistake have numbers there)."""
        a_val, b_val = df_mapping_rules.iloc[i, 0], df_mapping_rules.iloc[i, 1] if df_mapping_rules.shape[1] > 1 else None
        if pd.isna(a_val) or pd.isna(b_val):
            return False
        a_txt, b_txt = str(a_val).strip(), str(b_val).strip()
        if not a_txt or not b_txt or a_txt.lower() in ("state/region", "state"):
            return False
        return not re.fullmatch(r"[\d.\-/: ]+", a_txt) and not re.fullmatch(r"[\d.]+", b_txt)

    _rule_rows = [i for i in range(df_mapping_rules.shape[0]) if _is_rule_row(i)] if not df_mapping_rules.empty else []
    _junk_rows = [i for i in range(df_mapping_rules.shape[0])
                  if not df_mapping_rules.empty and pd.notna(df_mapping_rules.iloc[i, 0])
                  and re.fullmatch(r"[\d.]+", str(df_mapping_rules.iloc[i, 0]).strip())]
    if _junk_rows:
        st.warning(
            f"⚠️ Sheet1 (the rules sheet) has {len(_junk_rows)} rows that look like payroll data "
            f"(rows {_junk_rows[0] + 1}–{_junk_rows[-1] + 1}, column A is a number). They are ignored here, but "
            "Sheet1 should only hold the State / Form rule rows: please remove those rows from Sheet1 in the master."
        )
    rule_states = sorted({str(df_mapping_rules.iloc[i, 0]).strip() for i in _rule_rows})
    if not rule_states:
        st.warning("Sheet1 has no state/form rows to edit.")
    else:
        me_col1, me_col2 = st.columns(2)
        with me_col1:
            me_state = st.selectbox("State", rule_states, key="me_state")
        me_forms = list(dict.fromkeys(
            str(df_mapping_rules.iloc[i, 1]).strip()
            for i in _rule_rows
            if str(df_mapping_rules.iloc[i, 0]).strip().upper() == me_state.upper()
        ))
        with me_col2:
            me_form = st.selectbox("Form", me_forms, key="me_form")
        me_rule_row = find_form_rule_row(df_mapping_rules, me_form, me_state)

        # Template: configured URL first, uploaded file as fallback / override
        me_template = None
        me_upload = st.file_uploader(
            "Template (optional - a blank template or a previously generated form of this type)",
            type=["xlsx"], key=f"me_upload_{me_state}_{me_form}",
        )
        if me_upload is not None:
            me_template = io.BytesIO(me_upload.getvalue())
        else:
            me_url = get_state_templates(me_state).get(me_form)
            if me_url:
                try:
                    me_template = io.BytesIO(load_template_bytes(me_url))
                except Exception as exc:
                    st.info(f"Could not fetch the configured template ({exc}). Upload one above to see its headers.")

        conso_options = conso_header_options(df_col_ref)
        conso_tags = list(conso_options.keys())
        unit_letters_all = [get_column_letter(i + 1) for i in range(len(df_units.columns))]
        unit_letter_labels = {get_column_letter(i + 1): f"{get_column_letter(i + 1)} · {name}" for i, name in enumerate(df_units.columns)}

        if me_template is not None:
            me_columns = get_template_columns(me_template, me_state, me_form)
        else:
            width = max(df_mapping_rules.shape[1] - 7, 0)
            me_columns = [{"col": c, "letter": get_column_letter(c), "label": "(upload template to see header)"}
                          for c in range(1, width + 1) if get_rule_for_column(df_mapping_rules, me_rule_row or 0, c)]

        sample_row = filtered_df.iloc[0].to_dict() if not filtered_df.empty else (df_conso.iloc[0].to_dict() if not df_conso.empty else {})

        if me_rule_row is None:
            st.error(f"No row for {me_state} / {me_form} in Sheet1.")
        elif not me_columns:
            st.info("No template columns found.")
        else:
            st.markdown("Pick a source for each column. Leave **Keep current rule** to change nothing.")
            head = st.columns([0.7, 2.2, 2.2, 2.2, 3.2, 2.0])
            for h, t in zip(head, ["Col", "Template header", "Current rule", "Source", "Conso Data header(s)", "Preview (1st employee)"]):
                h.markdown(f"**{t}**")

            pending: dict[int, str] = {}
            for entry in me_columns:
                c = entry["col"]
                key = f"me_{me_state}_{me_form}_{c}"
                current = get_rule_for_column(df_mapping_rules, me_rule_row, c)
                cols = st.columns([0.7, 2.2, 2.2, 2.2, 3.2, 2.0])
                cols[0].write(entry["letter"])
                cols[1].write(entry["label"])
                cols[2].caption(f"{current or '-'}" + (f"  \n= {describe_rule(current, df_col_ref)}" if _is_col_prefixed(current) else ""))
                kind = cols[3].selectbox("Source", RULE_KINDS, key=f"{key}_kind", label_visibility="collapsed")
                new_rule = None
                with cols[4]:
                    if kind == RULE_KIND_CONSO:
                        tag = st.selectbox("Conso header", conso_tags, format_func=lambda t: conso_options[t],
                                           key=f"{key}_tag", label_visibility="collapsed")
                        new_rule = build_rule_string(kind, tags=[tag])
                    elif kind == RULE_KIND_FORMULA:
                        n_terms = st.number_input("Terms", min_value=2, max_value=8, value=2, step=1, key=f"{key}_n")
                        f_tags, f_ops = [], []
                        for t_i in range(int(n_terms)):
                            tcols = st.columns([1, 4])
                            if t_i > 0:
                                f_ops.append(tcols[0].selectbox("op", list(FORMULA_OPERATORS), key=f"{key}_op{t_i}", label_visibility="collapsed"))
                            else:
                                tcols[0].write("")
                            f_tags.append(tcols[1].selectbox("Conso header", conso_tags, format_func=lambda t: conso_options[t],
                                                             key=f"{key}_t{t_i}", label_visibility="collapsed"))
                        new_rule = build_rule_string(kind, tags=f_tags, operators=f_ops)
                    elif kind == RULE_KIND_FIXED:
                        new_rule = build_rule_string(kind, text=st.text_input("Text", key=f"{key}_txt", label_visibility="collapsed"))
                    elif kind == RULE_KIND_UNIT:
                        picked = st.multiselect("Units_Master column(s)", unit_letters_all, format_func=lambda l: unit_letter_labels[l],
                                                key=f"{key}_unit", label_visibility="collapsed")
                        new_rule = build_rule_string(kind, unit_letters=picked)
                    elif kind in (RULE_KIND_AUTO, RULE_KIND_WAGE_MONTH):
                        new_rule = build_rule_string(kind)
                    elif kind == RULE_KIND_BLANK:
                        new_rule = ""
                if kind != RULE_KIND_KEEP and new_rule is not None and (new_rule != "" or kind == RULE_KIND_BLANK):
                    pending[c] = new_rule
                    try:
                        preview = resolve_col_rule(new_rule, df_col_ref, sample_row, 0, active_month="April", selected_year=int(selected_year),
                                                   df_units=df_units, selected_unit=sample_row.get("Unit"))
                    except Exception as exc:
                        preview = f"error: {exc}"
                    cols[5].write(str(preview) if preview not in (None, "") else "(blank)")
                    cols[4].caption(f"Will write: `{new_rule or '(empty)'}`")
                elif kind == RULE_KIND_KEEP and not current:
                    hint = suggest_conso_tag(entry["label"], conso_options)
                    if hint:
                        cols[5].caption(f"💡 {conso_options[hint]}")
                elif current:
                    try:
                        cur_val = resolve_col_rule(current, df_col_ref, sample_row, 0, active_month="April", selected_year=int(selected_year),
                                                   df_units=df_units, selected_unit=sample_row.get("Unit"))
                    except Exception as exc:
                        cur_val = f"error: {exc}"
                    cols[5].caption(str(cur_val) if cur_val not in (None, "") else "(blank)")

            st.divider()
            st.write(f"**{len(pending)}** column(s) changed for {me_state} / {me_form}.")
            save_col, dl_col = st.columns(2)
            with save_col:
                if st.button("💾 Save mapping to master workbook", disabled=not pending, key="me_save"):
                    try:
                        updated_bytes = save_rule_edits(MASTER_FILE_PATH, me_rule_row, pending)
                        st.session_state["me_last_saved_master"] = updated_bytes
                        mail_ok, mail_msg = upload_master_to_cloud(updated_bytes)
                        st.cache_data.clear()
                        st.success(f"Saved {len(pending)} rule(s). " + (mail_msg if mail_ok else f"Local copy updated ({mail_msg}) - use the download to refresh SharePoint."))
                    except Exception as exc:
                        st.error(f"Could not save mapping: {exc}")
            with dl_col:
                if st.session_state.get("me_last_saved_master"):
                    st.download_button(
                        "📥 Download updated master workbook",
                        data=st.session_state["me_last_saved_master"],
                        file_name="Master_CONSO_DATA_ALL_UNITS.XLSX",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="me_download_master",
                    )
            st.caption(
                "The new rules are used the next time a form is generated. The master workbook is stored on the "
                "app server, so upload the downloaded copy back to SharePoint if the app is redeployed."
            )
