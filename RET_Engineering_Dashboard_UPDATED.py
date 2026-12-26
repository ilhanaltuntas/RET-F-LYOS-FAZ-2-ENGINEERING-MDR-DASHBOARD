"""555 Phase 2 Engineering MDR | Streamlit dashboard.

Run:
    pip install streamlit pandas openpyxl plotly
    streamlit run RET_Engineering_Dashboard_UPDATED.py

The dashboard reads the Excel workbook directly from its OneDrive sharing link.
"Veriyi yenile" forces a new download. If the anonymous link does not return
XLSX bytes, Microsoft Graph credentials can be configured through Streamlit
Secrets (see ONEDRIVE / GRAPH settings below); no Upload control is required.
The MAIN sheet's PROGRESS column is used directly; no percentages are inferred
from Status.
"""

from __future__ import annotations

from io import BytesIO
from html import escape
from urllib.parse import quote, urlparse, urljoin, urlencode, parse_qsl, urlunparse
import base64
import html
import zipfile
import requests
import re
import json
import hashlib
import secrets
import time
import hmac

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import os
import streamlit as st


st.set_page_config(
    page_title="RET FİLYOS (FAZ 2) | ENGINEERING MDR DASHBOARD", page_icon="📊", layout="wide"
)

# Local-only bypass enabled by BASLAT.bat. Cloud still requires APP_PASSWORD.
LOCAL_NO_AUTH = os.environ.get("RET_LOCAL_NO_AUTH") == "1"
auth_token = ""
if not LOCAL_NO_AUTH:
    # Shared-password access gate. Configure APP_PASSWORD in Streamlit Cloud Secrets,
    # never inside the public GitHub repository.
    @st.cache_resource
    def _authorized_tokens():
        return {}

    access_tokens = _authorized_tokens()
    now_auth = time.time()
    for token, expiry in list(access_tokens.items()):
        if expiry < now_auth:
            access_tokens.pop(token, None)

    try:
        expected_password = str(st.secrets.get("APP_PASSWORD", ""))
    except (FileNotFoundError, KeyError):
        expected_password = ""
    if not expected_password:
        st.error("APP_PASSWORD ayarlanmamış. Streamlit Cloud > App settings > Secrets bölümüne ekleyin.")
        st.stop()

    auth_token = st.query_params.get("auth", "")
    if auth_token not in access_tokens or access_tokens[auth_token] < now_auth:
        st.markdown("### 🔒 RET FİLYOS | ENGINEERING MDR DASHBOARD")
        st.caption("Dashboard'u görüntülemek için erişim şifresini girin.")
        with st.form("dashboard_login", clear_on_submit=True):
            entered_password = st.text_input("Şifre", type="password")
            submitted = st.form_submit_button("GİRİŞ YAP")
        if submitted:
            if hmac.compare_digest(entered_password, expected_password):
                auth_token = secrets.token_urlsafe(32)
                access_tokens[auth_token] = time.time() + 12 * 3600
                st.query_params["auth"] = auth_token
                st.rerun()
            else:
                st.error("Şifre hatalı.")
        st.stop()
    else:
        access_tokens[auth_token] = now_auth + 12 * 3600

    if st.button("🔒 ÇIKIŞ YAP", key="dashboard_logout"):
        access_tokens.pop(auth_token, None)
        st.query_params.clear()
        st.rerun()


DEFAULT_FILENAME = "555 PHASE 2 MDR (Engineering).xlsx"
# Public sharing URL supplied by the workbook owner; it is not a raw XLSX URL.
ONEDRIVE_SHARE_URL = (
    "https://ronesans-my.sharepoint.com/:x:/p/ilhan_altuntas/"
    "cQqtKKXWAoN2SJEr_X_g6f25EgUDjyp1fmyDwGb687vlhd5EDA"
)
# Optional Streamlit Cloud Secrets (do NOT put secret values in this file):
# ONEDRIVE_SHARE_URL = "..."                # override link if it changes
# ONEDRIVE_DIRECT_URL = "..."               # optional verified XLSX endpoint
# GRAPH_ACCESS_TOKEN = "..."                 # delegated OAuth token, or
# GRAPH_TENANT_ID / GRAPH_CLIENT_ID / GRAPH_CLIENT_SECRET (app registration)
# GRAPH_DRIVE_ID + GRAPH_ITEM_ID             # recommended for app-only Graph
# OR GRAPH_USER_ID + GRAPH_FILE_PATH         # owner UPN, drive-relative path
# Graph app-only access needs administrator-approved Files.Read.All or equivalent.
# Graph /shares/.../driveItem/content may require a delegated token. For app-only
# use GRAPH_DRIVE_ID/GRAPH_ITEM_ID or GRAPH_USER_ID/GRAPH_FILE_PATH.

PERCENT_FIELD = "PROGRESS"
CORE_FIELDS = ["OTC Doc No.", "Document No", "Title", "Issue Type", "Status"]
OPTIONAL_FIELDS = [
    "Originator", "Engineering Identifier", "File", "Revision", "Revision Date", "Current", "Version",
    "Date Modified", "Review Status", "Transmittal In", "PROGRESS",
]
NAVY, TEAL = "#122C50", "#008B9A"

st.markdown(
    """<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=Montserrat:wght@500;600;700;800&display=swap');
    .stApp, .stApp p, .stApp label, .stApp input, .stApp button {font-family:'Inter',Arial,sans-serif;}
    .stApp h1,.stApp h2,.stApp h3 {font-family:'Montserrat',Arial,sans-serif !important;letter-spacing:.01em;}
    .stApp {background: #F3F6FB; color: #183451;}
    .block-container {padding-top: .65rem; padding-bottom: .7rem; max-width: 100%; width: 100%; padding-left: 1.5rem; padding-right: 1.5rem;}
    h1, h2, h3 {color:#122C50;}
    .stApp h1 {font-size:1.85rem !important; margin-bottom:.15rem !important;}
    [data-testid="stVerticalBlock"] {gap:.55rem;}
    [data-testid="stMetric"] {background:#FFFFFF; border:1px solid #DDE5EE;
      padding:13px 16px; border-radius:10px; box-shadow:0 2px 8px #122c500a;}
    [data-testid="stMetricLabel"] {color:#44617C;}
    [data-testid="stMetricValue"] {color:#122C50; font-weight:750;}
    [data-testid="stSidebar"] {display:none;}
    [data-testid="stHeader"] {height:0 !important;min-height:0 !important;background:transparent !important;}
    [data-testid="stToolbar"], [data-testid="stDecoration"], [data-testid="stStatusWidget"] {display:none !important;}
    .block-container {padding-top:0.25rem !important;}
    </style>""",
    unsafe_allow_html=True,
)


def keyify(value: str) -> str:
    """Normalize only column names, never individual status/issue values."""
    return re.sub(r"[^a-z0-9]+", "", str(value).casefold())


def parse_progress(value) -> float:
    """Return 0..1 or NaN. Accept numeric fractions, 50, 50%, and 0,5."""
    if pd.isna(value) or str(value).strip().casefold() in {"", "none", "nan", "na"}:
        return float("nan")
    if isinstance(value, str):
        text = value.strip().replace(" ", "").replace("%", "").replace(",", ".")
        if not text:
            return float("nan")
        try:
            number = float(text)
        except ValueError:
            return float("nan")
        had_percent = "%" in value
    else:
        try:
            number = float(value)
        except (TypeError, ValueError):
            return float("nan")
        had_percent = False
    if pd.isna(number) or number < 0:
        return float("nan")
    if had_percent or number > 1:
        number /= 100.0
    return number if 0 <= number <= 1 else float("nan")


class ExcelDownloadError(RuntimeError):
    """A source returned HTML/denied access instead of an XLSX workbook."""


def _source_secret(key: str, default: str = "") -> str:
    try:
        return str(st.secrets.get(key, default)).strip()
    except (KeyError, FileNotFoundError, AttributeError):
        return default


def _is_xlsx(payload: bytes) -> bool:
    """A 200/zip signature alone is not sufficient; require XLSX internals."""
    if not payload.startswith(b"PK\x03\x04"):
        return False
    try:
        with zipfile.ZipFile(BytesIO(payload)) as book:
            names = set(book.namelist())
            return all(name in names for name in (
                "[Content_Types].xml", "xl/workbook.xml"
            )) and book.testzip() is None
    except (OSError, zipfile.BadZipFile):
        return False


def _with_query(url: str, **updates: str) -> str:
    parts = urlparse(url)
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    query.update(updates)
    return urlunparse(parts._replace(query=urlencode(query)))


def _trusted_download_url(value: str, page_url: str) -> str:
    """Restrict HTML-discovered URLs to Microsoft-owned HTTPS file endpoints."""
    candidate = html.unescape(value).replace("\\/", "/").replace("\\u0026", "&")
    candidate = urljoin(page_url, candidate)
    parts = urlparse(candidate)
    host = (parts.hostname or "").lower()
    trusted = (host.endswith(".sharepoint.com") or
               host.endswith(".sharepoint-df.com") or
               host.endswith(".1drv.com") or
               host.endswith(".onedrive.com") or
               host.endswith(".onedrive.live.com") or
               host.endswith(".files.1drv.com"))
    return candidate if parts.scheme == "https" and trusted else ""


def _html_download_urls(body: bytes, page_url: str) -> list[str]:
    """Use a download endpoint only when the page actually advertises one."""
    text = body[:2_000_000].decode("utf-8", errors="replace")
    text = html.unescape(text)
    patterns = (
        r'"(?:@microsoft\.graph\.downloadUrl|downloadUrl|download_link|downloadLink)"\s*:\s*"([^"]+)"',
        r'''(?:href|data-url)\s*=\s*["']([^"']*download\.aspx[^"']*)["']''',
    )
    urls: list[str] = []
    for expression in patterns:
        for match in re.finditer(expression, text, flags=re.IGNORECASE):
            candidate = _trusted_download_url(match.group(1), page_url)
            if candidate and candidate not in urls:
                urls.append(candidate)
            if len(urls) >= 3:
                return urls
    return urls


def _get_xlsx(session: requests.Session, url: str,
              headers: dict | None = None) -> tuple[bytes | None, list[str], str]:
    """Return XLSX bytes, any embedded download URLs, and a safe error summary."""
    try:
        with session.get(url, headers=headers or {}, timeout=(12, 50),
                         allow_redirects=True, stream=True) as response:
            if response.status_code != 200:
                return None, [], f"HTTP {response.status_code}"
            blocks = []
            total = 0
            for block in response.iter_content(chunk_size=131072):
                if not block:
                    continue
                total += len(block)
                if total > 50 * 1024 * 1024:
                    return None, [], "Yanıt 50 MB sınırını aşıyor"
                blocks.append(block)
            body = b"".join(blocks)
            if _is_xlsx(body):
                return body, [], ""
            ctype = response.headers.get("Content-Type", "").lower()
            if b"<html" in body[:1500].lower() or "text/html" in ctype:
                return None, _html_download_urls(body, response.url), "Excel yerine HTML sayfası döndü"
            return None, [], "Yanıt geçerli bir XLSX dosyası değil"
    except requests.RequestException as error:
        return None, [], f"Bağlantı hatası ({type(error).__name__})"


def _graph_excel(session: requests.Session, share_url: str) -> bytes:
    """Optional official Graph API fallback (the workbook stays in OneDrive)."""
    token = _source_secret("GRAPH_ACCESS_TOKEN")
    if not token:
        tenant = _source_secret("GRAPH_TENANT_ID")
        client = _source_secret("GRAPH_CLIENT_ID")
        secret = _source_secret("GRAPH_CLIENT_SECRET")
        if not all((tenant, client, secret)):
            raise ExcelDownloadError("Microsoft Graph kimlik bilgileri ayarlanmamış")
        try:
            answer = session.post(
                f"https://login.microsoftonline.com/{quote(tenant, safe='')}/oauth2/v2.0/token",
                data={"client_id": client, "client_secret": secret,
                      "scope": "https://graph.microsoft.com/.default",
                      "grant_type": "client_credentials"}, timeout=(12, 30))
            answer.raise_for_status()
            token = answer.json()["access_token"]
        except (requests.RequestException, KeyError, ValueError) as error:
            raise ExcelDownloadError(f"Graph erişim belirteci alınamadı ({type(error).__name__})") from error
    drive_id = _source_secret("GRAPH_DRIVE_ID")
    item_id = _source_secret("GRAPH_ITEM_ID")
    owner_id = _source_secret("GRAPH_USER_ID")
    file_path = _source_secret("GRAPH_FILE_PATH")
    if drive_id and item_id:
        endpoint = f"/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}/content"
    elif owner_id and file_path:
        endpoint = (f"/users/{quote(owner_id, safe='')}/drive/root:/"
                    f"{quote(file_path.lstrip('/'), safe='/')}:/content")
    else:
        encoded = base64.urlsafe_b64encode(share_url.encode("utf-8")).decode("ascii").rstrip("=")
        endpoint = f"/shares/u!{encoded}/driveItem/content"
    data, _, status = _get_xlsx(
        session, "https://graph.microsoft.com/v1.0" + endpoint,
        {"Authorization": f"Bearer {token}", "Accept": "application/octet-stream"}
    )
    if data is not None:
        return data
    raise ExcelDownloadError(f"Graph üzerinden dosya indirilemedi: {status}")


@st.cache_data(ttl=300, max_entries=2, show_spinner=False)
def fetch_onedrive_excel(share_url: str) -> bytes:
    """Cache for 5 minutes; 'Veriyi yenile' always bypasses this cache."""
    parsed = urlparse(share_url)
    if parsed.scheme != "https" or not parsed.hostname or not parsed.hostname.endswith(".sharepoint.com"):
        raise ExcelDownloadError("Güvenli bir OneDrive/SharePoint HTTPS bağlantısı girilmeli")
    issues: list[str] = []
    with requests.Session() as session:
        session.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "*/*"})
        # SharePoint public links may expose downloadable bytes with download=1.
        # If only the Office viewer HTML is returned, do not pass it to pandas.
        seen: set[str] = set()
        # A verified direct-download URL can be configured without Graph.
        # It must return XLSX bytes without needing a browser session/cookie.
        direct_url = _source_secret("ONEDRIVE_DIRECT_URL")
        urls = ([direct_url] if direct_url and _trusted_download_url(direct_url, share_url) else []) + [
            _with_query(share_url, download="1"),
            _with_query(share_url, web="0", download="1"),
            share_url,
        ]
        for url in urls:
            if url in seen:
                continue
            seen.add(url)
            data, advertised, issue = _get_xlsx(session, url)
            if data is not None:
                return data
            issues.append(issue)
            for alternate in advertised[:3]:
                if alternate in seen:
                    continue
                seen.add(alternate)
                data, _, issue = _get_xlsx(session, alternate)
                if data is not None:
                    return data
                issues.append(issue)
        try:
            return _graph_excel(session, share_url)
        except ExcelDownloadError as error:
            issues.append(str(error))
    # Show actionable configuration details, never cookies or access tokens.
    reason = "; ".join(dict.fromkeys(issues))
    raise ExcelDownloadError(
        f"OneDrive Excel dosyası alınamadı ({reason}). "
        "Paylaşım bağlantısının indirilebilir XLSX yanıtı döndürmesi gerekir. "
        "Bağlantı yalnızca görüntüleme sayfası veriyorsa Streamlit Secrets altında "
        "Graph yetkilendirmesi tanımlayın (GRAPH_ACCESS_TOKEN veya GRAPH_TENANT_ID, "
        "GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET ve GRAPH_DRIVE_ID/GRAPH_ITEM_ID)."
    )


@st.cache_data(show_spinner=False, max_entries=3)
def read_mdr(file_bytes: bytes) -> tuple[pd.DataFrame, str]:
    """Load the explicit Excel percentage from MAIN (not the DATA mirror)."""
    with pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl") as excel:
        available = {name.upper(): name for name in excel.sheet_names}
        # MAIN has PROGRESS in this MDR; DATA may omit that field.
        candidates = [available[k] for k in ("MAIN", "DATA") if k in available]
        if not candidates:
            candidates = list(excel.sheet_names)
        selected = None
        for sheet_name in candidates:
            probe = pd.read_excel(excel, sheet_name=sheet_name, nrows=3)
            keys = {keyify(x) for x in probe.columns}
            if all(keyify(x) in keys for x in CORE_FIELDS):
                selected = sheet_name
                if keyify(PERCENT_FIELD) in keys:
                    break
        if selected is None:
            raise ValueError("Excel'de OTC Doc No., Document No, Issue Type ve Status sütunları bulunamadı.")
        data = pd.read_excel(excel, sheet_name=selected, dtype=object)

    actual = {keyify(column): column for column in data.columns}
    fields = CORE_FIELDS + OPTIONAL_FIELDS
    replacements = {actual[keyify(field)]: field for field in fields if keyify(field) in actual}
    data = data.rename(columns=replacements)
    missing = [name for name in CORE_FIELDS if name not in data.columns]
    if missing:
        raise ValueError("Eksik zorunlu sütunlar: " + ", ".join(missing))

    for field in fields:
        if field not in data.columns:
            data[field] = pd.NA
    for field in fields:
        if field != "PROGRESS":
            data[field] = data[field].astype("string").str.strip().replace("", pd.NA)

    # Exclude empty spreadsheet lines; keep one row per document log record.
    data = data.dropna(subset=["OTC Doc No.", "Document No", "Issue Type", "Status"])
    data["Progress Fraction"] = data["PROGRESS"].map(parse_progress).astype(float)
    data["Progress %"] = data["Progress Fraction"] * 100
    # Excel 'Current' controls revision visibility; no implicit changes to this flag.
    return data.reset_index(drop=True), selected


def aggregate_otc(df: pd.DataFrame) -> pd.DataFrame:
    """One row per OTC Doc No.; progress is the mean of known row percentages."""
    def join_labels(series: pd.Series) -> str:
        return " · ".join(sorted(set(series.dropna().astype(str))))

    return (df.groupby("OTC Doc No.", dropna=False)
            .agg(**{
                "Kayıt": ("Document No", "size"),
                "Doküman": ("Document No", "nunique"),
                "Issue Type": ("Issue Type", join_labels),
                "Status": ("Status", join_labels),
                "İlerleme (%)": ("Progress %", "mean"),
                "Verisi olan": ("Progress %", "count"),
            }).reset_index())


def avg_percentage(df: pd.DataFrame) -> float:
    """Unweighted arithmetic mean of known progress values per log record."""
    return float(df["Progress %"].mean()) if df["Progress %"].notna().any() else float("nan")


def percentage_label(number: float) -> str:
    return "Veri yok" if pd.isna(number) else f"%{number:.1f}"


def plot_empty(message="Seçili filtrelerde gösterilecek veri yok.") -> None:
    st.info(message)


def series_color(status: str) -> str:
    label = str(status).upper()
    if label.startswith("CODE 1"):
        return "#0C9D7D"
    if label.startswith("CODE 2"):
        return "#19A7C5"
    if label.startswith("CODE 3"):
        return "#F28C35"
    if label.startswith("CODE 4") or label.startswith("CODE 6"):
        return "#D94D57"
    if label.startswith("CODE 5"):
        return "#457CC5"
    if "AWAITING" in label:
        return "#8055C7"
    if "PENDING" in label:
        return "#E6B548"
    return "#91A1AE"


def bar_layout(fig, height=370):
    fig.update_layout(
        height=height, margin=dict(l=8, r=12, t=25, b=15),
        paper_bgcolor="#F3F6FB", plot_bgcolor="#F3F6FB",
        font=dict(color=NAVY), legend_title_text="Status",
        xaxis=dict(showgrid=True, gridcolor="#E5EBF2"),
        yaxis=dict(showgrid=False),
    )
    return fig


def show_progress_group(df: pd.DataFrame, field: str, label: str) -> None:
    summary = (df.groupby(field, dropna=False)["Progress %"]
               .agg(["mean", "count"]).reset_index().sort_values("mean"))
    summary = summary.dropna(subset=["mean"])
    if summary.empty:
        return plot_empty("Bu kırılım için yüzde ilerleme değeri bulunmuyor.")
    fig = px.bar(summary, x="mean", y=field, orientation="h", text="mean",
                 color_discrete_sequence=["#0A8FA2", "#3F75B8", "#6F55B7", "#E4A936", "#D75D68"], custom_data=["count"])
    fig.update_traces(texttemplate="%{text:.1f}%", textposition="outside",
                      hovertemplate=f"{label}: %{{y}}<br>İlerleme: %{{x:.1f}}<br>İlerleme verisi: %{{customdata[0]}}<extra></extra>")
    fig.update_xaxes(range=[0, 108], title="İlerleme (%)")
    fig.update_yaxes(title=None, automargin=True)
    st.plotly_chart(bar_layout(fig, height=max(320, len(summary) * 44 + 85)), width="stretch")



# Only the data source changes. All dashboard filters, KPIs, charts, links and
# progress calculations below this block are intentionally left intact.
share_url = _source_secret("ONEDRIVE_SHARE_URL", ONEDRIVE_SHARE_URL)
with st.expander("⚙️ VERİ KAYNAĞI & FİLTRELER", expanded=False):
    st.header("Veri kaynağı & filtreler")
    st.caption(f"OneDrive Excel: {DEFAULT_FILENAME}")
    if st.button("🔄 Veriyi yenile", width="stretch"):
        fetch_onedrive_excel.clear()  # Force a fresh HTTP / Graph request.
        read_mdr.clear()
        st.rerun()

try:
    data_token = ""  # No uploaded data/session token: every page uses OneDrive.
    with st.spinner("Güncel MDR Excel OneDrive'dan okunuyor..."):
        workbook_bytes = fetch_onedrive_excel(share_url)
        workbook_name = DEFAULT_FILENAME
        source_data, source_sheet = read_mdr(workbook_bytes)
except (ExcelDownloadError, ValueError, OSError, zipfile.BadZipFile) as error:
    st.error(f"MDR Excel okunamadı: {error}")
    st.stop()

# Restore dashboard selections when opening a document list or returning to the dashboard.
def _saved_filter_values():
    raw = st.query_params.get("filters")
    if not raw:
        return {}
    try:
        obj = json.loads(raw)
        return obj if isinstance(obj, dict) else {}
    except (ValueError, TypeError):
        return {}

saved_filters = _saved_filter_values()
def _initial_options(name, options):
    value = saved_filters.get(name)
    if not isinstance(value, list):
        return options
    return [item for item in value if item in options]

# Named widget keys allow one-click reset without changing any other dashboard logic.
filter_widget_keys = ["filter_issue", "filter_status", "filter_originator",
                      "filter_identifier", "filter_otc", "filter_doc"]
st.markdown("""<style>
.st-key-filter_red_scope button, .st-key-filter_red_scope button *,
.st-key-filter_red_scope input, .st-key-filter_red_scope input::placeholder,
.st-key-filter_red_scope label, .st-key-filter_red_scope label *,
.st-key-filter_red_scope [data-testid="stPopover"] * {
color:#FF6575 !important; -webkit-text-fill-color:#FF6575 !important;
}
</style>""", unsafe_allow_html=True)
with st.container(key="filter_red_scope"):
    with st.expander("🔎 FİLTRELER", expanded=False):
        clear_col, info_col = st.columns([1, 5], gap="small")
        with clear_col:
            clear_filters = st.button("✖ CLEAR FILTERS (SELECT ALL)", key="clear_dashboard_filters", use_container_width=True)
        with info_col:
            st.caption("Birden fazla değer seçebilirsiniz. Arama alanları birlikte çalışır.")
        if clear_filters:
            for widget_key in filter_widget_keys:
                st.session_state.pop(widget_key, None)
            for widget_key in list(st.session_state):
                if widget_key.startswith(("choice_", "search_filter_")):
                    st.session_state.pop(widget_key, None)
            st.query_params.clear()
            st.query_params["auth"] = auth_token
            if data_token:
                st.query_params["data_token"] = data_token
            st.rerun()

        current_values = source_data["Current"].dropna().str.casefold()
        current_available = current_values.isin(["yes", "y", "true", "1"]).any()
        only_current = current_available
        base = source_data
        if only_current and current_available:
            base = base[base["Current"].str.casefold().isin(["yes", "y", "true", "1"]).fillna(False)]

        # Independent choice lists avoid losing selected options when another filter changes.
        types = sorted(base["Issue Type"].dropna().unique().tolist())
        statuses = sorted(base["Status"].dropna().unique().tolist())
        originators = sorted(base["Originator"].dropna().unique().tolist())
        identifiers = sorted(base["Engineering Identifier"].dropna().unique().tolist())
        # Checkbox lists with a search box, rather than multiselect chips.
        def _choice_key(widget_key, value):
            digest = hashlib.sha1(str(value).encode("utf-8")).hexdigest()[:14]
            return f"choice_{widget_key}_{digest}"

        def _select_all(key, values):
            st.session_state[key] = list(values)
            for value in values:
                st.session_state[_choice_key(key, value)] = True

        def _toggle_choice(widget_key, value, checkbox_key):
            selected = list(st.session_state.get(widget_key, []))
            if st.session_state.get(checkbox_key, False):
                if value not in selected:
                    selected.append(value)
            else:
                selected = [item for item in selected if item != value]
            st.session_state[widget_key] = selected

        def _filter_popover(label, options, saved_key, widget_key):
            if widget_key not in st.session_state:
                st.session_state[widget_key] = _initial_options(saved_key, options)
            selected_now = [v for v in st.session_state[widget_key] if v in options]
            st.session_state[widget_key] = selected_now
            count = len(selected_now)
            summary = "ALL" if count == len(options) else f"{count}/{len(options)}"
            with st.popover(f"{label}  ·  {summary}", use_container_width=True):
                st.button("SELECT ALL", key=f"all_{widget_key}",
                          on_click=_select_all, args=(widget_key, options),
                          use_container_width=True)
                term = st.text_input("Search", key=f"search_filter_{widget_key}",
                                     placeholder="Type to find an option")
                matches = [value for value in options if term.casefold() in str(value).casefold()]
                with st.container(height=300, border=False):
                    if not matches:
                        st.caption("No matching options")
                    for value in matches:
                        checkbox_key = _choice_key(widget_key, value)
                        if checkbox_key not in st.session_state:
                            st.session_state[checkbox_key] = value in selected_now
                        st.checkbox(str(value), key=checkbox_key,
                                    on_change=_toggle_choice,
                                    args=(widget_key, value, checkbox_key))
            return st.session_state[widget_key]

        col_a, col_b = st.columns(2, gap="small")
        with col_a:
            selected_types = _filter_popover("Issue Type", types, "types", "filter_issue")
            selected_orig = _filter_popover("Originator", originators, "originators", "filter_originator")
        with col_b:
            selected_statuses = _filter_popover("Status", statuses, "statuses", "filter_status")
            selected_identifiers = _filter_popover("Engineering Identifier", identifiers, "identifiers", "filter_identifier")
        search_a, search_b = st.columns(2, gap="small")
        with search_a:
            otc_search = st.text_input("OTC Doc No. ara", value=str(saved_filters.get("otc", "")), key="filter_otc", placeholder="Örn: CV-REP-501015")
        with search_b:
            doc_search = st.text_input("Document No / Title ara", value=str(saved_filters.get("doc", "")), key="filter_doc", placeholder="Numara veya başlık")

# Apply all selections as an intersection. Empty multi-select means no matching rows,
# consistent with the original dashboard's selection behavior.
type_filtered = base[base["Issue Type"].isin(selected_types)]
status_filtered = type_filtered[type_filtered["Status"].isin(selected_statuses)]

# Embed the currently selected filters in all dashboard-to-detail links.
filter_payload = json.dumps({"types": selected_types, "statuses": selected_statuses,
                             "originators": selected_orig, "identifiers": selected_identifiers, "otc": otc_search,
                             "doc": doc_search}, ensure_ascii=False, separators=(",", ":"))
filter_suffix = "&filters=" + quote(filter_payload, safe="") + ("&data_token=" + quote(data_token, safe="") if data_token else "") + "&auth=" + quote(auth_token, safe="")

st.markdown("""<h1 style="text-align:center;font-family:Montserrat,Inter,Arial,sans-serif;font-size:clamp(23px,2.3vw,36px);font-weight:800;color:#10375A;margin:4px 0 16px;line-height:1.25;">RET FİLYOS | ENGINEERING MDR DASHBOARD</h1>""", unsafe_allow_html=True)
filtered = status_filtered[status_filtered["Originator"].isin(selected_orig)] if originators else status_filtered
filtered = filtered[filtered["Engineering Identifier"].isin(selected_identifiers)] if identifiers else filtered
if otc_search.strip():
    filtered = filtered[filtered["OTC Doc No."].str.contains(otc_search.strip(), case=False, regex=False, na=False)]
if doc_search.strip():
    q = doc_search.strip()
    filtered = filtered[
        filtered["Document No"].str.contains(q, case=False, regex=False, na=False)
        | filtered["Title"].str.contains(q, case=False, regex=False, na=False)
    ]
filtered = filtered.copy()

if filtered.empty:
    st.warning("Bu filtrelerle eşleşen kayıt yok. Üstteki filtreleri değiştirin.")
    st.stop()

has_progress = filtered["Progress %"].notna().any()
if not has_progress:
    st.warning("Seçili verilerde PROGRESS bulunmuyor. Yüzde ilerleme durumdan tahmin edilmez.")
elif filtered["Progress %"].isna().any():
    missing_count = int(filtered["Progress %"].isna().sum())
    st.info(f"{missing_count:,} kayıtta PROGRESS boş/geçersiz. Ortalama yalnızca dolu ilerleme değerlerinden hesaplanır.")

status_counts = filtered["Status"].fillna("Status belirtilmemiş").value_counts()
# Explicit KPI order; any additional statuses (including Void) follow afterward.
def status_kpi_order(status):
    name = str(status).strip().upper()
    if "AWAITING OTC RESPONSE" in name:
        return 0
    match = re.match(r"^CODE\s*([1-6])\b", name)
    if match:
        return int(match.group(1))
    if "PENDING PUBLICATION" in name:
        return 7
    return 8
status_counts = status_counts.sort_index(key=lambda idx: idx.map(status_kpi_order), kind="stable")
# The detail view is shown in this Streamlit page, preserving dashboard styling.
def detail_status_bucket(value):
    text = str(value).strip().upper()
    match = re.match(r"^CODE\s*([1-6])\b", text)
    if match:
        return "Code " + match.group(1)
    if "AWAITING" in text or "AWATING" in text:
        return "Awaiting OTC Response"
    if "PENDING PUBLICATION" in text:
        return "Pending Publication"
    if "VOID" in text or "CANCEL" in text:
        return "Void / Cancelled"
    return "Other Status"

selected_kpi = st.query_params.get("kpi")
selected_identifier = st.query_params.get("identifier")
selected_bucket = st.query_params.get("bucket")
selected_matrix_total = st.query_params.get("matrix_total")
if selected_kpi or selected_identifier or selected_bucket or selected_matrix_total:
    if selected_kpi:
        detail = filtered if selected_kpi == "TOTAL" else filtered.loc[filtered["Status"].astype(str).eq(selected_kpi)]
    else:
        detail = filtered
        if selected_matrix_total:
            detail = detail.loc[detail["Engineering Identifier"].notna() & detail["Engineering Identifier"].astype("string").str.strip().ne("").fillna(False)]
        if selected_identifier:
            detail = detail.loc[detail["Engineering Identifier"].astype("string").str.strip().eq(selected_identifier).fillna(False)]
        if selected_bucket:
            detail = detail.loc[detail["Status"].map(detail_status_bucket).eq(selected_bucket)]
    st.markdown("""<style>
    .st-key-return_dashboard button, .st-key-return_dashboard button *,
    .st-key-download_detail button, .st-key-download_detail button * {
        color: #FF4055 !important;
        -webkit-text-fill-color: #FF4055 !important;
        font-weight: 800 !important;
    }
    </style>""", unsafe_allow_html=True)
    if st.button("← BACK TO DASHBOARD", key="return_dashboard"):
        st.query_params.clear()
        st.query_params["auth"] = auth_token
        st.query_params["filters"] = filter_payload
        if data_token:
            st.query_params["data_token"] = data_token
        st.rerun()
    st.subheader((f"ENGINEERING IDENTIFIER: {selected_identifier} | {selected_bucket}" if selected_bucket else f"ENGINEERING IDENTIFIER: {selected_identifier}") if selected_identifier else (selected_bucket or ("ENGINEERING IDENTIFIER TOTAL" if selected_matrix_total else ("TOTAL DOCUMENT" if selected_kpi == "TOTAL" else selected_kpi))))
    st.caption(f"{len(detail):,} records · {detail['Document No'].nunique():,} unique docs")
    # Display and export only the requested columns, in the requested order.
    # Resolve alternate log headings without fabricating values.
    import re as _re
    def _key(value):
        return _re.sub(r"[^A-Z0-9]", "", str(value).upper())
    requested = [
        ("SUBCONTRACTOR", ["SUBCONTRACTOR", "Originator"]),
        ("ENGINEERING IDENTIFIER", ["Engineering Identifier", "ENGINEERING IDENTIFIER"]),
        ("OTC DOC NO.", ["OTC DOC NO.", "OTC Doc No."]),
        ("DRAWING NUMBER", ["DRAWING NUMBER", "Document No", "Document Number"]),
        ("DESCRIPTION", ["DESCRIPTION", "Title"]),
        ("REV.", ["REV.", "Revision", "REV"]),
        ("REVISION DATE", ["REVISION DATE", "Revision Date"]),
        ("ISSUE TYPE", ["ISSUE TYPE", "Issue Type"]),
        ("STATUS", ["STATUS", "Status"]),
        ("TRANSMITTAL NUMBER", ["TRANSMITTAL NUMBER", "Transmittal In", "Transmittal No."]),
        ("ADDITIONAL NOTES/ COMMENTS", ["ADDITIONAL NOTES/ COMMENTS", "ADDITIONAL NOTES / COMMENTS", "Additional Notes/Comments"]),
        ("OUTGOING TO OTC DATE", ["OUTGOING TO OTC DATE", "OUTGOING TO OTC DAT"]),
        ("OTC RETURN DATE", ["OTC RETURN DATE"]),
        ("RETURN TO ORIGINATOR DATE", ["RETURN TO ORIGINATOR DATE"]),
    ]
    available = {_key(c): c for c in detail.columns}
    table = pd.DataFrame(index=detail.index)
    for heading, aliases in requested:
        actual = next((available[_key(alias)] for alias in aliases if _key(alias) in available), None)
        table[heading] = detail[actual] if actual is not None else ""
    columns = list(table.columns)
    # Match the reference table's colored rows, filter menus and pagination.
    import json
    import streamlit.components.v1 as components
    display_names = {
        "Document No": "DRAWING NUMBER", "Revision": "REV.",
        "Title": "DESCRIPTION", "Issue Type": "ISSUE TYPE",
        "Status": "STATUS", "Originator": "SUBCONTRACTOR",
        "PROGRESS": "PROGRESS", "OTC Doc No.": "OTC DOC NO.",
        "Transmittal In": "TRANSMITTAL NUMBER",
    }
    shown_columns = list(table.columns)
    shown_rows = table.fillna("").astype(str).values.tolist()
    columns_json = json.dumps(shown_columns, ensure_ascii=False).replace("</", "<\\/")
    rows_json = json.dumps(shown_rows, ensure_ascii=False).replace("</", "<\\/")
    interactive_table = r'''
    <style>
    @import url("https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Montserrat:wght@700&display=swap");
    *{box-sizing:border-box}body{margin:0;background:#fff;font-family:Arial,sans-serif;color:#183451}
    .toolbar{height:32px;display:flex;align-items:center;justify-content:flex-end;gap:6px;padding:1px 3px}
    .page-info{font-size:10px;font-weight:900;color:#075A9E}.page-btn{width:24px;height:24px;border:0;border-radius:4px;background:#1767B2;color:#fff;font-weight:900;cursor:pointer}.page-btn:disabled{opacity:.35;cursor:default}
    .detail-table-scroll{height:680px;overflow:auto;border:1px solid #C9D8E6;border-radius:7px;background:#fff}
    table{width:100%;border-collapse:separate;border-spacing:0;font-size:11px}thead th{position:sticky;top:0;z-index:5;padding:0;background:linear-gradient(90deg,#075A9E,#13A6B5);color:#fff;border-right:1px solid #C6D6E5;border-bottom:2px solid #9FB8CF;min-width:76px}
    .header-wrap{min-height:42px;display:flex;align-items:center;justify-content:center;padding:5px 3px;gap:4px}.header-label{font-size:10px;font-weight:900;white-space:normal;line-height:1.1;text-align:center}.filter-arrow{width:18px;height:22px;padding:0;border:0;border-radius:3px;background:rgba(255,255,255,.14);color:#fff;font-size:9px;font-weight:900;cursor:pointer}.filter-arrow:hover,.filter-arrow.active{background:#F4B942;color:#12385E}
    td{padding:7px;border-right:1px solid #E2EAF2;border-bottom:1px solid #E2EAF2;white-space:normal;line-height:1.2}tbody tr:nth-child(6n+1) td{background:#EAF4FF}tbody tr:nth-child(6n+2) td{background:#EAFBF8}tbody tr:nth-child(6n+3) td{background:#FFF5E6}tbody tr:nth-child(6n+4) td{background:#FDECEF}tbody tr:nth-child(6n+5) td{background:#F1EDFF}tbody tr:nth-child(6n) td{background:#F4F8FC}tbody tr:hover td{background:#D7EBFF!important}
    th:nth-child(3),td:nth-child(3){min-width:205px;white-space:nowrap}th:nth-child(4),td:nth-child(4){min-width:52px;text-align:center;white-space:nowrap}th:nth-child(9),td:nth-child(9){min-width:190px;white-space:nowrap}th:nth-child(10),td:nth-child(10){min-width:96px;text-align:center;white-space:nowrap}
    #popup{display:none;position:fixed;z-index:9999;width:270px;max-height:370px;padding:8px;border:1px solid #75A9CC;border-radius:7px;background:#fff;box-shadow:0 8px 25px rgba(12,50,85,.28)}#popup.open{display:block}.popup-title{font-size:10px;font-weight:900;color:#075A9E;margin-bottom:5px}#search{width:100%;height:28px;padding:4px 7px;border:1px solid #A9C5DB;border-radius:4px;font-size:10px}.tools,.actions,.sort-tools{display:flex;gap:5px;margin:6px 0}.sort-tools{display:none;flex-wrap:wrap}.sort-tools button{height:24px;padding:0 7px;border:0;border-radius:4px;background:#1767B2;color:#fff;font-size:8px;font-weight:900;cursor:pointer}#sort-clear{background:#718096!important}.tools button,.actions button{height:24px;padding:0 8px;border:0;border-radius:4px;color:#fff;font-size:9px;font-weight:900;cursor:pointer}#select-visible,#apply{background:#087F91}#clear,#cancel{background:#718096}#options{max-height:230px;overflow:auto;border:1px solid #D6E2EC;border-radius:4px;background:#FAFCFE}.option{display:flex;align-items:center;gap:6px;padding:5px 6px;border-bottom:1px solid #E7EEF5;font-size:10px;cursor:pointer}.option:hover{background:#EAF4FF}.option input{accent-color:#087F91}.actions{justify-content:flex-end}.empty{padding:10px;text-align:center;color:#718096;font-size:10px}
    </style>
    <div class="toolbar"><span id="result-info" class="page-info"></span><button id="prev" class="page-btn" type="button">−</button><button id="next" class="page-btn" type="button">+</button></div>
    <div class="detail-table-scroll"><table><thead id="thead"></thead><tbody id="tbody"></tbody></table></div>
    <div id="popup"><div id="popup-title" class="popup-title"></div><input id="search" type="text" placeholder="Search values..."><div class="tools"><button id="select-visible" type="button">SELECT VISIBLE</button><button id="clear" type="button">CLEAR</button></div><div id="sort-tools" class="sort-tools"><button id="sort-newest" type="button">NEWEST → OLDEST</button><button id="sort-oldest" type="button">OLDEST → NEWEST</button><button id="sort-clear" type="button">CLEAR SORT</button></div><div id="options"></div><div class="actions"><button id="cancel" type="button">CANCEL</button><button id="apply" type="button">APPLY</button></div></div>
    <script id="columns-data" type="application/json">__COLUMNS__</script><script id="rows-data" type="application/json">__ROWS__</script><script id="reset-data" type="application/json">__RESET__</script>
    <script>
    (function(){
      const columns=JSON.parse(document.getElementById('columns-data').textContent),allRows=JSON.parse(document.getElementById('rows-data').textContent),pageSize=250;
      const thead=document.getElementById('thead'),tbody=document.getElementById('tbody'),popup=document.getElementById('popup'),search=document.getElementById('search'),options=document.getElementById('options'),info=document.getElementById('result-info'),prev=document.getElementById('prev'),next=document.getElementById('next');
      const resetToken=JSON.parse(document.getElementById('reset-data').textContent||'""');const filters={};let page=1,currentCol=null,draft=new Set(),filteredRows=allRows,sortState=null;
      function esc(v){return String(v??'').replace(/[&<>"']/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));}
      thead.innerHTML='<tr>'+columns.map((c,i)=>`<th><div class="header-wrap"><span class="header-label">${esc(c)}</span><button class="filter-arrow" data-col="${i}" type="button">▼</button></div></th>`).join('')+'</tr>';
      const arrows=Array.from(document.querySelectorAll('.filter-arrow'));
      function uniqueValues(col){return [...new Set(allRows.map(r=>String(r[col]??'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b));}
      const valueCache={};function valuesFor(col){return valueCache[col]||(valueCache[col]=uniqueValues(col));}
      function parseDate(value){const text=String(value??'').trim();let match=text.match(/^(\d{2})[-/.](\d{2})[-/.](\d{4})$/);if(match)return Date.UTC(Number(match[3]),Number(match[2])-1,Number(match[1]));match=text.match(/^(\d{2})-([A-Z]{3})-(\d{4})$/i);if(match){const months={JAN:0,FEB:1,MAR:2,APR:3,MAY:4,JUN:5,JUL:6,AUG:7,SEP:8,OCT:9,NOV:10,DEC:11};return Date.UTC(Number(match[3]),months[match[2].toUpperCase()],Number(match[1]));}match=text.match(/^(\d{4})-(\d{2})-(\d{2})/);if(match)return Date.UTC(Number(match[1]),Number(match[2])-1,Number(match[3]));return NaN;}
      function applySort(rows){if(!sortState)return rows;const copy=[...rows],col=sortState.col,dir=sortState.dir,isDate=columns[col]==='TRANSMITTAL DATE';copy.sort((a,b)=>{if(isDate){const av=parseDate(a[col]),bv=parseDate(b[col]);if(Number.isNaN(av)&&Number.isNaN(bv))return 0;if(Number.isNaN(av))return 1;if(Number.isNaN(bv))return -1;return dir==='asc'?av-bv:bv-av;}const av=String(a[col]??'').trim(),bv=String(b[col]??'').trim();if(!av&&!bv)return 0;if(!av)return 1;if(!bv)return -1;const result=av.localeCompare(bv,undefined,{numeric:true,sensitivity:'base'});return dir==='asc'?result:-result;});return copy;}
      function runFilter(){filteredRows=allRows.filter(row=>Object.entries(filters).every(([col,set])=>!set.size||set.has(String(row[Number(col)]??'').trim())));filteredRows=applySort(filteredRows);page=1;render();arrows.forEach(b=>b.classList.toggle('active',filters[b.dataset.col]?.size>0||sortState?.col===Number(b.dataset.col)));}
      function render(){const pages=Math.max(1,Math.ceil(filteredRows.length/pageSize));page=Math.min(page,pages);const start=(page-1)*pageSize,shown=filteredRows.slice(start,start+pageSize);tbody.innerHTML=shown.map(row=>'<tr>'+row.map(v=>`<td>${esc(v)}</td>`).join('')+'</tr>').join('');info.textContent=`${filteredRows.length.toLocaleString()} records | PAGE ${page} / ${pages}`;prev.disabled=page<=1;next.disabled=page>=pages;document.querySelector('.detail-table-scroll').scrollTop=0;}
      function renderOptions(){const q=search.value.trim().toLocaleLowerCase(),list=valuesFor(currentCol).filter(v=>v.toLocaleLowerCase().includes(q));options.innerHTML=list.length?'':'<div class="empty">No values found</div>';list.forEach(v=>{const label=document.createElement('label');label.className='option';const box=document.createElement('input');box.type='checkbox';box.value=v;box.checked=draft.has(v);box.onchange=()=>box.checked?draft.add(v):draft.delete(v);const span=document.createElement('span');span.textContent=v;label.append(box,span);options.appendChild(label);});}
      function openPopup(button){currentCol=button.dataset.col;draft=new Set(filters[currentCol]||[]);search.value='';const isDate=columns[currentCol]==='TRANSMITTAL DATE';document.getElementById('popup-title').textContent=columns[currentCol];document.getElementById('sort-tools').style.display='flex';document.getElementById('sort-newest').textContent=isDate?'NEWEST → OLDEST':'A → Z';document.getElementById('sort-oldest').textContent=isDate?'OLDEST → NEWEST':'Z → A';renderOptions();popup.classList.add('open');const r=button.getBoundingClientRect(),w=270;popup.style.left=Math.max(8,Math.min(r.left,window.innerWidth-w-8))+'px';popup.style.top=Math.min(r.bottom+4,window.innerHeight-365)+'px';search.focus();}
      arrows.forEach(b=>b.onclick=e=>{e.stopPropagation();openPopup(b)});search.oninput=renderOptions;document.getElementById('select-visible').onclick=()=>{options.querySelectorAll('input').forEach(b=>{b.checked=true;draft.add(b.value)})};document.getElementById('clear').onclick=()=>{draft.clear();renderOptions()};document.getElementById('cancel').onclick=()=>popup.classList.remove('open');document.getElementById('apply').onclick=()=>{filters[currentCol]=new Set(draft);popup.classList.remove('open');runFilter()};document.getElementById('sort-newest').onclick=()=>{const isDate=columns[currentCol]==='TRANSMITTAL DATE';sortState={col:Number(currentCol),dir:isDate?'desc':'asc'};popup.classList.remove('open');runFilter()};document.getElementById('sort-oldest').onclick=()=>{const isDate=columns[currentCol]==='TRANSMITTAL DATE';sortState={col:Number(currentCol),dir:isDate?'asc':'desc'};popup.classList.remove('open');runFilter()};document.getElementById('sort-clear').onclick=()=>{sortState=null;popup.classList.remove('open');runFilter()};popup.onclick=e=>e.stopPropagation();document.onclick=()=>popup.classList.remove('open');prev.onclick=()=>{if(page>1){page--;render()}};next.onclick=()=>{if(page<Math.ceil(filteredRows.length/pageSize)){page++;render()}};render();
    })();
    </script>
    '''
    interactive_table = interactive_table.replace("__COLUMNS__", columns_json).replace("__ROWS__", rows_json).replace("__RESET__", '""')
    xlsx = BytesIO()
    with pd.ExcelWriter(xlsx, engine="openpyxl") as writer:
        table.to_excel(writer, sheet_name="Documents", index=False)
    st.download_button("⬇ DOWNLOAD XLSX", xlsx.getvalue(), "KPI_Documents.xlsx", key="download_detail",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    components.html(interactive_table, height=725, scrolling=False)
    st.stop()

st.subheader("DOCUMENT STATUS SUMMARY")
def status_card_label(status):
    label = str(status)
    match = re.match(r"^(Code\s+\d+)\s*-\s*(.+)$", label, flags=re.I)
    if match:
        return (f'<span class="ret-status-code">{escape(match.group(1))}</span>'
                f'<span class="ret-status-description">({escape(match.group(2))})</span>')
    return f'<span class="ret-status-code">{escape(label)}</span>' 

cards_html = []
total_documents = filtered["Document No"].nunique()
cards_html.append(
    f'<a class="ret-status-card" href="?kpi=TOTAL{filter_suffix}" target="_self" style="--status-color:#2487B5">'
    '<div class="ret-status-label">TOTAL DOCUMENT</div>'
    f'<div class="ret-status-number">{total_documents:,}</div></a>'
)
for status_name, count in status_counts.items():
    color = "#E04452" if ("VOID" in str(status_name).upper() or re.match(r"^CODE\s+(4|6)\b", str(status_name), re.I)) else series_color(status_name)
    label = status_card_label(status_name)
    alert_class = " ret-status-alert" if ("VOID" in str(status_name).upper() or "CANCEL" in str(status_name).upper() or re.match(r"^CODE\s+(4|6)\b", str(status_name), re.I)) else ""
    share = 100.0 * int(count) / len(filtered) if len(filtered) else 0.0
    cards_html.append(
        f'<a class="ret-status-card{alert_class}" href="?kpi={quote(str(status_name), safe="")}{filter_suffix}" target="_self" style="--status-color:{color}">'
        f'<div class="ret-status-label">{label}</div>'
        f'<div class="ret-status-number">{count:,}</div><span class="ret-status-badge">%{share:.1f}</span></a>'
    )
st.markdown("""
<style>
.ret-status-card {display:block;text-decoration:none !important;cursor:pointer;}
.ret-status-card:hover {filter:brightness(1.13);transform:translateY(-1px);}
.ret-status-grid, .ret-status-card {font-family:"Inter",Arial,sans-serif;}
.ret-status-grid {display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:7px;margin:0 0 6px;}
.ret-status-card {position:relative;background:#1D3044;border:1px solid var(--status-color);border-left:4px solid var(--status-color);border-radius:9px;padding:6px 8px;min-height:64px;box-sizing:border-box;}
.ret-status-label {font-size:11px;line-height:1.15;color:#fff;overflow-wrap:anywhere;min-height:27px;text-align:center;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;}
.ret-status-code {font-family:"Montserrat",Arial,sans-serif;font-size:12px;font-weight:700;}
.ret-status-description {font-family:"Inter",Arial,sans-serif;font-size:10px;font-weight:500;color:#dce9f5;}
.ret-status-bottom {display:flex;align-items:center;justify-content:center;gap:9px;}
.ret-status-badge {position:absolute;right:7px;bottom:7px;z-index:2;pointer-events:none;font-family:Inter,Arial,sans-serif;font-size:9px;font-weight:800;color:#102F51;background:#D8E6F3;border:1px solid #8FB3D2;border-radius:5px;padding:2px 5px;white-space:nowrap;}
.ret-status-alert .ret-status-label, .ret-status-alert .ret-status-code, .ret-status-alert .ret-status-description, .ret-status-alert .ret-status-number {color:#FF6575 !important;}
.ret-status-number {font-family:"Inter",Arial,sans-serif;font-size:21px;font-weight:800;line-height:1.1;color:#fff;margin-top:2px;text-align:center;}
@media(max-width:1050px){.ret-status-grid{grid-template-columns:repeat(3,minmax(0,1fr));}}
@media(max-width:540px){.ret-status-grid{grid-template-columns:repeat(2,minmax(0,1fr));}}
</style>
<div class="ret-status-grid">""" + "".join(cards_html) + "</div>", unsafe_allow_html=True)

st.markdown("""<style>
div[data-testid="stHeadingWithActionElements"] h2,
div[data-testid="stHeadingWithActionElements"] h3 {font-family:'Montserrat',Arial,sans-serif;font-weight:700;letter-spacing:.01em;font-size:1.05rem;}
</style>""", unsafe_allow_html=True)
# Compact, centered progress indicator. Existing calculation is unchanged.
value = avg_percentage(filtered)
progress_value = 0.0 if pd.isna(value) else max(0.0, min(100.0, float(value)))
st.markdown(f"""
<div style="position:relative;width:100%;height:38px;margin:0 auto 10px;
            border-radius:8px;overflow:hidden;box-sizing:border-box;
            background:#E04452;border:1px solid #31536A;
            font-family:'Inter',Arial,sans-serif;">
  <div style="position:absolute;left:0;top:0;bottom:0;width:{progress_value:.2f}%;
              background:linear-gradient(90deg,#0098AA,#24BFB7);"></div>
  <div style="position:relative;z-index:1;height:100%;display:flex;align-items:center;
              justify-content:space-between;padding:0 14px;color:white;
              font-weight:800;text-shadow:0 1px 3px rgba(0,25,42,.7);">
    <span style="font-size:13px;letter-spacing:.06em;">PROGRESS</span>
    <span style="position:absolute;left:0;width:{progress_value:.2f}%;text-align:right;box-sizing:border-box;padding-right:12px;font-size:18px;white-space:nowrap;">{percentage_label(value)}</span>
  </div>
</div>""", unsafe_allow_html=True)

st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
left_panel, right_panel = st.columns([1, 2], gap="small")
with left_panel:
    with st.container(border=True):
        st.markdown("<div style='text-align:center;font-family:Montserrat,Arial;font-size:14px;font-weight:800;color:#122C50;margin:2px 0 0'>PROGRESS BY ISSUE TYPE</div>", unsafe_allow_html=True)
        summary = (filtered.groupby("Issue Type", dropna=False)["Progress %"]
                   .agg(["mean", "count"]).reset_index().dropna(subset=["mean"]))
        issue_docs = filtered.groupby("Issue Type", dropna=False)["Document No"].nunique()
        summary["Documents"] = summary["Issue Type"].map(issue_docs).fillna(0).astype(int)
        if summary.empty:
            st.info("No progress data available for the selected filters.")
        else:
            summary["Label"] = [f"{v:.1f}%<br>{n} docs" for v,n in zip(summary["mean"],summary["Documents"])]
            fig = px.bar(summary, x="Issue Type", y="mean", text="Label",
                         color="Issue Type", color_discrete_sequence=["#0A8FA2", "#3F75B8", "#6F55B7", "#E4A936", "#D75D68"], custom_data=["Documents"])
            fig.update_traces(texttemplate="<b>%{text}</b>", textposition="outside", cliponaxis=False,
                              hovertemplate="Issue Type: %{x}<br>Progress: %{y:.1f}%<br>Documents: %{customdata[0]}<extra></extra>")
            short_labels = {"Issued for Construction": "Construction", "Issued for Information": "Information",
                            "Issued for Review": "Review", "Issued for Approval": "Approval",
                            "Issued for Void": "Void"}
            fig.update_xaxes(title=None, tickangle=0, tickfont=dict(size=11,color="#122C50",family="Inter, Arial"),
                             tickmode="array", tickvals=summary["Issue Type"].tolist(),
                             ticktext=["<b>" + short_labels.get(str(x), str(x).replace("Issued for ", "")) + "</b>" for x in summary["Issue Type"]])
            fig.update_yaxes(title="Progress (%)", range=[0, 108])
            fig.update_traces(marker_line_width=0, width=0.48, textfont=dict(size=11,color="#102b4c",family="Inter, Arial"), showlegend=False)
            fig.update_layout(height=225, margin=dict(l=8,r=8,t=25,b=18),
                              paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",
                              font=dict(family="Inter, Arial",size=13,color="#122C50"))
            fig.update_yaxes(showgrid=True, gridcolor="#d7e2ee", title=None, range=[0,135], tickvals=[0,25,50,75,100], ticksuffix="%")
            st.plotly_chart(fig, width="stretch", config={"displayModeBar":False})

    # Group directly by the Originator column in the selected MDR log.
    # Progress = sum of PROGRESS values / number of ALL Originator log rows.
    # Missing PROGRESS contributes zero; rows are not deduplicated.
    originator_source = filtered.dropna(subset=["Originator"]).copy()
    originator_source["Originator"] = originator_source["Originator"].astype(str).str.strip()
    originator_source = originator_source[originator_source["Originator"].ne("")]
    originator_data = (originator_source.groupby("Originator", dropna=False)
                       .agg(TotalProgress=("Progress %", "sum"),
                            Documents=("Document No", "nunique"),
                            LogRows=("Originator", "size"),
                            ProgressAvailable=("Progress %", "count"))
                       .reset_index())
    originator_data["mean"] = originator_data["TotalProgress"] / originator_data["LogRows"]
    originator_data = originator_data.sort_values("mean", ascending=False)
    with st.container(border=True):
        st.markdown("<div style='font-family:Inter,Arial,sans-serif;font-weight:800;font-size:14px;color:#122C50'>PROGRESS BY ORIGINATOR</div>", unsafe_allow_html=True)
        if originator_data.empty:
            st.info("No Originator progress data available for the selected filters.")
        else:
            # One trace for all Originators: Plotly aligns labels and hover data by row.
            colors = ["#0A8FA2", "#3F75B8", "#6F55B7", "#D69D36", "#C75C72", "#4E9B79"]
            fig = px.bar(originator_data, x="Originator", y="mean",
                         custom_data=["LogRows", "Documents", "TotalProgress"])
            fig.update_traces(
                marker_color=[colors[i % len(colors)] for i in range(len(originator_data))],
                text=[f"{v:.1f}%<br>{int(n):,} docs" for v, n in zip(originator_data["mean"], originator_data["LogRows"])],
                textposition="outside", cliponaxis=False, texttemplate="<b>%{text}</b>", textfont=dict(size=11, color="#102b4c", family="Inter, Arial"),
                hovertemplate="Originator: %{x}<br>Progress: %{y:.1f}%<br>Log records: %{customdata[0]}<br>Unique documents: %{customdata[1]}<br>Progress sum: %{customdata[2]:.1f}<extra></extra>",
                showlegend=False, marker_line_width=0)
            fig.update_layout(height=225,margin=dict(l=12,r=12,t=25,b=18),
                              paper_bgcolor="#F3F6FB",plot_bgcolor="#F3F6FB",
                              font=dict(family="Inter, Arial",size=13,color="#122C50"),bargap=0.42)
            fig.update_xaxes(title=None,tickfont=dict(size=11,color="#122C50",family="Inter, Arial"),tickangle=0, tickmode="array", tickvals=originator_data["Originator"].tolist(), ticktext=["<b>"+str(v)+"</b>" for v in originator_data["Originator"]])
            fig.update_yaxes(title=None,range=[0,140],gridcolor="#dbe5ef")
            st.plotly_chart(fig,width="stretch",config={"displayModeBar":False})



with right_panel:
    # Engineering Identifier status matrix (same active dashboard filters).
    st.markdown("<div class='ret-id-heading'>ENGINEERING IDENTIFIER | DOCUMENT STATUS & TOTAL DOCUMENTS</div>", unsafe_allow_html=True)
    identifier_field = "Engineering Identifier"
    if identifier_field not in filtered.columns or filtered[identifier_field].isna().all():
        st.info("Engineering Identifier sütunu Excel MAIN sayfasında bulunamadı veya boş.")
    else:
        from collections import OrderedDict
        def identifier_status_bucket(value):
            text = str(value).strip().upper()
            match = re.match(r"^CODE\s*([1-6])\b", text)
            if match:
                return "Code " + match.group(1)
            if "AWAITING" in text or "AWATING" in text:
                return "Awaiting OTC Response"
            if "PENDING PUBLICATION" in text:
                return "Pending Publication"
            if "VOID" in text or "CANCEL" in text:
                return "Void / Cancelled"
            return "Other Status"

        matrix_source = filtered.dropna(subset=[identifier_field]).copy()
        matrix_source[identifier_field] = matrix_source[identifier_field].astype(str).str.strip()
        matrix_source = matrix_source[matrix_source[identifier_field].ne("")]
        if matrix_source.empty:
            st.info("Seçili filtrelerde Engineering Identifier verisi yok.")
        else:
            matrix_source["_status_bucket"] = matrix_source["Status"].map(identifier_status_bucket)
            preferred = ["Awaiting OTC Response", "Code 1", "Code 2", "Code 3", "Code 4", "Code 5", "Code 6", "Pending Publication", "Void / Cancelled", "Other Status"]
            buckets = [b for b in preferred if b in matrix_source["_status_bucket"].values]
            counts = pd.crosstab(matrix_source[identifier_field], matrix_source["_status_bucket"]).reindex(columns=buckets, fill_value=0)
            # One record per log row, matching the existing status KPIs.
            counts["TOTAL"] = counts.sum(axis=1)
            means = matrix_source.groupby(identifier_field)["Progress %"].mean()
            counts["PROGRESS"] = means
            counts = counts.sort_values(["PROGRESS", "TOTAL"], ascending=[False, False], na_position="last", kind="stable")
            totals = matrix_source["_status_bucket"].value_counts()
            from html import escape as _escape
            def _num(n):
                return f"{int(n):,}"
            def _progress_cell(value):
                if pd.isna(value):
                    return '<span class="ret-id-na">N/A</span>'
                v = max(0.0, min(100.0, float(value)))
                color = "#087f76" if v >= 90 else "#1767b2" if v >= 80 else "#bc6813" if v >= 50 else "#c62842"
                return f'<div class="ret-id-track"><div style="width:{v:.2f}%;background:{color}"></div><span>{v:.0f}%</span></div>'
            headings = [identifier_field] + buckets + ["TOTAL", "PROGRESS"]
            html_rows = []
            for label, row in counts.iterrows():
                cells = [f'<td class="ret-id-name"><a class="ret-id-link" href="?identifier={quote(str(label), safe="")}{filter_suffix}" target="_self">{_escape(str(label))}</a></td>']
                for bucket in buckets:
                    n = int(row[bucket])
                    cls = "ret-id-code2" if bucket == "Code 2" else "ret-id-alert" if bucket in ("Code 3", "Code 4", "Code 6", "Void / Cancelled") else ""
                    href = f'?identifier={quote(str(label), safe="")}&bucket={quote(bucket, safe="")}{filter_suffix}'
                    content = f'<a class="ret-id-cell-link" href="{href}" target="_self">{_num(n)}</a>' if n else ""
                    cells.append(f'<td class="{cls}">{content}</td>')
                total_href = f'?identifier={quote(str(label), safe="")}{filter_suffix}'
                cells.extend([f'<td class="ret-id-total"><a class="ret-id-cell-link" href="{total_href}" target="_self">{_num(row["TOTAL"])}</a></td>', f'<td>{_progress_cell(row["PROGRESS"])}</td>'])
                html_rows.append('<tr>' + ''.join(cells) + '</tr>')
            footer = ['<td class="ret-id-name">TOTAL</td>']
            footer += [f'<td><a class="ret-id-cell-link" href="?bucket={quote(bucket, safe="")}{filter_suffix}" target="_self">{_num(totals.get(bucket, 0))}</a></td>' for bucket in buckets]
            footer += [f'<td><a class="ret-id-cell-link" href="?matrix_total=1{filter_suffix}" target="_self">{_num(len(matrix_source))}</a></td>', f'<td>{_progress_cell(matrix_source["Progress %"].mean())}</td>']
            table_html = '''<style>
            .ret-id-heading{background:#173f70;color:white;text-align:center;font:800 13px Inter,Arial,sans-serif;border-radius:7px;padding:7px;margin:0 0 4px}
            .ret-id-scroll{width:100%;overflow-x:auto;border:1px solid #c6d6e6;border-radius:6px}
            .ret-id-table{border-collapse:collapse;width:100%;min-width:900px;font:600 10px Inter,Arial,sans-serif;color:#17406b}
            .ret-id-table th{background:#e3edf7;color:#12395d;padding:5px 3px;border:1px solid #cbd9e8;text-align:center;white-space:normal}
            .ret-id-table td{border:1px solid #dbe5ee;padding:3px 5px;text-align:center}
            .ret-id-table tbody tr:nth-child(odd){background:#f0f5fa}.ret-id-table tbody tr:nth-child(even){background:#fff}
            .ret-id-table .ret-id-name{text-align:left;font-weight:750;min-width:150px}
            .ret-id-table a.ret-id-link, .ret-id-table a.ret-id-link:link, .ret-id-table a.ret-id-link:visited, .ret-id-table a.ret-id-link:hover, .ret-id-table a.ret-id-link:active {color:#17406b !important;text-decoration:none !important;font-family:"Inter",Arial,sans-serif !important;font-weight:700;display:block}.ret-id-table a.ret-id-link:hover{color:#087f91 !important}
            .ret-id-table a.ret-id-cell-link, .ret-id-table a.ret-id-cell-link:link, .ret-id-table a.ret-id-cell-link:visited, .ret-id-table a.ret-id-cell-link:hover {color:inherit !important;text-decoration:none !important;font-family:"Inter",Arial,sans-serif !important;font-weight:800;display:block}.ret-id-table a.ret-id-cell-link:hover{background:#dbeef5;border-radius:3px}
            .ret-id-table .ret-id-code2{color:#dc6500;font-weight:800}.ret-id-table .ret-id-alert{color:#cb2442;font-weight:800}
            .ret-id-table .ret-id-total{font-weight:850;background:#e4eef9}
            .ret-id-table tfoot td{background:#d4e5f6;font-weight:850;border-color:#779bbd}
            .ret-id-track{height:14px;min-width:65px;border-radius:5px;background:#e1e7ee;position:relative;overflow:hidden}
            .ret-id-track>div{height:100%;border-radius:5px}.ret-id-track span{position:absolute;inset:0;text-align:center;color:#fff;font-weight:800;text-shadow:0 1px 2px #34495e;line-height:14px}
            .ret-id-na{color:#77899b}
            </style>'''
            table_html += '<div class="ret-id-scroll"><table class="ret-id-table"><thead><tr>'
            table_html += ''.join(f'<th>{_escape(h)}</th>' for h in headings)
            table_html += '</tr></thead><tbody>' + ''.join(html_rows) + '</tbody><tfoot><tr>' + ''.join(footer) + '</tr></tfoot></table></div>'
            st.markdown(table_html, unsafe_allow_html=True)
