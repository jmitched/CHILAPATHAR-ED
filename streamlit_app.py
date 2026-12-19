"""Streamlit entry point for the Chilapathar ED tabbed dashboard.

The original Flask dashboard UI is reused from index.html. All data is fetched
in Python by backend.py and embedded into the HTML component, so the page works
from any browser that can reach the Streamlit server (including Android).
"""

from __future__ import annotations
import base64 as _b64

import base64
import gzip
import inspect
import json
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FutureTimeout
from datetime import datetime, timezone
from pathlib import Path

import streamlit as st

import backend

HERE = Path(__file__).resolve().parent
PROGRESS_PATH = HERE / "progress_shim.js"
PROGRESS_SHIM = ""
if PROGRESS_PATH.exists():
    PROGRESS_SHIM = "<script>\n" + PROGRESS_PATH.read_text(encoding="utf-8") + "\n</script>\n"

st.set_page_config(
    page_title="CHILAPATHAR ED",
    page_icon="ED",
    layout="wide",
    initial_sidebar_state="expanded",
)


SNAPSHOT = HERE / "dashboard_snapshot.json.gz"

# Older deployed copies still have backend.build_data(force) without quick mode.
FAST_REFRESH_AVAILABLE = "quick" in inspect.signature(backend.build_data).parameters

# The embedded dashboard injects the chrome-control script into the parent
# document, because Streamlit removes <script> tags passed to st.html().
CHROME = """
<style>
html:not(.ed-admin) [data-testid="stSidebar"],
html:not(.ed-admin) [data-testid="stHeader"],
html:not(.ed-admin) [data-testid="stMainMenu"],
html:not(.ed-admin) [data-testid="stMainMenuPopover"],
html:not(.ed-admin) [data-testid="stToolbar"],
html:not(.ed-admin) [data-testid="stDecoration"],
html:not(.ed-admin) [data-testid="stStatusWidget"],
html:not(.ed-admin) [data-testid="stDeployButton"],
html:not(.ed-admin) [data-testid="stBottom"],
html:not(.ed-admin) [data-testid="stCaptionContainer"],
html:not(.ed-admin) [data-testid="stSidebarCollapsedControl"],
html:not(.ed-admin) [data-testid="stSidebarExpandButton"],
html:not(.ed-admin) [data-testid="stSidebarNav"],
html:not(.ed-admin) [data-testid="stAppMenu"],
html:not(.ed-admin) [data-testid="stAppDeployButton"],
html:not(.ed-admin) [aria-label*="menu" i],
html:not(.ed-admin) [aria-label*="deploy" i],
html:not(.ed-admin) [title*="menu" i],
html:not(.ed-admin) [title*="deploy" i],
html:not(.ed-admin) [title*="created by" i],
html:not(.ed-admin) [aria-label*="created by" i],
html:not(.ed-admin) [data-testid="appCreatorAvatar"],
html:not(.ed-admin) [class*="viewerBadge"],
html:not(.ed-admin) [class*="profileContainer"],
html:not(.ed-admin) [class*="profilePreview"],
html:not(.ed-admin) [class*="profileImage"],
button[data-testid="stBaseButton-secondary"]{display:none!important}
html:not(.ed-admin) [data-testid="stMain"]{margin-left:0!important;padding-left:0!important}
[data-testid="stMainBlockContainer"]{padding-top:0!important;padding-bottom:0!important}
[data-testid="stIFrame"]{width:100%!important;display:block}
</style>
"""
st.html(CHROME)

# The embedded dashboard iframe polls this marker to learn when a live refresh
# has actually finished. st.html() strips <script> tags, but static HTML stays.
refresh_marker = st.empty()
REFRESH_MARKER_DONE = '<div id="edRefreshMarker" data-ed-refresh-state="done" style="display:none"></div>'
REFRESH_MARKER_RUNNING = '<div id="edRefreshMarker" data-ed-refresh-state="running" style="display:none"></div>'
refresh_marker.html(REFRESH_MARKER_DONE)


def refresh_toast(message: str) -> None:
    """Notify without adding a layout-shifting banner above the component."""
    try:
        st.toast(message, icon="⚠️")
    except Exception:
        pass


def live_build_data():
    """Call the fastest build_data supported by the deployed backend.py."""
    if FAST_REFRESH_AVAILABLE:
        return backend.build_data(force=False, quick=True)
    return backend.build_data(False)


def load_snapshot():
    """Fast path: read the bundled compressed snapshot — no network at all."""
    if SNAPSHOT.exists():
        with gzip.GzipFile(filename=str(SNAPSHOT), mode="rb") as f:
            return json.loads(f.read().decode("utf-8"))

    # Fallback for a folder that has a local cache but no bundled snapshot.
    cached = HERE / "cache" / "dashboard_data.json"
    if cached.exists():
        return json.loads(cached.read_text(encoding="utf-8"))

    raise FileNotFoundError("No local dashboard snapshot is available.")


def save_snapshot(data):
    """Rewrite the bundled snapshot after a live refresh."""
    raw = json.dumps(data, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    tmp = str(SNAPSHOT) + ".tmp"
    with gzip.GzipFile(filename=tmp, mode="wb", compresslevel=9, mtime=0) as f:
        f.write(raw)
    Path(tmp).replace(SNAPSHOT)


def has_revenue(data):
    perf = (data or {}).get("perf") or {}
    return any(perf.get(esd) for esd in getattr(backend, "ESDS", ("CHILAPATHAR", "JONAI")))


STRUCTURE_CHECK_SECONDS = 30 * 60


def snapshot_age_seconds(data):
    """Age of the snapshot, used to decide whether to probe Drive for changes."""
    try:
        generated = datetime.fromisoformat(str((data or {}).get("generated_at", "")))
    except (TypeError, ValueError):
        return float("inf")
    if generated.tzinfo is None:
        generated = generated.replace(tzinfo=timezone.utc)
    return max((datetime.now(timezone.utc) - generated).total_seconds(), 0.0)


def structure_changed(data):
    """Cheaply compare the live Drive tree with the sources in the snapshot.

    Only folder listings are fetched, so discovering a new year/month folder
    (for example ``2027``) does not require downloading its files first.
    """
    known = {str(s.get("id")) for s in (data.get("sources") or []) if s.get("id")}
    for group in backend.discover().values():
        for file_id, _name, _esd in group:
            if file_id not in known:
                return True
    try:
        live_dates = {entry["date"] for entry in backend.daily_sources()}
        known_dates = set((data.get("daily_dates") or {}).keys())
        if live_dates - known_dates:
            return True
    except Exception:
        pass
    return False


@st.cache_resource(show_spinner="Loading dashboard snapshot…", ttl=15 * 60)
def get_data():
    """Load instantly from the bundled snapshot; self-heal when Drive changes."""
    try:
        data = load_snapshot()
        if not has_revenue(data):
            raise ValueError("Snapshot has no revenue rows")
        if "pending_service" not in data:
            raise ValueError("Snapshot predates the pending service connection data")
    except Exception:
        # Missing snapshot or a stale snapshot without revenue: build from Drive.
        data = backend.build_data(force=False)
        try:
            save_snapshot(data)
        except Exception:
            pass  # read-only filesystem: in-memory cache still works
        return data

    # Self-heal only when antitheft/arrear is missing. (Manual Refresh rebuilds it.)
    aa = data.get("antitheft_arrear")
    if not isinstance(aa, dict) or not aa.get("months"):
        try:
            data["antitheft_arrear"] = backend.parse_antitheft_arrear()
            try:
                save_snapshot(data)
            except Exception:
                pass
        except Exception:
            data.setdefault("antitheft_arrear", {"months": [], "source_folder_id": getattr(backend, "F_ANTITHEFT", "")})

    # Existing snapshots still need to notice a new year folder or month. Probe
    # the folder tree at most every 30 minutes; never lose a good snapshot when
    # the network is temporarily unavailable.
    if snapshot_age_seconds(data) >= STRUCTURE_CHECK_SECONDS:
        try:
            if structure_changed(data):
                fresh = live_build_data()
                if has_revenue(fresh) or not has_revenue(data):
                    data = fresh
                    try:
                        save_snapshot(fresh)
                    except Exception:
                        pass
        except Exception:
            pass
    return data


_EMBED_CACHE = {"key": None, "html": None}


def embedded_html(data) -> str:
    """Build the dashboard HTML once per snapshot; reruns reuse the same string."""
    aa = (data or {}).get("antitheft_arrear") or {}
    key = "|".join([
        str((data or {}).get("generated_at", "")),
        str(len(aa.get("months") or [])),
        str(len((data or {}).get("pending_service") or {})),
    ])
    if _EMBED_CACHE["key"] != key or _EMBED_CACHE["html"] is None:
        _EMBED_CACHE["html"] = build_embedded_html(data)
        _EMBED_CACHE["key"] = key
    return _EMBED_CACHE["html"]


def build_embedded_html(data) -> str:
    """Inject a compressed payload and a small fetch shim into the dashboard UI."""
    html = (HERE / "index.html").read_text(encoding="utf-8")
    # Embed logo for srcdoc (relative path won't resolve inside component iframe).
    logo_path = HERE / "apdcl_logo.png"
    if logo_path.exists():
        logo_b64 = base64.b64encode(logo_path.read_bytes()).decode("ascii")
        html = html.replace('src="apdcl_logo.png"', 'src="data:image/png;base64,' + logo_b64 + '"', 1)
    # Note: export uses built-in SpreadsheetML XML (xlsDownload), not SheetJS.
    raw = json.dumps(data, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    payload = base64.b64encode(gzip.compress(raw, compresslevel=6, mtime=0)).decode("ascii")

    shim = """__PROGRESS_SHIM__<script>
window.__PAYLOAD_GZ__ = "__PAYLOAD__";
(function () {
  var P = window.__EDProgress;
  if (P) P.show('Loading dashboard data…', 3000);

  // srcdoc iframes cannot rewrite their URL; make setTab() harmless there.
  try {
    const replace = history.replaceState.bind(history);
    history.replaceState = function () {
      try { return replace.apply(history, arguments); } catch (e) { return null; }
    };
  } catch (e) {}

  const decode = async function () {
    const bin = atob(window.__PAYLOAD_GZ__);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    if (typeof DecompressionStream !== 'function') {
      throw new Error('Compressed data needs a modern browser (Chrome/Edge 80+, Firefox 113+, Safari 16.4+).');
    }
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
    const text = await new Response(stream).text();
    const parsed = JSON.parse(text);
    window.__EMBEDDED_DATA__ = parsed;
    return parsed;
  };
  window.__DATA_PROMISE__ = decode().then(function (data) {
    if (P) P.hide();
    return data;
  }).catch(function (e) {
    console.error(e);
    if (P) P.hide();
    throw e;
  });

  const realFetch = window.fetch ? window.fetch.bind(window) : null;
  window.fetch = function (url, options) {
    const s = String(url || '');
    if (s.indexOf('/api/data') === 0) {
      return window.__DATA_PROMISE__.then(function (data) {
        if (P) P.hide();
        return {
          status: 200, ok: true,
          json: async () => data,
          text: async () => JSON.stringify(data)
        };
      });
    }
    if (s.indexOf('/api/refresh') === 0) {
      var refreshActive = false;
      var sawRunning = false;
      var pollTimer = null;
      const finishRefresh = function () {
        if (!refreshActive) return;
        refreshActive = false;
        if (pollTimer !== null) clearInterval(pollTimer);
        if (P) {
          P.release();
          P.set('Dashboard updated', 100);
          P.hide();
        }
      };
      if (P) {
        P.hold();
        P.show('Fetching from Google Drive…', 20000);
        refreshActive = true;
        const host = (window.parent && window.parent.document) ? window.parent : window;
        pollTimer = setInterval(function () {
          try {
            const marker = host.document.getElementById('edRefreshMarker');
            const state = marker && marker.getAttribute('data-ed-refresh-state');
            if (state === 'running') sawRunning = true;
            if (sawRunning && state === 'done') finishRefresh();
          } catch (e) {}
        }, 300);
        setTimeout(finishRefresh, 245000);
      }
      // The iframe cannot navigate its Streamlit parent, but it can click the
      // same-origin refresh button in the sidebar. Keep that helper hidden.
      try {
        const host = (window.parent && window.parent.document) ? window.parent : window;
        const buttons = Array.from(host.document.querySelectorAll('button'));
        const helper = buttons.find(b =>
          (b.innerText || b.textContent || '').indexOf('Refresh data (live)') >= 0);
        if (helper) helper.click();
        else {
          console.error('Streamlit refresh helper button not found');
          finishRefresh();
        }
      } catch (e) {
        console.error(e);
        finishRefresh();
      }
      return Promise.resolve({
        status: 200, ok: true,
        json: async () => ({ok: true}),
        text: async () => '{}'
      });
    }
    if (s.indexOf('/api/health') === 0) {
      return Promise.resolve({
        status: 200, ok: true,
        json: async () => ({ok: true}),
        text: async () => '{}'
      });
    }
    return realFetch ? realFetch(url, options) : Promise.reject(new Error('fetch unavailable'));
  };
})();
</script>
""".replace("__PAYLOAD__", payload).replace("__PROGRESS_SHIM__", PROGRESS_SHIM)

    return html.replace("</head>", shim + "</head>", 1)


HEIGHT = 1000  # the parent script auto-fits the embedded panel to the viewport

# Hidden helper: the header Refresh button clicks this same-origin Streamlit
# widget from inside the component iframe. It is hidden by CHROME.
refresh_clicked = st.button("↻ Refresh data (live)", key="live_refresh")

if refresh_clicked:
    # Check Drive for changes and download only what changed. Never force a
    # full re-download from the UI; that can take many minutes.
    refresh_marker.html(REFRESH_MARKER_RUNNING)
    # Do not render a Streamlit banner here: it shifts the embedded iframe
    # down, and the fitted iframe height then becomes smaller after refresh.
    # Progress stays inside the dashboard progress bar.
    executor = ThreadPoolExecutor(max_workers=1)
    future = executor.submit(live_build_data)
    try:
        fresh = future.result(timeout=240)
    except FutureTimeout:
        refresh_marker.html(REFRESH_MARKER_DONE)
        refresh_toast("Refresh timed out after 4 minutes. Keeping the existing data.")
        executor.shutdown(wait=False, cancel_futures=True)
    except Exception as exc:
        refresh_marker.html(REFRESH_MARKER_DONE)
        refresh_toast(f"Refresh failed: {exc}. Showing the existing snapshot.")
        executor.shutdown(wait=False, cancel_futures=True)
    else:
        executor.shutdown(wait=False, cancel_futures=True)
        previous = None
        try:
            previous = load_snapshot()
        except Exception:
            pass
        if not has_revenue(fresh) and previous and has_revenue(previous):
            # A transient Drive/parse problem must not replace a good snapshot
            # with an empty one.
            refresh_marker.html(REFRESH_MARKER_DONE)
            refresh_toast("Refresh returned no revenue rows. Keeping the existing snapshot.")
        else:
            try:
                save_snapshot(fresh)
                st.session_state.pop("_live_payload", None)
            except Exception:
                # Read-only filesystem: keep the refreshed payload in this
                # session so the dashboard still shows the new data.
                st.session_state["_live_payload"] = fresh
            st.cache_resource.clear()
            refresh_marker.html(REFRESH_MARKER_DONE)
        # Continue in this run so the marker reaches the iframe before the
        # component is replaced with the refreshed payload.

try:
    data = get_data()
    live = st.session_state.get("_live_payload")
    if live is not None:
        data = live
except Exception as exc:
    st.error(
        "Unable to load dashboard data. Check that Google Drive is reachable "
        "and that this folder can create its `cache` directory."
    )
    st.exception(exc)
    st.stop()

notice = data.get("_streamlit_notice")
if notice:
    st.warning(notice)

generated = data.get("generated_at")
st.caption("Data generated: " + (generated if generated else "unknown"))

st.components.v1.html(embedded_html(data), height=HEIGHT, scrolling=True)
