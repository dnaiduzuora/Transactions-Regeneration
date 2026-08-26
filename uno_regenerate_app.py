#!/usr/bin/env python3
"""
Zuora UNO Regenerate - Streamlit front end for uno_regenerate_skill.sh
======================================================================

A browser UI for the shell skill: you paste the Base URL, Client ID and Client
Secret, drop in the Excel file, preview what will be sent, then run and watch
the log stream live.

Run it:
    pip3 install streamlit
    streamlit run uno_regenerate_app.py

CREDENTIAL HANDLING (by design, per request: never saved)
  * The three credential fields live only in Streamlit's in-memory session for
    the life of the browser tab. Nothing is written to disk, no profile file is
    created or read, and no cookie or cache holds them.
  * They are handed to the shell script through the child process ENVIRONMENT,
    never as command-line arguments - so they cannot show up in `ps` output.
  * The Client Secret is masked in the form and redacted from the log view and
    from any log you download.
  * Closing or reloading the tab clears them. There is deliberately no
    "remember me".

The heavy lifting stays in uno_regenerate_skill.sh - this file only builds the
command, streams the output, and summarizes the result.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from datetime import datetime
from pathlib import Path

import streamlit as st

APP_TITLE = "Zuora UNO Regenerate"
DEFAULT_SCRIPT_NAME = "uno_regenerate_skill.sh"
LOG_TAIL_LINES = 600          # lines kept in the live view (full log still downloadable)

# Canonical document types the shell script understands.
KNOWN_TYPES = {
    "subscription": "Subscription", "sub": "Subscription", "subscriptions": "Subscription",
    "invoice": "Invoice", "inv": "Invoice", "invoices": "Invoice",
    "creditmemo": "CreditMemo", "cm": "CreditMemo", "credit": "CreditMemo",
    "creditmemos": "CreditMemo",
    "debitmemo": "DebitMemo", "dm": "DebitMemo", "debit": "DebitMemo",
    "debitmemos": "DebitMemo",
}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def norm(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def find_script() -> Path | None:
    """Locate uno_regenerate_skill.sh next to this file, then on PATH."""
    here = Path(__file__).resolve().parent
    candidate = here / DEFAULT_SCRIPT_NAME
    if candidate.is_file():
        return candidate
    which = shutil.which(DEFAULT_SCRIPT_NAME)
    return Path(which) if which else None


def looks_like_production(base_url: str) -> bool:
    """Mirror of the shell script's production heuristic."""
    host = re.sub(r"^https?://", "", (base_url or "").strip()).split("/")[0].lower()
    if not host or host.startswith(("127.0.0.1", "localhost")):
        return False
    return not any(m in host for m in ("test", "sandbox", "dev", "staging", "stage", "uat"))


def redact(text: str, secret: str) -> str:
    """Strip the client secret from anything we display or hand back."""
    if secret and len(secret) >= 4:
        text = text.replace(secret, "••••••••")
    return text


def preview_workbook(path: Path, sheet: str, header_row: int, dedupe: bool):
    """
    Parse the workbook the same way the shell script does, so the UI can show
    what WOULD be sent before anything is sent. Returns (counts, problems, note).
    """
    try:
        import openpyxl  # noqa
    except ImportError:
        return None, [], "openpyxl not installed - preview unavailable (the run itself still works)."

    import openpyxl
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:  # unreadable / not a real xlsx
        return None, [f"Could not read the workbook: {exc}"], None

    if sheet:
        match = {norm(n): n for n in wb.sheetnames}.get(norm(sheet))
        if not match:
            return None, [f"Worksheet {sheet!r} not found. Available: {', '.join(wb.sheetnames)}"], None
        ws = wb[match]
    else:
        ws = wb.worksheets[0]

    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    if len(rows) < header_row:
        return None, [f"Sheet has only {len(rows)} row(s); header row is set to {header_row}."], None

    header = rows[header_row - 1]
    hmap = {}
    for i, h in enumerate(header):
        k = norm(h)
        if k and k not in hmap:
            hmap[k] = i

    i_type = next((hmap[k] for k in ("documenttype", "type", "doctype", "objecttype") if k in hmap), None)
    i_num = next((hmap[k] for k in ("documentnumber", "number", "docnumber", "documentno") if k in hmap), None)
    if i_type is None or i_num is None:
        return None, [
            "Expected a 'Document Type' column and a 'Document Number' column.",
            "Found: " + ", ".join(repr(h) for h in header if h is not None),
        ], None

    counts = Counter()
    unknown = Counter()
    incomplete = 0
    seen = set()
    dupes = 0

    for row in rows[header_row:]:
        raw_t = row[i_type] if i_type < len(row) else None
        raw_n = row[i_num] if i_num < len(row) else None

        def clean(v):
            if v is None:
                return ""
            if isinstance(v, float) and v.is_integer():
                v = int(v)
            s = str(v).strip()
            return "" if s.lower() in ("", "none", "nan", "null", "n/a", "-") else s

        t, n = clean(raw_t), clean(raw_n)
        if not t and not n:
            continue
        if not t or not n:
            incomplete += 1
            continue
        kind = KNOWN_TYPES.get(norm(re.sub(r"^standalone[\s_-]*", "", t, flags=re.I)))
        if kind is None:
            unknown[t] += 1
            continue
        if dedupe:
            if (kind, n) in seen:
                dupes += 1
                continue
            seen.add((kind, n))
        counts[kind] += 1

    problems = []
    if unknown:
        problems.append(
            "Unrecognized Document Type value(s) will be SKIPPED: "
            + ", ".join(f"{k!r} ({v} row{'s' if v > 1 else ''})" for k, v in unknown.most_common())
        )
    if incomplete:
        problems.append(f"{incomplete} row(s) have a type without a number, or vice versa - these are skipped.")

    note = f"{dupes} duplicate row(s) collapsed by de-duplication." if dupes else None
    return counts, problems, note


def parse_summary(log: str) -> dict:
    """Pull the per-type Attempted/Succeeded/Failed table out of the script log."""
    out = {}
    for kind in ("Subscription", "Invoice", "CreditMemo", "DebitMemo", "TOTAL"):
        m = re.search(rf"^\s+{kind}\s+(\d+)\s+(\d+)\s+(\d+)\s*$", log, re.M)
        if m:
            out[kind] = tuple(int(g) for g in m.groups())
    return out


# ---------------------------------------------------------------------------
# Page
# ---------------------------------------------------------------------------
st.set_page_config(page_title=APP_TITLE, page_icon="🔁", layout="wide")

st.title(APP_TITLE)
st.caption(
    "Regenerates UNO booking and billing transactions from a two-column Excel file "
    "(`Document Type`, `Document Number`). The Document Type decides the endpoint and the request body."
)

script_path = find_script()
if script_path is None:
    st.error(
        f"Could not find **{DEFAULT_SCRIPT_NAME}**. Put it in the same folder as this app "
        f"(`{Path(__file__).resolve().parent}`) and reload."
    )
    st.stop()
if not os.access(script_path, os.X_OK):
    st.warning(f"`{script_path.name}` is not executable. Run: `chmod +x \"{script_path}\"`")

if "log" not in st.session_state:
    st.session_state.log = ""
if "running" not in st.session_state:
    st.session_state.running = False

# ---------------------------------------------------------------------------
# Sidebar - connection + options
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("Connection")
    st.caption("Not saved anywhere. Cleared when you close or reload this tab.")

    base_url = st.text_input(
        "Base URL  ·  ZUORA_BASE_URL",
        value="",
        placeholder="https://rest.test.zuora.com",
        help="Tenant REST base URL — passed to the script as ZUORA_BASE_URL. "
             "A trailing slash is fine. The endpoint paths are appended automatically, "
             "so you never type the full endpoint URL.",
    ).strip()
    client_id = st.text_input(
        "Client ID  ·  ZUORA_CLIENT_ID", value="", type="password",
        help="Passed to the script as ZUORA_CLIENT_ID.",
    ).strip()
    client_secret = st.text_input(
        "Client Secret  ·  ZUORA_CLIENT_SECRET", value="", type="password",
        help="Passed to the script as ZUORA_CLIENT_SECRET.",
    ).strip()

    if base_url and not re.match(r"^https?://", base_url):
        st.warning("Base URL should start with `http://` or `https://`.")

    is_prod = looks_like_production(base_url) if base_url else False
    if is_prod:
        st.error("This URL looks like **PRODUCTION**.")

    st.divider()
    st.header("Run options")
    dry_run = st.checkbox(
        "Dry run (no API calls)", value=True,
        help="Parses the file and shows every endpoint and JSON body that would be sent. "
             "No authentication happens.",
    )
    dedupe = st.checkbox(
        "De-duplicate repeated rows", value=True,
        help="Collapse identical (type, number) pairs so the same object is not sent twice.",
    )
    delay = st.number_input(
        "Delay between calls (seconds)", min_value=0.0, max_value=10.0, value=0.25, step=0.05,
        help="Paces the run to stay clear of API rate limits.",
    )
    stop_on_error = st.checkbox("Stop at first failure", value=False)
    ignore_unknown = st.checkbox(
        "Treat unrecognized types as non-fatal", value=False,
        help="By default, rows with an unrecognized Document Type are skipped AND the run "
             "exits non-zero so they cannot pass unnoticed.",
    )

    with st.expander("Advanced"):
        sheet = st.text_input("Worksheet name", value="", placeholder="first sheet").strip()
        header_row = int(st.number_input("Header row", min_value=1, max_value=100, value=1))
        remigrate = st.text_input(
            "reMigrate value", value="true",
            help="Query parameter on both regenerate endpoints. Leave empty to omit it.",
        ).strip()
        booking_url = st.text_input(
            "Booking endpoint", value="", placeholder="/v1/uno-regenerate/booking-transaction"
        ).strip()
        billing_url = st.text_input(
            "Billing endpoint", value="", placeholder="/v1/uno-regenerate/billing-transaction"
        ).strip()
        token_url = st.text_input("Token endpoint", value="", placeholder="/oauth/token").strip()

# ---------------------------------------------------------------------------
# Main - file, preview, run
# ---------------------------------------------------------------------------
st.subheader("1. Input file")
upload = st.file_uploader(
    "Excel workbook (.xlsx / .xlsm)", type=["xlsx", "xlsm"],
    help="Needs a 'Document Type' column and a 'Document Number' column.",
)

tmp_path = None
if upload is not None:
    tmp_dir = Path(tempfile.mkdtemp(prefix="uno_app_"))
    tmp_path = tmp_dir / upload.name
    tmp_path.write_bytes(upload.getbuffer())

    st.subheader("2. Preview")
    counts, problems, note = preview_workbook(tmp_path, sheet, header_row, dedupe)

    if counts is None:
        for p in problems:
            st.error(p)
        if note:
            st.info(note)
    else:
        total = sum(counts.values())
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Subscriptions", counts.get("Subscription", 0))
        c2.metric("Invoices", counts.get("Invoice", 0))
        c3.metric("Credit Memos", counts.get("CreditMemo", 0))
        c4.metric("Debit Memos", counts.get("DebitMemo", 0))
        c5.metric("Total calls", total)

        if counts.get("Subscription"):
            st.caption(
                f"{counts['Subscription']} booking call(s) to the booking endpoint; "
                f"{total - counts['Subscription']} billing call(s) to the billing endpoint."
            )
        for p in problems:
            st.warning(p)
        if note:
            st.caption(note)
        if total == 0:
            st.error("Nothing to send - no usable rows found.")

st.subheader("3. Run")

# Gate: everything needed before a live run.
missing = []
if not base_url:
    missing.append("Base URL")
if not dry_run and not client_id:
    missing.append("Client ID")
if not dry_run and not client_secret:
    missing.append("Client Secret")
if upload is None:
    missing.append("Excel file")

prod_ack = True
if is_prod and not dry_run:
    prod_ack = st.checkbox(
        "I confirm I want to send LIVE calls to this production tenant.",
        value=False,
    )
    st.caption(
        "The shell script normally asks for typed confirmation on a production target. "
        "Ticking this passes --yes, since a browser session has no terminal to prompt in."
    )

can_run = not missing and prod_ack and not st.session_state.running
if missing:
    st.info("Still needed: " + ", ".join(missing))

col_run, col_clear = st.columns([1, 6])
run_clicked = col_run.button(
    "Dry run" if dry_run else "Run live",
    type="primary", disabled=not can_run, use_container_width=True,
)
if col_clear.button("Clear log"):
    st.session_state.log = ""

# ---------------------------------------------------------------------------
# Execute
# ---------------------------------------------------------------------------
if run_clicked and tmp_path is not None:
    cmd = ["bash", str(script_path), str(tmp_path)]

    if dry_run:
        cmd.append("--dry-run")
    if not dedupe:
        cmd.append("--no-dedupe")
    if stop_on_error:
        cmd.append("--stop-on-error")
    if ignore_unknown:
        cmd.append("--ignore-unknown-types")
    if delay and not dry_run:
        cmd += ["--delay", str(delay)]
    if sheet:
        cmd += ["--sheet", sheet]
    if header_row != 1:
        cmd += ["--header-row", str(header_row)]
    if booking_url:
        cmd += ["--booking-url", booking_url]
    if billing_url:
        cmd += ["--billing-url", billing_url]
    if token_url:
        cmd += ["--token-url", token_url]
    cmd += ["--remigrate", remigrate]
    if is_prod and not dry_run:
        cmd.append("--yes")          # confirmed via the checkbox above

    # Credentials go through the environment, never argv (so they stay out of `ps`).
    env = dict(os.environ)
    env["ZUORA_BASE_URL"] = base_url
    env["ZUORA_CLIENT_ID"] = client_id
    env["ZUORA_CLIENT_SECRET"] = client_secret
    env.pop("ZUORA_BOOKING_ENDPOINT", None)
    env.pop("ZUORA_BILLING_ENDPOINT", None)
    env.pop("ZUORA_TOKEN_ENDPOINT", None)
    env.pop("ZUORA_REMIGRATE", None)
    env["PYTHONUNBUFFERED"] = "1"

    st.session_state.running = True
    started = datetime.now()

    shown_cmd = " ".join(
        f'"{c}"' if " " in c else c for c in cmd
    )
    st.caption(f"`{shown_cmd}`  (credentials passed via environment, not shown)")

    log_box = st.empty()
    lines: list[str] = []
    rc = None

    try:
        proc = subprocess.Popen(
            cmd, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, bufsize=1, stdin=subprocess.DEVNULL,
        )
        with st.spinner("Dry run in progress…" if dry_run else "Sending regenerate calls…"):
            assert proc.stdout is not None
            for raw in proc.stdout:
                lines.append(redact(raw.rstrip("\n"), client_secret))
                log_box.code("\n".join(lines[-LOG_TAIL_LINES:]), language="log")
            rc = proc.wait()
    except FileNotFoundError:
        st.error("`bash` not found. This app needs a Unix-like shell (macOS or Linux).")
    except Exception as exc:  # noqa: BLE001
        st.error(f"Failed to run the script: {exc}")
    finally:
        st.session_state.running = False

    full_log = "\n".join(lines)
    st.session_state.log = full_log
    elapsed = (datetime.now() - started).total_seconds()

    if rc == 0:
        st.success(f"Finished cleanly in {elapsed:.1f}s (exit 0).")
    elif rc == 1:
        st.error(f"Finished in {elapsed:.1f}s with failures or skipped rows (exit 1). See the log.")
    elif rc == 2:
        st.error(f"Stopped before/while starting (exit 2) - usage, credentials or parsing problem.")
    elif rc is not None:
        st.error(f"Script exited {rc} after {elapsed:.1f}s.")

    summary = parse_summary(full_log)
    if summary:
        st.subheader("Result")
        rows = []
        for kind in ("Subscription", "Invoice", "CreditMemo", "DebitMemo", "TOTAL"):
            if kind in summary:
                a, s, f = summary[kind]
                rows.append({"Document Type": kind, "Attempted": a, "Succeeded": s, "Failed": f})
        st.dataframe(rows, hide_index=True, use_container_width=True)

    if full_log:
        st.download_button(
            "Download log",
            data=full_log,
            file_name=f"uno_regen_{started:%Y%m%d_%H%M%S}.log",
            mime="text/plain",
        )

    # Remove the uploaded copy; credentials were never written anywhere.
    try:
        shutil.rmtree(tmp_path.parent, ignore_errors=True)
    except Exception:  # noqa: BLE001
        pass

elif st.session_state.log:
    st.subheader("Last run")
    st.code(st.session_state.log[-40000:], language="log")

with st.expander("How this works / security notes"):
    st.markdown(
        f"""
**This app is a front end only.** All logic lives in `{script_path.name}`; the app builds the
command line, streams the output, and parses the summary.

**Credentials**
- Held in the browser session's memory for this tab only. Never written to disk, no profile
  file is read or created, nothing cached.
- Passed to the script through the child process **environment**, not as command-line
  arguments, so they do not appear in `ps` output.
- The Client Secret is masked in the form and redacted from the log view and downloaded log.
- Reloading or closing the tab clears all three.

**Routing** — decided entirely by the `Document Type` column:

| Document Type | Endpoint | Body |
|---|---|---|
| `Subscription` | booking | `{{"type":"Subscription","subscriptionName":"…"}}` |
| `Invoice` | billing | `{{"type":"Invoice","number":"…"}}` |
| `CreditMemo` | billing | `{{"type":"CreditMemo","number":"…"}}` |
| `DebitMemo` | billing | `{{"type":"DebitMemo","number":"…"}}` |

**Production** — a base URL with no `test`/`sandbox`/`dev`/`staging`/`uat` marker is treated as
production. The terminal script asks for typed confirmation; a browser has no terminal, so the
app requires the explicit checkbox instead and then passes `--yes`.

**Uploaded file** — copied to a temporary folder for the run and deleted afterwards.

**Run it on the machine that should make the calls.** Streamlit serves on `localhost` by
default; do not expose this app on a shared network, since anyone reaching it could submit
runs against whatever tenant they enter.
"""
    )
