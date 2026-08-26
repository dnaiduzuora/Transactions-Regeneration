#!/usr/bin/env bash
#
# uno_regenerate_skill.sh
# ---------------------------------------------------------------------------
# Regenerate Zuora UNO booking + billing transactions from a two-column Excel
# workbook.
#
# EXPECTED INPUT (this is the ONLY supported layout):
#
#     | Document Type | Document Number |
#     |---------------|-----------------|
#     | Subscription  | A-S00000747     |
#     | Invoice       | INV00000248     |
#     | CreditMemo    | CM00000606      |
#     | DebitMemo     | DM00000027      |
#
# The "Document Type" column alone decides which endpoint is called and which
# JSON body is sent:
#
#   Subscription -> POST <booking-url>   {"type":"Subscription","subscriptionName":"<number>"}
#   Invoice      -> POST <billing-url>   {"type":"Invoice","number":"<number>"}
#   CreditMemo   -> POST <billing-url>   {"type":"CreditMemo","number":"<number>"}
#   DebitMemo    -> POST <billing-url>   {"type":"DebitMemo","number":"<number>"}
#
# Usage:   ./uno_regenerate_skill.sh "Output File.xlsx" [options]
# Help:    ./uno_regenerate_skill.sh --help
#
# External dependencies (checked at runtime):
#   * curl    - all HTTP calls
#   * python3 - (a) converts the .xlsx into a normalized TSV manifest that Bash
#                   can loop over (uses openpyxl; falls back to a pure-stdlib
#                   OOXML reader if openpyxl is not installed)
#               (b) parses the OAuth token JSON response (so jq is NOT required)
#
# Written for bash 3.2+ so it runs on stock macOS as well as Linux.
# ---------------------------------------------------------------------------

set -euo pipefail

# ===========================================================================
# CONFIGURABLE COLUMN NAMES  (edit here, or export the same variable name)
# ===========================================================================
# Header matching is case-insensitive and ignores spaces/punctuation, so
# "Document Type", "document type" and "DocumentType" all match.
DOC_TYPE_COL="${DOC_TYPE_COL:-Document Type}"
DOC_NUMBER_COL="${DOC_NUMBER_COL:-Document Number}"

# Extra header names accepted as fallbacks, comma-separated. Only used if the
# primary name above is not present in the sheet.
DOC_TYPE_COL_ALT="${DOC_TYPE_COL_ALT:-Type,DocType,Object Type}"
DOC_NUMBER_COL_ALT="${DOC_NUMBER_COL_ALT:-Number,DocNumber,Document No,Invoice/Debit Memo/Credit Memo Number}"

# Worksheet to read. Empty = first/active sheet. Override with --sheet.
SHEET_NAME="${SHEET_NAME:-}"

# Header row number (1-based) within the sheet.
HEADER_ROW="${HEADER_ROW:-1}"

# ===========================================================================
# ENDPOINTS  (all overridable on the command line - see --help)
# ===========================================================================
# Each may be given as an ABSOLUTE URL (https://host/path) or as a PATH that is
# appended to the base URL, so the base URL is never hardcoded.
BOOKING_ENDPOINT="${ZUORA_BOOKING_ENDPOINT:-/v1/uno-regenerate/booking-transaction}"
BILLING_ENDPOINT="${ZUORA_BILLING_ENDPOINT:-/v1/uno-regenerate/billing-transaction}"
TOKEN_ENDPOINT="${ZUORA_TOKEN_ENDPOINT:-/oauth/token}"

# Value of the reMigrate query parameter appended to both regenerate endpoints.
# Ignored if an endpoint override already carries its own query string.
REMIGRATE="${ZUORA_REMIGRATE:-true}"

# Base URL override (empty = take it from $ZUORA_BASE_URL).
BASE_URL_OVERRIDE=""

# ===========================================================================
# PROFILES  (run against many tenants/systems without retyping URLs)
# ===========================================================================
# A profile file holds one named block per system, e.g.
#
#     [test]
#     base_url      = https://rest.test.zuora.com
#     client_id     = xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
#     client_secret = ••••••••
#
#     [prod]
#     base_url      = https://rest.zuora.com
#     client_id     = ...
#     client_secret = ...
#     production    = true      # forces the live-run confirmation prompt
#
# Then:  ./uno_regenerate_skill.sh input.xlsx --profile test
# Print a starter file with:  ./uno_regenerate_skill.sh --sample-config
#
# Searched in order (first match wins) unless --profile-file is given:
PROFILE_FILE_CANDIDATES=(
  "./uno_profiles.conf"
  "$HOME/.uno_regenerate/profiles.conf"
  "$HOME/.uno_profiles.conf"
)
PROFILE_NAME=""
PROFILE_FILE=""
LIST_PROFILES=0
SAMPLE_CONFIG=0

# ===========================================================================
# Defaults for CLI flags
# ===========================================================================
DRY_RUN=0
DEDUPE=1
SLEEP_BETWEEN="0"
CONNECT_TIMEOUT=30
MAX_TIME=300
RESP_EXCERPT=500          # chars of response body echoed on failure
STOP_ON_ERROR=0
IGNORE_UNKNOWN=0
ASSUME_YES=0

SCRIPT_NAME="$(basename "$0")"

# ===========================================================================
# Help
# ===========================================================================
usage() {
  cat <<EOF
$SCRIPT_NAME - regenerate Zuora UNO booking & billing transactions from Excel

USAGE
  $SCRIPT_NAME <input.xlsx> [options]

REQUIRED ARGUMENT
  <input.xlsx>            Path to the Excel workbook (.xlsx / .xlsm).

EXPECTED EXCEL STRUCTURE  (the only supported layout)
  Exactly two meaningful columns, identified by their header names:

      | $DOC_TYPE_COL | $DOC_NUMBER_COL |
      |---------------|-----------------|
      | Subscription  | A-S00000747     |
      | Invoice       | INV00000248     |
      | CreditMemo    | CM00000606      |
      | DebitMemo     | DM00000027      |

  Extra columns are ignored. Row order in the sheet does not matter. Rows with an
  empty number, or fully blank rows, are skipped silently.

  The $DOC_TYPE_COL value alone drives BOTH the endpoint and the request body.
  Accepted values are case-insensitive, ignore spaces/underscores/hyphens, and a
  leading "Standalone-" prefix is stripped:

    Subscription | Sub                       -> booking endpoint
    Invoice      | Inv                       -> billing endpoint
    CreditMemo   | Credit Memo | CM          -> billing endpoint
    DebitMemo    | Debit Memo  | DM           -> billing endpoint

  Any other value is reported row-by-row and skipped (see --ignore-unknown-types).

  Header names are configurable at the top of the script or via the environment:
      DOC_TYPE_COL="Type" DOC_NUMBER_COL="Number" ./$SCRIPT_NAME input.xlsx

REQUEST BODIES  (chosen by $DOC_TYPE_COL)
  Subscription -> POST <booking-url>  {"type":"Subscription","subscriptionName":"<number>"}
  Invoice      -> POST <billing-url>  {"type":"Invoice","number":"<number>"}
  CreditMemo   -> POST <billing-url>  {"type":"CreditMemo","number":"<number>"}
  DebitMemo    -> POST <billing-url>  {"type":"DebitMemo","number":"<number>"}

CREDENTIALS & TARGET SYSTEM
  Supply them per-shell via environment variables, or once via a profile file.

  Environment variables:
    ZUORA_CLIENT_ID       OAuth client id     (Zuora API user)
    ZUORA_CLIENT_SECRET   OAuth client secret
    ZUORA_BASE_URL        Tenant REST base URL, e.g. https://rest.test.zuora.com
                          (trailing slash optional; never hardcoded in this script)

      export ZUORA_CLIENT_ID="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
      export ZUORA_CLIENT_SECRET="••••••••"
      export ZUORA_BASE_URL="https://rest.test.zuora.com/"

PROFILES  (for running against several tenants/systems repeatedly)
  --profile <name>        Load base URL, credentials and any endpoint overrides
                          from the named block of the profile file.
                            ./$SCRIPT_NAME input.xlsx --profile test
                            ./$SCRIPT_NAME input.xlsx --profile prod
  --profile-file <path>   Use a specific profile file instead of searching.
  --list-profiles         List the configured profiles (names + base URLs only,
                          never secrets) and exit.
  --sample-config         Print a starter profile file to stdout and exit:
                            ./$SCRIPT_NAME --sample-config > uno_profiles.conf

  Default search order (first file that exists wins):
    ./uno_profiles.conf
    ~/.uno_regenerate/profiles.conf
    ~/.uno_profiles.conf

  File format - one block per system; blank lines and #/; comments allowed:
    [test]
    base_url      = https://rest.test.zuora.com
    client_id     = xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
    client_secret = ••••••••

    [prod]
    base_url      = https://rest.zuora.com
    client_id     = ...
    client_secret = ...
    production    = true

  Recognized keys: base_url, client_id, client_secret, booking_url, billing_url,
  token_url, remigrate, production.
  Any key may be omitted - omitted values fall back to the environment.

  Precedence (highest first):  command-line flag > profile > environment variable
  A profile therefore wins over a stale exported ZUORA_BASE_URL, so a leftover
  export cannot silently redirect a run at the wrong system.

  Because the file can hold secrets, the script warns unless it is chmod 600:
    chmod 600 uno_profiles.conf

SAFETY
  Before any LIVE run whose target looks like production - a profile with
  "production = true", or a host with no test/sandbox/dev/staging marker - the
  script prints the target and requires you to type the confirmation word.
  --dry-run never prompts. Use --yes to skip the prompt in automation.

ENDPOINT / URL OPTIONS
  Each accepts either an ABSOLUTE URL (https://host/path) or a PATH appended to
  the base URL (leading slash optional).

  --base-url <url>        Override \$ZUORA_BASE_URL for this run.
  --booking-url <url>     Booking (Subscription) endpoint.
                          Default: $BOOKING_ENDPOINT
  --billing-url <url>     Billing (Invoice / CreditMemo / DebitMemo) endpoint.
                          Default: $BILLING_ENDPOINT
  --token-url <url>       OAuth token endpoint. Default: $TOKEN_ENDPOINT
  --remigrate <val>       Value for the reMigrate query parameter on both
                          regenerate endpoints (default: $REMIGRATE). Pass "" to
                          omit the parameter. Ignored for an endpoint override
                          that already contains its own "?query=string".

  Equivalent environment variables (CLI flags win):
    ZUORA_BOOKING_ENDPOINT, ZUORA_BILLING_ENDPOINT, ZUORA_TOKEN_ENDPOINT,
    ZUORA_REMIGRATE

  All resolved URLs are printed before any call is made (and in --dry-run).

OPTIONS
  --dry-run               Parse the workbook and print every endpoint + JSON body
                          that WOULD be sent. No authentication, no API calls.
  --sheet <name>          Worksheet to read (default: first/active sheet).
  --header-row <n>        1-based header row number (default: 1).
  --no-dedupe             Send a call for every row, even exact duplicates.
                          Default de-duplicates per (type, number).
  --delay <seconds>       Sleep between API calls (e.g. 0.25) to ease rate limits.
  --stop-on-error         Abort at the first non-2xx response.
  --ignore-unknown-types  Exit 0 even if some rows had an unrecognized
                          $DOC_TYPE_COL. By default such rows are skipped AND the
                          script exits non-zero so they cannot pass unnoticed.
  --yes                   Skip the production confirmation prompt.
  --excerpt <n>           Chars of response body to show on failure (default 500).
  -h, --help              Show this help and exit.

PROCESSING ORDER
  All Subscriptions first (booking transactions), then Invoices, CreditMemos and
  DebitMemos, so revenue objects exist before their billing transactions are
  regenerated.

EXIT STATUS
  0  every attempted call succeeded (or --dry-run completed cleanly)
  1  at least one regenerate call failed, or rows had an unrecognized type
  2  usage / environment / dependency / parsing error
EOF
}

# ===========================================================================
# Logging helpers
# ===========================================================================
ts() { date '+%Y-%m-%dT%H:%M:%S%z'; }
log()   { printf '%s [INFO ] %s\n'  "$(ts)" "$*"; }
warn()  { printf '%s [WARN ] %s\n'  "$(ts)" "$*" >&2; }
err()   { printf '%s [ERROR] %s\n'  "$(ts)" "$*" >&2; }
die()   { err "$*"; exit 2; }

# ===========================================================================
# Argument parsing
# ===========================================================================
INPUT_FILE=""
while [[ $# -gt 0 ]]; do
  case "$1" in
    -h|--help)              usage; exit 0 ;;
    --dry-run)              DRY_RUN=1; shift ;;
    --no-dedupe)            DEDUPE=0; shift ;;
    --stop-on-error)        STOP_ON_ERROR=1; shift ;;
    --ignore-unknown-types) IGNORE_UNKNOWN=1; shift ;;
    --yes|-y)               ASSUME_YES=1; shift ;;
    --list-profiles)        LIST_PROFILES=1; shift ;;
    --sample-config)        SAMPLE_CONFIG=1; shift ;;
    --profile|-p)    [[ $# -ge 2 ]] || die "--profile requires a name";      PROFILE_NAME="$2"; shift 2 ;;
    --profile-file)  [[ $# -ge 2 ]] || die "--profile-file requires a path"; PROFILE_FILE="$2"; shift 2 ;;
    --base-url)      [[ $# -ge 2 ]] || die "--base-url requires a value";    BASE_URL_OVERRIDE="$2"; shift 2 ;;
    --booking-url|--booking-endpoint)
                     [[ $# -ge 2 ]] || die "--booking-url requires a value"; BOOKING_ENDPOINT="$2"; shift 2 ;;
    --billing-url|--billing-endpoint)
                     [[ $# -ge 2 ]] || die "--billing-url requires a value"; BILLING_ENDPOINT="$2"; shift 2 ;;
    --token-url|--token-endpoint)
                     [[ $# -ge 2 ]] || die "--token-url requires a value";   TOKEN_ENDPOINT="$2"; shift 2 ;;
    --remigrate)     [[ $# -ge 2 ]] || die "--remigrate requires a value (true|false|\"\")"; REMIGRATE="$2"; shift 2 ;;
    --sheet)         [[ $# -ge 2 ]] || die "--sheet requires a value";        SHEET_NAME="$2"; shift 2 ;;
    --header-row)    [[ $# -ge 2 ]] || die "--header-row requires a value";   HEADER_ROW="$2"; shift 2 ;;
    --delay)         [[ $# -ge 2 ]] || die "--delay requires a value";        SLEEP_BETWEEN="$2"; shift 2 ;;
    --excerpt)       [[ $# -ge 2 ]] || die "--excerpt requires a value";      RESP_EXCERPT="$2"; shift 2 ;;
    -*)              die "Unknown option: $1  (try --help)" ;;
    *)
      [[ -z "$INPUT_FILE" ]] || die "Unexpected extra argument: $1  (try --help)"
      INPUT_FILE="$1"; shift ;;
  esac
done

# ===========================================================================
# PROFILE HANDLING
# ===========================================================================
# --sample-config: emit a starter profile file and exit.
if [[ $SAMPLE_CONFIG -eq 1 ]]; then
  cat <<'SAMPLE'
# uno_profiles.conf - one block per Zuora system.
# Save next to the script (or at ~/.uno_regenerate/profiles.conf), then:
#     ./uno_regenerate_skill.sh input.xlsx --profile test
# Keep it private, it holds secrets:
#     chmod 600 uno_profiles.conf

[test]
base_url      = https://rest.test.zuora.com
client_id     = REPLACE_ME
client_secret = REPLACE_ME

[sandbox]
base_url      = https://rest.apisandbox.zuora.com
client_id     = REPLACE_ME
client_secret = REPLACE_ME

[prod]
base_url      = https://rest.zuora.com
client_id     = REPLACE_ME
client_secret = REPLACE_ME
production    = true          # forces the live-run confirmation prompt

# Optional per-system endpoint overrides, if a tenant ever differs:
# booking_url = /v1/uno-regenerate/booking-transaction
# billing_url = /v1/uno-regenerate/billing-transaction
# token_url   = /oauth/token
# remigrate   = true
SAMPLE
  exit 0
fi

# Locate the profile file: explicit --profile-file, else the search list.
find_profile_file() {
  if [[ -n "$PROFILE_FILE" ]]; then
    [[ -f "$PROFILE_FILE" ]] || die "Profile file not found: $PROFILE_FILE"
    printf '%s' "$PROFILE_FILE"; return
  fi
  local c
  for c in "${PROFILE_FILE_CANDIDATES[@]}"; do
    if [[ -f "$c" ]]; then printf '%s' "$c"; return; fi
  done
  printf ''
}

# read_profile_block <file> <name> -> "key<TAB>value" lines (no eval anywhere)
read_profile_block() {
  awk -v want="$2" '
    function trim(s) { gsub(/^[ \t\r]+|[ \t\r]+$/, "", s); return s }
    /^[ \t]*[#;]/ { next }
    /^[ \t]*\[/ {
      line = $0
      sub(/^[ \t]*\[/, "", line); sub(/\][ \t\r]*$/, "", line)
      cur = trim(line); next
    }
    cur == want && index($0, "=") > 0 {
      key = $0; sub(/=.*/, "", key); key = trim(key)
      gsub(/[ \t]/, "", key)
      val = $0; sub(/^[^=]*=/, "", val); val = trim(val)
      # strip inline comment only when preceded by whitespace
      sub(/[ \t]+[#;].*$/, "", val); val = trim(val)
      if (val ~ /^".*"$/ || val ~ /^'"'"'.*'"'"'$/) val = substr(val, 2, length(val) - 2)
      if (key != "") print key "\t" val
    }
  ' "$1"
}

list_profile_names() {
  awk '
    function trim(s) { gsub(/^[ \t\r]+|[ \t\r]+$/, "", s); return s }
    /^[ \t]*[#;]/ { next }
    /^[ \t]*\[/ {
      line = $0
      sub(/^[ \t]*\[/, "", line); sub(/\][ \t\r]*$/, "", line)
      print trim(line)
    }
  ' "$1"
}

PROFILE_BASE_URL=""; PROFILE_CLIENT_ID=""; PROFILE_CLIENT_SECRET=""
PROFILE_BOOKING=""; PROFILE_BILLING=""; PROFILE_TOKEN=""
PROFILE_REMIGRATE_SET=0; PROFILE_REMIGRATE=""; PROFILE_PRODUCTION=""

RESOLVED_PROFILE_FILE="$(find_profile_file)"

# --list-profiles: show what is configured, then exit.
if [[ $LIST_PROFILES -eq 1 ]]; then
  if [[ -z "$RESOLVED_PROFILE_FILE" ]]; then
    err "No profile file found. Looked for: ${PROFILE_FILE_CANDIDATES[*]}"
    err "Create one with:  $SCRIPT_NAME --sample-config > uno_profiles.conf"
    exit 2
  fi
  echo "Profile file: $RESOLVED_PROFILE_FILE"
  echo
  printf '  %-20s %-45s %s\n' "PROFILE" "BASE URL" "PRODUCTION"
  while IFS= read -r pname; do
    [[ -n "$pname" ]] || continue
    p_base=""; p_prod=""
    while IFS=$'\t' read -r k v; do
      case "$k" in
        base_url|baseurl)   p_base="$v" ;;
        production)         p_prod="$v" ;;
      esac
    done < <(read_profile_block "$RESOLVED_PROFILE_FILE" "$pname")
    printf '  %-20s %-45s %s\n' "$pname" "${p_base:-<none>}" "${p_prod:-no}"
  done < <(list_profile_names "$RESOLVED_PROFILE_FILE")
  echo
  echo "Run with:  $SCRIPT_NAME <input.xlsx> --profile <PROFILE>"
  exit 0
fi

# Load the requested profile.
if [[ -n "$PROFILE_NAME" ]]; then
  [[ -n "$RESOLVED_PROFILE_FILE" ]] || {
    err "--profile '$PROFILE_NAME' was requested but no profile file was found."
    err "Looked for: ${PROFILE_FILE_CANDIDATES[*]}"
    err "Create one with:  $SCRIPT_NAME --sample-config > uno_profiles.conf"
    exit 2
  }

  # Warn if a secrets-bearing file is readable by others.
  perms="$(ls -l "$RESOLVED_PROFILE_FILE" 2>/dev/null | awk '{print substr($1,5,6)}')"
  if [[ -n "$perms" && "$perms" != "------" ]]; then
    warn "Profile file $RESOLVED_PROFILE_FILE is readable beyond your user account."
    warn "It may contain client secrets - consider: chmod 600 \"$RESOLVED_PROFILE_FILE\""
  fi

  found_keys=0
  while IFS=$'\t' read -r k v; do
    found_keys=$((found_keys+1))
    case "$k" in
      base_url|baseurl)           PROFILE_BASE_URL="$v" ;;
      client_id|clientid)         PROFILE_CLIENT_ID="$v" ;;
      client_secret|clientsecret) PROFILE_CLIENT_SECRET="$v" ;;
      booking_url|bookingurl|booking_endpoint) PROFILE_BOOKING="$v" ;;
      billing_url|billingurl|billing_endpoint) PROFILE_BILLING="$v" ;;
      token_url|tokenurl|token_endpoint)       PROFILE_TOKEN="$v" ;;
      remigrate|remigrate_value)  PROFILE_REMIGRATE="$v"; PROFILE_REMIGRATE_SET=1 ;;
      production|is_production)   PROFILE_PRODUCTION="$v" ;;
      "") : ;;
      *) warn "Profile '$PROFILE_NAME': ignoring unrecognized key '$k'" ;;
    esac
  done < <(read_profile_block "$RESOLVED_PROFILE_FILE" "$PROFILE_NAME")

  if [[ $found_keys -eq 0 ]]; then
    err "Profile '$PROFILE_NAME' not found (or empty) in $RESOLVED_PROFILE_FILE"
    err "Available profiles:"
    list_profile_names "$RESOLVED_PROFILE_FILE" | sed 's/^/  - /' >&2
    exit 2
  fi

  log "Profile      : $PROFILE_NAME  (from $RESOLVED_PROFILE_FILE)"

  # Apply precedence: command-line flag > profile > environment.
  [[ -z "$BASE_URL_OVERRIDE" && -n "$PROFILE_BASE_URL" ]] && BASE_URL_OVERRIDE="$PROFILE_BASE_URL"
  [[ -n "$PROFILE_CLIENT_ID"     ]] && ZUORA_CLIENT_ID="$PROFILE_CLIENT_ID"
  [[ -n "$PROFILE_CLIENT_SECRET" ]] && ZUORA_CLIENT_SECRET="$PROFILE_CLIENT_SECRET"
  # Endpoint overrides from the profile apply only if still at their defaults.
  [[ -n "$PROFILE_BOOKING" && "$BOOKING_ENDPOINT" == "${ZUORA_BOOKING_ENDPOINT:-/v1/uno-regenerate/booking-transaction}" ]] && BOOKING_ENDPOINT="$PROFILE_BOOKING"
  [[ -n "$PROFILE_BILLING" && "$BILLING_ENDPOINT" == "${ZUORA_BILLING_ENDPOINT:-/v1/uno-regenerate/billing-transaction}" ]] && BILLING_ENDPOINT="$PROFILE_BILLING"
  [[ -n "$PROFILE_TOKEN"   && "$TOKEN_ENDPOINT"   == "${ZUORA_TOKEN_ENDPOINT:-/oauth/token}" ]] && TOKEN_ENDPOINT="$PROFILE_TOKEN"
  [[ $PROFILE_REMIGRATE_SET -eq 1 && "$REMIGRATE" == "${ZUORA_REMIGRATE:-true}" ]] && REMIGRATE="$PROFILE_REMIGRATE"
fi

if [[ -z "$INPUT_FILE" ]]; then
  err "Missing required argument: path to the Excel file."
  echo
  usage
  exit 2
fi
[[ -f "$INPUT_FILE" ]] || die "Excel file not found: $INPUT_FILE"
[[ -r "$INPUT_FILE" ]] || die "Excel file is not readable: $INPUT_FILE"
[[ "$HEADER_ROW" =~ ^[0-9]+$ && "$HEADER_ROW" -ge 1 ]] || die "--header-row must be a positive integer"

# ===========================================================================
# Dependency checks
# ===========================================================================
command -v curl    >/dev/null 2>&1 || die "'curl' is required but not found in PATH."
command -v python3 >/dev/null 2>&1 || die "'python3' is required (Excel + JSON parsing) but not found in PATH."

# ===========================================================================
# Environment validation
# ===========================================================================
missing=()
[[ -n "${ZUORA_CLIENT_ID:-}"     ]] || missing+=("ZUORA_CLIENT_ID")
[[ -n "${ZUORA_CLIENT_SECRET:-}" ]] || missing+=("ZUORA_CLIENT_SECRET")
if [[ ${#missing[@]} -gt 0 ]]; then
  err "Missing required environment variable(s): ${missing[*]}"
  err "Export them before running, e.g.:"
  err '  export ZUORA_CLIENT_ID="<Client ID>"'
  err '  export ZUORA_CLIENT_SECRET="<Client Secret>"'
  err '  export ZUORA_BASE_URL="https://rest.test.zuora.com/"'
  exit 2
fi

# ===========================================================================
# URL resolution
# ===========================================================================
# Base URL precedence: --base-url > $ZUORA_BASE_URL. Required only when at least
# one endpoint is a relative path.
RAW_BASE="${BASE_URL_OVERRIDE:-${ZUORA_BASE_URL:-}}"
BASE_URL="$RAW_BASE"
while [[ -n "$BASE_URL" && "$BASE_URL" == */ ]]; do BASE_URL="${BASE_URL%/}"; done
if [[ -n "$BASE_URL" ]]; then
  [[ "$BASE_URL" =~ ^https?:// ]] \
    || die "Base URL must start with http:// or https:// (got: $RAW_BASE)"
fi

is_absolute() { [[ "$1" =~ ^https?:// ]]; }

# resolve_url <endpoint> <label>
resolve_url() {
  local ep="$1" label="$2"
  if is_absolute "$ep"; then printf '%s' "$ep"; return; fi
  [[ -n "$ep" ]] || die "$label endpoint is empty; pass an absolute URL or a path."
  if [[ -z "$BASE_URL" ]]; then
    err "$label endpoint '$ep' is a relative path, so a base URL is required."
    # (lowercased with tr so this stays bash 3.2 / stock-macOS compatible)
    err "Set ZUORA_BASE_URL, or pass --base-url <url>, or give an absolute --$(printf '%s' "$label" | tr '[:upper:]' '[:lower:]')-url."
    exit 2
  fi
  printf '%s/%s' "$BASE_URL" "${ep#/}"
}

# add_remigrate <url> - append ?reMigrate=<REMIGRATE> unless the URL already has
# a query string or REMIGRATE was blanked out.
add_remigrate() {
  local u="$1"
  if [[ -z "$REMIGRATE" || "$u" == *\?* ]]; then
    printf '%s' "$u"
  else
    printf '%s?reMigrate=%s' "$u" "$REMIGRATE"
  fi
}

TOKEN_URL="$(resolve_url "$TOKEN_ENDPOINT"   "Token")"
BOOKING_URL="$(add_remigrate "$(resolve_url "$BOOKING_ENDPOINT" "Booking")")"
BILLING_URL="$(add_remigrate "$(resolve_url "$BILLING_ENDPOINT" "Billing")")"

log "Base URL     : ${BASE_URL:-<none - absolute endpoints only>}"
log "Token URL    : $TOKEN_URL"
log "Booking URL  : POST $BOOKING_URL"
log "Billing URL  : POST $BILLING_URL"

# ===========================================================================
# Temp workspace
# ===========================================================================
TMPDIR_RUN="$(mktemp -d "${TMPDIR:-/tmp}/uno_regen.XXXXXX")"
cleanup() { rm -rf "$TMPDIR_RUN"; }
trap cleanup EXIT
MANIFEST="$TMPDIR_RUN/manifest.tsv"      # <KIND>\t<NUMBER>\t<SOURCE_ROW>
PARSE_LOG="$TMPDIR_RUN/parse.log"
UNKNOWN_FLAG="$TMPDIR_RUN/unknown.count"

# ===========================================================================
# STEP 1 - Excel -> normalized TSV manifest (python3 helper)
# ===========================================================================
# Emits "KIND<TAB>NUMBER<TAB>ROW" on stdout, diagnostics on stderr, and the
# number of unrecognized-type rows into $UNKNOWN_FLAG.
# KIND is one of: Subscription | Invoice | CreditMemo | DebitMemo
log "Parsing workbook: $INPUT_FILE"

set +e
SHEET_NAME="$SHEET_NAME" HEADER_ROW="$HEADER_ROW" DEDUPE="$DEDUPE" \
DOC_TYPE_COL="$DOC_TYPE_COL" DOC_TYPE_COL_ALT="$DOC_TYPE_COL_ALT" \
DOC_NUMBER_COL="$DOC_NUMBER_COL" DOC_NUMBER_COL_ALT="$DOC_NUMBER_COL_ALT" \
UNKNOWN_FLAG="$UNKNOWN_FLAG" \
python3 - "$INPUT_FILE" >"$MANIFEST" 2>"$PARSE_LOG" <<'PYEOF'
import os, re, sys, zipfile, xml.etree.ElementTree as ET

path       = sys.argv[1]
sheet_want = (os.environ.get("SHEET_NAME") or "").strip()
header_row = int(os.environ.get("HEADER_ROW") or "1")
dedupe     = os.environ.get("DEDUPE", "1") == "1"

TYPE_COL   = os.environ["DOC_TYPE_COL"]
NUM_COL    = os.environ["DOC_NUMBER_COL"]
TYPE_ALTS  = [s.strip() for s in os.environ.get("DOC_TYPE_COL_ALT", "").split(",") if s.strip()]
NUM_ALTS   = [s.strip() for s in os.environ.get("DOC_NUMBER_COL_ALT", "").split(",") if s.strip()]
UNKNOWN_FLAG = os.environ["UNKNOWN_FLAG"]


def norm(s):
    """Normalize a header/type value for tolerant matching."""
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


# --------------------------------------------------------------------------
# Reader 1: openpyxl (preferred - reads cached formula values, all cell types)
# --------------------------------------------------------------------------
def read_openpyxl(path):
    import openpyxl  # noqa
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet_want:
        names = {norm(n): n for n in wb.sheetnames}
        key = norm(sheet_want)
        if key not in names:
            raise SystemExit("Worksheet %r not found. Available: %s"
                             % (sheet_want, ", ".join(wb.sheetnames)))
        ws = wb[names[key]]
    else:
        ws = wb.worksheets[0]
    return ws.title, [list(r) for r in ws.iter_rows(values_only=True)]


# --------------------------------------------------------------------------
# Reader 2: pure-stdlib xlsx fallback (no third-party module required)
# --------------------------------------------------------------------------
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NSR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _col_index(ref):
    letters = "".join(ch for ch in ref if ch.isalpha())
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n - 1


def read_stdlib(path):
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall(NS + "si"):
                shared.append("".join(t.text or "" for t in si.iter(NS + "t")))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rmap = {r.get("Id"): r.get("Target") for r in rels}
        sheets = []
        for sh in wb.find(NS + "sheets"):
            tgt = rmap.get(sh.get(NSR + "id"), "")
            tgt = tgt[1:] if tgt.startswith("/") else "xl/" + tgt.lstrip("./")
            sheets.append((sh.get("name"), tgt))
        if sheet_want:
            match = [s for s in sheets if norm(s[0]) == norm(sheet_want)]
            if not match:
                raise SystemExit("Worksheet %r not found. Available: %s"
                                 % (sheet_want, ", ".join(n for n, _ in sheets)))
            name, target = match[0]
        else:
            name, target = sheets[0]
        root = ET.fromstring(z.read(target))
        rows = []
        for row in root.iter(NS + "row"):
            cells = {}
            for c in row.findall(NS + "c"):
                idx = _col_index(c.get("r", "A1"))
                t = c.get("t")
                v = c.find(NS + "v")
                if t == "s" and v is not None:
                    val = shared[int(v.text)]
                elif t == "inlineStr":
                    is_ = c.find(NS + "is")
                    val = "".join(x.text or "" for x in is_.iter(NS + "t")) if is_ is not None else None
                else:
                    val = v.text if v is not None else None
                cells[idx] = val
            width = (max(cells) + 1) if cells else 0
            rows.append([cells.get(i) for i in range(width)])
        return name, rows


try:
    sheet_title, rows = read_openpyxl(path)
    reader = "openpyxl"
except ImportError:
    sheet_title, rows = read_stdlib(path)
    reader = "stdlib-fallback (install openpyxl for best fidelity: pip3 install openpyxl)"
except SystemExit:
    raise
except Exception as e:
    raise SystemExit("Failed to read workbook: %s" % e)

print("reader: %s" % reader, file=sys.stderr)
print("sheet:  %s" % sheet_title, file=sys.stderr)

if len(rows) < header_row:
    raise SystemExit("Sheet has fewer rows (%d) than the configured header row (%d)."
                     % (len(rows), header_row))

header = rows[header_row - 1]
data   = rows[header_row:]

hmap = {}
for i, h in enumerate(header):
    k = norm(h)
    if k and k not in hmap:
        hmap[k] = i

print("headers: %s" % ", ".join(str(h) for h in header if h is not None), file=sys.stderr)


def find(primary, alts):
    for n in [primary] + list(alts):
        i = hmap.get(norm(n))
        if i is not None:
            return i, n
    return None, None


i_type, used_type = find(TYPE_COL, TYPE_ALTS)
i_num,  used_num  = find(NUM_COL, NUM_ALTS)

problems = []
if i_type is None:
    problems.append("type column not found (looked for %r%s)"
                    % (TYPE_COL, (" or " + ", ".join(repr(a) for a in TYPE_ALTS)) if TYPE_ALTS else ""))
if i_num is None:
    problems.append("number column not found (looked for %r%s)"
                    % (NUM_COL, (" or " + ", ".join(repr(a) for a in NUM_ALTS)) if NUM_ALTS else ""))
if problems:
    raise SystemExit(
        "Input file does not match the expected two-column layout:\n  - %s\n"
        "  actual headers: %s\n"
        "Expected columns %r and %r. Adjust DOC_TYPE_COL / DOC_NUMBER_COL, or use "
        "--header-row / --sheet if the header is not on row 1 of the first sheet."
        % ("\n  - ".join(problems),
           ", ".join(repr(h) for h in header),
           TYPE_COL, NUM_COL))

print("columns: type=%r (col %d), number=%r (col %d)"
      % (used_type, i_type + 1, used_num, i_num + 1), file=sys.stderr)

# Document Type -> canonical kind. Everything else is reported and skipped.
TYPE_MAP = {
    "subscription": "Subscription", "sub": "Subscription", "subscriptions": "Subscription",
    "invoice": "Invoice", "inv": "Invoice", "invoices": "Invoice",
    "creditmemo": "CreditMemo", "cm": "CreditMemo", "credit": "CreditMemo",
    "creditmemos": "CreditMemo",
    "debitmemo": "DebitMemo", "dm": "DebitMemo", "debit": "DebitMemo",
    "debitmemos": "DebitMemo",
}


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)          # keeps 1234 from becoming "1234.0"
    s = str(v).strip()
    return "" if s.lower() in ("", "none", "nan", "null", "n/a", "-") else s


seen = set()
counts = {"Subscription": 0, "Invoice": 0, "CreditMemo": 0, "DebitMemo": 0}
dupes = 0
blank_rows = 0
missing_number = 0
missing_type = 0
unknown = 0
unknown_samples = []

out = sys.stdout

for offset, row in enumerate(data):
    rownum = header_row + 1 + offset
    raw_type = clean(row[i_type]) if i_type < len(row) else ""
    number   = clean(row[i_num])  if i_num  < len(row) else ""

    if not raw_type and not number:
        blank_rows += 1
        continue
    if not number:
        missing_number += 1
        if len(unknown_samples) < 8:
            unknown_samples.append("row %d: type %r has no document number" % (rownum, raw_type))
        continue
    if not raw_type:
        missing_type += 1
        if len(unknown_samples) < 8:
            unknown_samples.append("row %d: number %r has no document type" % (rownum, number))
        continue

    # Tolerate a "Standalone-" / "Standalone " prefix from other Zuora exports.
    key = norm(re.sub(r"^standalone[\s_-]*", "", raw_type, flags=re.I))
    kind = TYPE_MAP.get(key)
    if kind is None:
        unknown += 1
        if len(unknown_samples) < 8:
            unknown_samples.append("row %d: unrecognized type %r (number %s)"
                                   % (rownum, raw_type, number))
        continue

    if dedupe:
        dkey = (kind, number)
        if dkey in seen:
            dupes += 1
            continue
        seen.add(dkey)

    out.write("%s\t%s\t%d\n" % (kind, number, rownum))
    counts[kind] += 1

# ---- diagnostics ----------------------------------------------------------
print("rows after header: %d" % len(data), file=sys.stderr)
if blank_rows:
    print("blank rows skipped: %d" % blank_rows, file=sys.stderr)
if dupes:
    print("duplicate (type, number) rows collapsed: %d  [use --no-dedupe to keep them]"
          % dupes, file=sys.stderr)
if missing_number:
    print("rows skipped - type present but number empty: %d" % missing_number, file=sys.stderr)
if missing_type:
    print("rows skipped - number present but type empty: %d" % missing_type, file=sys.stderr)
if unknown:
    print("rows skipped - UNRECOGNIZED Document Type: %d" % unknown, file=sys.stderr)
for s in unknown_samples:
    print("  skipped -> %s" % s, file=sys.stderr)
print("manifest: Subscription=%d Invoice=%d CreditMemo=%d DebitMemo=%d (dedupe=%s)"
      % (counts["Subscription"], counts["Invoice"], counts["CreditMemo"],
         counts["DebitMemo"], dedupe), file=sys.stderr)

with open(UNKNOWN_FLAG, "w") as fh:
    fh.write(str(unknown + missing_type + missing_number))
PYEOF
PARSE_RC=$?
set -e

# Surface parser diagnostics
while IFS= read -r line; do [[ -n "$line" ]] && log "parse: $line"; done <"$PARSE_LOG"

if [[ $PARSE_RC -ne 0 ]]; then
  err "Failed to parse '$INPUT_FILE' (python3 exit $PARSE_RC). See messages above."
  exit 2
fi
if [[ ! -s "$MANIFEST" ]]; then
  err "No usable rows found in '$INPUT_FILE'."
  err "Expected a '$DOC_TYPE_COL' column and a '$DOC_NUMBER_COL' column with at least one populated row."
  exit 2
fi

UNKNOWN_ROWS=0
[[ -f "$UNKNOWN_FLAG" ]] && UNKNOWN_ROWS="$(cat "$UNKNOWN_FLAG")"
[[ "$UNKNOWN_ROWS" =~ ^[0-9]+$ ]] || UNKNOWN_ROWS=0

# Per-type planned counts
count_kind() { awk -F'\t' -v k="$1" '$1==k{n++} END{print n+0}' "$MANIFEST"; }
PLAN_SUB=$(count_kind Subscription)
PLAN_INV=$(count_kind Invoice)
PLAN_CM=$(count_kind CreditMemo)
PLAN_DM=$(count_kind DebitMemo)

log "Planned calls -> subscriptions: $PLAN_SUB | invoices: $PLAN_INV | credit memos: $PLAN_CM | debit memos: $PLAN_DM"

# ===========================================================================
# STEP 2 - OAuth (client credentials). Skipped entirely for --dry-run.
# ===========================================================================
ACCESS_TOKEN=""
TOKEN_EXPIRES_AT=0

json_field() {  # $1 = json, $2 = key
  python3 -c '
import json,sys
try:
    print(json.loads(sys.argv[1]).get(sys.argv[2], "") or "")
except Exception:
    print("")
' "$1" "$2"
}

fetch_token() {
  log "Authenticating against $TOKEN_URL (client_credentials)"
  local body http rc
  set +e
  body="$(curl -sS -X POST "$TOKEN_URL" \
      --connect-timeout "$CONNECT_TIMEOUT" --max-time "$MAX_TIME" \
      -H 'Content-Type: application/x-www-form-urlencoded' \
      -H 'Accept: application/json' \
      --data-urlencode "grant_type=client_credentials" \
      --data-urlencode "client_id=${ZUORA_CLIENT_ID}" \
      --data-urlencode "client_secret=${ZUORA_CLIENT_SECRET}" \
      -w $'\n%{http_code}')"
  rc=$?
  set -e
  [[ $rc -eq 0 ]] || die "curl failed while requesting an OAuth token (exit $rc). Check the base URL / network."

  http="${body##*$'\n'}"
  body="${body%$'\n'*}"

  if [[ "$http" != 2* ]]; then
    err "OAuth token request failed. HTTP $http"
    err "Response: ${body:0:$RESP_EXCERPT}"
    die "Cannot continue without an access token. Verify ZUORA_CLIENT_ID / ZUORA_CLIENT_SECRET / base URL."
  fi

  ACCESS_TOKEN="$(json_field "$body" access_token)"
  [[ -n "$ACCESS_TOKEN" ]] || die "OAuth response did not contain an access_token: ${body:0:$RESP_EXCERPT}"

  local expires_in
  expires_in="$(json_field "$body" expires_in)"
  [[ "$expires_in" =~ ^[0-9]+$ ]] || expires_in=3600
  TOKEN_EXPIRES_AT=$(( $(date +%s) + expires_in - 300 ))   # refresh 5 min early
  log "Access token acquired (expires in ${expires_in}s)."
}

ensure_token() {
  if [[ -z "$ACCESS_TOKEN" || $(date +%s) -ge $TOKEN_EXPIRES_AT ]]; then
    fetch_token
  fi
}

# ---------------------------------------------------------------------------
# Production guard - confirm before firing live calls at a production tenant.
# Triggered by "production = true" in the profile, or by a base URL whose host
# carries no test/sandbox/dev/staging marker.
# ---------------------------------------------------------------------------
looks_like_production() {
  case "$(printf '%s' "$PROFILE_PRODUCTION" | tr '[:upper:]' '[:lower:]')" in
    true|yes|1) return 0 ;;
    false|no|0) return 1 ;;
  esac
  local host lower
  host="${BASE_URL#*://}"; host="${host%%/*}"
  lower="$(printf '%s' "$host" | tr '[:upper:]' '[:lower:]')"
  case "$lower" in
    ''|127.0.0.1*|localhost*)                     return 1 ;;
    *test*|*sandbox*|*dev*|*staging*|*stage*|*uat*) return 1 ;;
    *)                                            return 0 ;;
  esac
}

confirm_production() {
  local total=$((PLAN_SUB + PLAN_INV + PLAN_CM + PLAN_DM))
  echo
  echo "  !!  This looks like a PRODUCTION target."
  echo "      Profile : ${PROFILE_NAME:-<none - environment variables>}"
  echo "      Target  : ${BASE_URL:-<absolute endpoints>}"
  echo "      About to send $total live regenerate call(s):"
  echo "        subscriptions=$PLAN_SUB invoices=$PLAN_INV creditMemos=$PLAN_CM debitMemos=$PLAN_DM"
  echo "      Re-run with --dry-run first if you have not already."
  echo
  if [[ ! -t 0 ]]; then
    err "Not running interactively and --yes was not passed; refusing to continue."
    exit 2
  fi
  printf '  Type REGENERATE to proceed (anything else aborts): '
  local reply=""
  read -r reply || true
  if [[ "$reply" != "REGENERATE" ]]; then
    err "Aborted at the confirmation prompt. Nothing was sent."
    exit 2
  fi
  log "Confirmed. Proceeding with live run."
}

if [[ $DRY_RUN -eq 1 ]]; then
  log "DRY RUN: no authentication and no API calls will be made."
else
  if [[ $ASSUME_YES -eq 0 ]] && looks_like_production; then
    confirm_production
  fi
  ensure_token
fi

# ===========================================================================
# STEP 3 - Issue the regenerate calls
# ===========================================================================
json_escape() {  # minimal JSON string escaping for payload values
  local s="$1"
  s="${s//\\/\\\\}"
  s="${s//\"/\\\"}"
  printf '%s' "$s"
}

# counters
att_sub=0; ok_sub=0; ko_sub=0
att_inv=0; ok_inv=0; ko_inv=0
att_cm=0;  ok_cm=0;  ko_cm=0
att_dm=0;  ok_dm=0;  ko_dm=0
FAILURES=0
declare -a FAILED_ITEMS=()

bump() {  # bump <kind> <att|ok|ko>
  case "$1" in
    Subscription) case "$2" in att) ((att_sub++));; ok) ((ok_sub++));; ko) ((ko_sub++));; esac ;;
    Invoice)      case "$2" in att) ((att_inv++));; ok) ((ok_inv++));; ko) ((ko_inv++));; esac ;;
    CreditMemo)   case "$2" in att) ((att_cm++));;  ok) ((ok_cm++));;  ko) ((ko_cm++));;  esac ;;
    DebitMemo)    case "$2" in att) ((att_dm++));;  ok) ((ok_dm++));;  ko) ((ko_dm++));;  esac ;;
  esac
}

# build_payload <kind> <number> - body is chosen purely by the Document Type
build_payload() {
  local kind="$1" number="$2"
  if [[ "$kind" == "Subscription" ]]; then
    printf '{"type":"Subscription","subscriptionName":"%s"}' "$(json_escape "$number")"
  else
    printf '{"type":"%s","number":"%s"}' "$kind" "$(json_escape "$number")"
  fi
}

call_api() {  # call_api <url> <payload> <kind> <number> <rownum>
  local url="$1" payload="$2" kind="$3" number="$4" rownum="$5"
  local out http body rc

  if [[ $DRY_RUN -eq 1 ]]; then
    printf '%s [DRY  ] %-12s %-20s (row %s)\n         POST %s\n         %s\n' \
      "$(ts)" "$kind" "$number" "$rownum" "$url" "$payload"
    bump "$kind" att
    bump "$kind" ok
    return 0
  fi

  ensure_token
  bump "$kind" att
  log "Processing $kind $number (row $rownum)"

  set +e
  out="$(curl -sS -X POST "$url" \
      --connect-timeout "$CONNECT_TIMEOUT" --max-time "$MAX_TIME" \
      -H "Authorization: Bearer ${ACCESS_TOKEN}" \
      -H 'Content-Type: application/json' \
      -H 'Accept: application/json' \
      --data-binary "$payload" \
      -w $'\n%{http_code}')"
  rc=$?
  set -e

  if [[ $rc -ne 0 ]]; then
    err "$kind $number (row $rownum) FAILED - curl transport error (exit $rc). URL: $url"
    bump "$kind" ko
    FAILURES=$((FAILURES+1))
    FAILED_ITEMS+=("$kind $number (row $rownum): curl exit $rc")
    [[ $STOP_ON_ERROR -eq 1 ]] && { err "--stop-on-error set; aborting."; print_summary; exit 1; }
    return 1
  fi

  http="${out##*$'\n'}"
  body="${out%$'\n'*}"
  body="$(printf '%s' "$body" | tr -d '\r' | tr '\n' ' ')"

  # A 401 mid-run usually means the token aged out; refresh once and retry.
  if [[ "$http" == "401" ]]; then
    warn "$kind $number: HTTP 401 - refreshing token and retrying once."
    ACCESS_TOKEN=""; ensure_token
    set +e
    out="$(curl -sS -X POST "$url" \
        --connect-timeout "$CONNECT_TIMEOUT" --max-time "$MAX_TIME" \
        -H "Authorization: Bearer ${ACCESS_TOKEN}" \
        -H 'Content-Type: application/json' \
        -H 'Accept: application/json' \
        --data-binary "$payload" \
        -w $'\n%{http_code}')"
    rc=$?
    set -e
    if [[ $rc -eq 0 ]]; then
      http="${out##*$'\n'}"
      body="${out%$'\n'*}"
      body="$(printf '%s' "$body" | tr -d '\r' | tr '\n' ' ')"
    fi
  fi

  if [[ "$http" == 2* ]]; then
    printf '%s [ OK  ] %-12s %-20s HTTP %s\n' "$(ts)" "$kind" "$number" "$http"
    bump "$kind" ok
    return 0
  fi

  err "$kind $number (row $rownum) FAILED"
  err "  endpoint : POST $url"
  err "  payload  : $payload"
  err "  http     : $http"
  err "  response : ${body:0:$RESP_EXCERPT}"
  bump "$kind" ko
  FAILURES=$((FAILURES+1))
  FAILED_ITEMS+=("$kind $number (row $rownum): HTTP $http")
  [[ $STOP_ON_ERROR -eq 1 ]] && { err "--stop-on-error set; aborting."; print_summary; exit 1; }
  return 1
}

print_summary() {
  local mode="LIVE"; [[ $DRY_RUN -eq 1 ]] && mode="DRY RUN"
  echo
  echo "==================== SUMMARY ($mode) ===================="
  printf '  %-14s %10s %10s %10s\n' "Document Type" "Attempted" "Succeeded" "Failed"
  printf '  %-14s %10d %10d %10d\n' "Subscription" "$att_sub" "$ok_sub" "$ko_sub"
  printf '  %-14s %10d %10d %10d\n' "Invoice"      "$att_inv" "$ok_inv" "$ko_inv"
  printf '  %-14s %10d %10d %10d\n' "CreditMemo"   "$att_cm"  "$ok_cm"  "$ko_cm"
  printf '  %-14s %10d %10d %10d\n' "DebitMemo"    "$att_dm"  "$ok_dm"  "$ko_dm"
  printf '  %-14s %10d %10d %10d\n' "TOTAL" \
    $((att_sub+att_inv+att_cm+att_dm)) \
    $((ok_sub+ok_inv+ok_cm+ok_dm)) \
    $((ko_sub+ko_inv+ko_cm+ko_dm))
  echo "========================================================"
  if [[ "$UNKNOWN_ROWS" -gt 0 ]]; then
    echo "  Rows skipped (unrecognized/incomplete Document Type or Number): $UNKNOWN_ROWS"
  fi
  if [[ ${#FAILED_ITEMS[@]} -gt 0 ]]; then
    echo "Failures (${#FAILED_ITEMS[@]}):"
    local f
    for f in "${FAILED_ITEMS[@]}"; do echo "  - $f"; done
  fi
}

# --- main loop -------------------------------------------------------------
# Subscriptions first (bookings), then billing documents.
process_kind() {
  local want="$1" url="$2"
  local kind number rownum payload
  while IFS=$'\t' read -r kind number rownum; do
    [[ "$kind" == "$want" ]] || continue
    [[ -n "$number" ]] || continue
    payload="$(build_payload "$kind" "$number")"
    call_api "$url" "$payload" "$kind" "$number" "$rownum" || true
    if [[ $DRY_RUN -eq 0 && "$SLEEP_BETWEEN" != "0" ]]; then sleep "$SLEEP_BETWEEN"; fi
  done <"$MANIFEST"
}

process_kind Subscription "$BOOKING_URL"
process_kind Invoice      "$BILLING_URL"
process_kind CreditMemo   "$BILLING_URL"
process_kind DebitMemo    "$BILLING_URL"

print_summary

if [[ $FAILURES -gt 0 ]]; then
  err "$FAILURES regenerate call(s) failed."
  exit 1
fi
if [[ "$UNKNOWN_ROWS" -gt 0 && $IGNORE_UNKNOWN -eq 0 ]]; then
  err "$UNKNOWN_ROWS row(s) were skipped because the Document Type was unrecognized or a value was missing."
  err "Review the 'skipped ->' lines above. Pass --ignore-unknown-types to exit 0 anyway."
  exit 1
fi
log "All regenerate calls completed successfully."
exit 0
