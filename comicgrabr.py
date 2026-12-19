#!/usr/bin/env python3
"""
Comic Grabber Bot

This script automates the process of managing a comic pull list and downloading released comics.
It performs the following key functions:
1.  **League of Comic Geeks (LCG) Integration**: Logs into your LCG account to download the latest pull list in Excel format, optionally using a FlareSolverr container to pass Cloudflare challenges.
2.  **Local Pull List Management**: Parses the downloaded Excel file and maintains `pull_list.json` with current and upcoming comic releases.
3.  **Persistent Retry Queue**: Stores unresolved releases in `retry_list.json` so failed searches/downloads survive future pull-list refreshes. Retry entries are automatically removed when a comic is successfully queued or AirDC++ reports that it already exists.
4.  **AirDC++ Search and Download**: Searches AirDC++ hubs for release-day comics and unresolved retry entries, validates candidate title/issue/year data, and queues valid files for download.
5.  **Automatic Retry Processing**: Processes `retry_list.json` on normal runs, including non-Wednesdays, so missing comics are retried without changing their original publication dates.
6.  **Discord Notifications**: Sends detailed notifications to a configured Discord webhook about script status, errors, queued downloads, already-existing comics, and upcoming releases.
7.  **Logging**: Outputs high-level information to the console and detailed information to timestamped log files, with automatic cleanup of old logs.
8.  **Command-Line Arguments**: Supports Excel-file synchronization, manual retry-only runs, dry runs, and configurable logging levels.

The retry queue is intentionally separate from the LCG pull list. `pull_list.json` may be refreshed
and prune old release dates, while `retry_list.json` persists only unresolved comics until they are
successfully found/queued or confirmed to already exist.
"""

# Standard library imports
import argparse  # For parsing command-line arguments
from datetime import datetime, timedelta, timezone  # For handling dates and times
from difflib import SequenceMatcher  # For comparing normalized comic title similarity
from enum import Enum  # For explicit download result statuses
from html.parser import HTMLParser  # For extracting the LCG login CSRF token
import json  # For file operations using JSON
import logging  # For logging functionality
import os  # For interacting with the operating system
from pathlib import PurePosixPath  # For safely extracting filenames from AirDC++ paths
import re  # For regular-expression parsing and validation of comic titles/issues
import sys  # For interacting with the system (e.g., stdout for logging)
import time  # For delays and timing
import unicodedata  # For normalizing Unicode characters in comic titles
from urllib.parse import urlsplit, urlunsplit  # For validating and redacting URLs

# Third-party imports
from dotenv import load_dotenv  # For loading environment variables from a .env file
import requests  # For making HTTP requests
import xlrd  # For reading Excel (.xls) files

# Optional third-party import: only used for LCG requests when LCG_IMPERSONATE is set.
try:
    from curl_cffi import requests as curl_requests  # Browser TLS fingerprint impersonation
except ImportError:
    curl_requests = None

# --- CONFIGURATION START ---
# Resolve all persistent/runtime paths relative to this script rather than the
# process working directory. This is important when ComicGrabr is launched by
# cron, Unraid User Scripts, systemd, or another wrapper that may use a different
# current working directory.
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# Path to the .env file stored beside this script (loaded in load_config() / main()).
ENV_FILE = os.path.join(SCRIPT_DIR, ".env")

# Define log retention for the script's own log files
LOG_RETENTION_DAYS = 56

# Default LOG_LEVEL. This will be overridden by command-line argument if provided.
DEFAULT_LOG_LEVEL = logging.INFO

# Maximum time (seconds) FlareSolverr may spend solving a Cloudflare challenge.
DEFAULT_CF_SOLVER_TIMEOUT = 60

# Runtime configuration values (populated by _refresh_config_from_env() / load_config())
DISCORD_WEBHOOK_URL = ""
LCG_USERNAME = None
LCG_PASSWORD = None
AIRDCPP_API_URL = None
AIRDCPP_USERNAME = None
AIRDCPP_PASSWORD = None
# Maximum retry attempts before an unresolved comic is retired from retry_list.json.
# Set MAX_RETRY_ATTEMPTS=0 in .env to disable automatic expiration.
MAX_RETRY_ATTEMPTS = 14
# Number of past days to retain in pull_list.json so a missed daily run (e.g.,
# Tuesday DC releases if the host was offline) is still caught on the next run.
PULL_LIST_LOOKBACK_DAYS = 3
# Number of future days to include in the Discord "Upcoming Comic Releases" preview.
UPCOMING_LOOKAHEAD_DAYS = 7
# Optional FlareSolverr `/v1` API URL used to pass Cloudflare challenges.
# When empty, LCG is contacted directly.
CF_SOLVER_URL = ""
CF_SOLVER_TIMEOUT = DEFAULT_CF_SOLVER_TIMEOUT
# Optional curl_cffi browser impersonation target for LCG requests (e.g. "chrome"
# to match FlareSolverr's Chrome browser). Empty disables impersonation.
LCG_IMPERSONATE = ""

LOGIN_URL = "https://leagueofcomicgeeks.com/login"
EXPORT_URL = "https://leagueofcomicgeeks.com/member/export_pulls"
OUTPUT_FILENAME = os.path.join(
    SCRIPT_DIR, "league_of_comic_geeks_pulls.xls"
)  # Temporary LCG export file
PULL_LIST_DB_FILE = os.path.join(
    SCRIPT_DIR, "pull_list.json"
)  # The JSON file to store the current/upcoming LCG pull list
RETRY_LIST_DB_FILE = os.path.join(
    SCRIPT_DIR, "retry_list.json"
)  # Persistent queue containing only unresolved comics

# Releases in October-December may legitimately carry the following year in
# distributor/archive filenames because publishers often advance cover dates.
# The rollover exception remains narrow: it is only accepted when the issue
# number and normalized series title match exactly.
LATE_YEAR_ROLLOVER_START_MONTH = 10

# Network timeouts (seconds)
LCG_REQUEST_TIMEOUT = 30
DISCORD_REQUEST_TIMEOUT = 15
# Extra HTTP timeout allowed on top of CF_SOLVER_TIMEOUT for the FlareSolverr API call itself
CF_SOLVER_HTTP_TIMEOUT_MARGIN = 30

# Discord embed limits
DISCORD_MAX_TITLE_LENGTH = 256
DISCORD_MAX_DESCRIPTION_LENGTH = 4096

# User-Agent header to mimic a web browser. Only used for plain `requests` LCG
# sessions; FlareSolverr's User-Agent replaces it when CF_SOLVER_URL is set,
# and curl_cffi supplies its own browser headers when LCG_IMPERSONATE is set.
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
}

# Shared AirDC++ auth token and HTTP session
AIRDCPP_AUTH_TOKEN = None
_AIRDCPP_SESSION = None


def _parse_int_env(name, default, minimum=None):
    """Parse an integer environment variable with fallback and optional lower bound."""
    try:
        value = int(os.getenv(name, str(default)))
    except ValueError:
        value = default
    if minimum is not None:
        value = max(minimum, value)
    return value


def _refresh_config_from_env():
    """Populate runtime configuration globals from current environment variables."""
    global DISCORD_WEBHOOK_URL, LCG_USERNAME, LCG_PASSWORD
    global AIRDCPP_API_URL, AIRDCPP_USERNAME, AIRDCPP_PASSWORD
    global MAX_RETRY_ATTEMPTS, PULL_LIST_LOOKBACK_DAYS, UPCOMING_LOOKAHEAD_DAYS
    global CF_SOLVER_URL, CF_SOLVER_TIMEOUT, LCG_IMPERSONATE

    DISCORD_WEBHOOK_URL = os.getenv("DISCORD_WEBHOOK_URL", "")
    LCG_USERNAME = os.getenv("LCG_USERNAME")
    LCG_PASSWORD = os.getenv("LCG_PASSWORD")
    AIRDCPP_API_URL = os.getenv("AIRDCPP_API_URL")
    AIRDCPP_USERNAME = os.getenv("AIRDCPP_USERNAME")
    AIRDCPP_PASSWORD = os.getenv("AIRDCPP_PASSWORD")
    MAX_RETRY_ATTEMPTS = _parse_int_env("MAX_RETRY_ATTEMPTS", 14)
    PULL_LIST_LOOKBACK_DAYS = _parse_int_env("PULL_LIST_LOOKBACK_DAYS", 3, minimum=0)
    UPCOMING_LOOKAHEAD_DAYS = _parse_int_env("UPCOMING_LOOKAHEAD_DAYS", 7, minimum=1)
    CF_SOLVER_URL = os.getenv("CF_SOLVER_URL", "")
    CF_SOLVER_TIMEOUT = _parse_int_env(
        "CF_SOLVER_TIMEOUT", DEFAULT_CF_SOLVER_TIMEOUT, minimum=1
    )
    LCG_IMPERSONATE = os.getenv("LCG_IMPERSONATE", "")


def load_config():
    """Load environment variables from `.env` beside this script and refresh globals."""
    load_dotenv(ENV_FILE)
    _refresh_config_from_env()


_refresh_config_from_env()


# --- CONFIGURATION END ---

# --- LOGGING CONFIGURATION START ---
logger = logging.getLogger(__name__)
formatter = logging.Formatter(
    "%(asctime)s - %(levelname)s - %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
)
current_script_log_file_path = None
file_handler = None


def get_logs_dir():
    """
    Returns the path to the logs directory, creating it if it doesn't exist.

    Returns:
        str: The absolute path to the logs directory.
    """
    logs_dir = os.path.join(SCRIPT_DIR, "logs")
    os.makedirs(logs_dir, exist_ok=True)
    return logs_dir


def get_current_run_log_file_path():
    """
    Generates a timestamped log file path for the current script run.

    Returns:
        str: The absolute path to the log file for the current run.
    """
    logs_dir = get_logs_dir()
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    return os.path.join(
        logs_dir, f"comic_grabber_bot_{timestamp}.log"
    )  # Unified log file name for this script


def configure_logging(log_level=DEFAULT_LOG_LEVEL):
    """
    Configure console and file logging for a script run.

    Called from `main()` rather than at import time so importing this module
    (e.g. in unit tests) does not create log files on disk.
    """
    global current_script_log_file_path, file_handler

    # Clear existing handlers if re-configured
    for existing in list(logger.handlers):
        logger.removeHandler(existing)
        try:
            existing.close()
        except Exception:
            pass

    logger.setLevel(log_level)

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(log_level)
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

    current_script_log_file_path = get_current_run_log_file_path()
    file_handler = None
    try:
        file_handler = logging.FileHandler(current_script_log_file_path)
        file_handler.setLevel(log_level)
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)
        logger.info(f"Logging current run to: {current_script_log_file_path}")
    except Exception as e:
        logger.error(
            f"Failed to set up file logger at {current_script_log_file_path}: {e}"
        )
        logger.warning(
            "Continuing with console-only logging due to file logging error."
        )


def cleanup_old_logs():
    """
    Deletes log files in the 'logs' directory that are older than LOG_RETENTION_DAYS.
    Targets files named 'comic_grabber_bot_*.log'.
    """
    logs_dir = get_logs_dir()
    cutoff_time = datetime.now() - timedelta(days=LOG_RETENTION_DAYS)

    logger.info(
        f"Cleaning up old logs in '{logs_dir}' older than {LOG_RETENTION_DAYS} days."
    )

    for filename in os.listdir(logs_dir):
        # Target files starting with 'comic_grabber_bot_' and ending with '.log'
        if filename.startswith("comic_grabber_bot_") and filename.endswith(".log"):
            file_path = os.path.join(logs_dir, filename)
            try:
                file_time = datetime.fromtimestamp(os.path.getmtime(file_path))
                if file_time < cutoff_time:
                    os.remove(file_path)
                    logger.info(f"Removed old log file: {filename}")
            except OSError as e:
                logger.error(
                    f"Failed to delete old log file {filename}: {e}", exc_info=True
                )
            except Exception as e:
                logger.error(
                    f"An unexpected error occurred while processing log file {filename}: {e}",
                    exc_info=True,
                )


# --- LOGGING CONFIGURATION END ---


# --- Helper Functions (JSON Persistence & Discord Notifications) ---


def atomic_write_json(file_path, data):
    """
    Atomically write JSON data to `file_path` using a temporary file and `os.replace()`.
    """
    temp_path = f"{file_path}.tmp"
    try:
        with open(temp_path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=4, ensure_ascii=False)
        os.replace(temp_path, file_path)
    finally:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass


def _truncate_text(text, max_length):
    """Truncate text to fit Discord embed limits without raising HTTP 400."""
    if text is None:
        return ""
    text = str(text)
    if len(text) <= max_length:
        return text
    suffix = "\n... (truncated)" if max_length > 20 else "..."
    return text[: max_length - len(suffix)] + suffix


def send_discord_notification(
    webhook_url: str,
    title: str,
    description: str,
    color: int,
    fields: list | None = None,
    log_file_path: str | None = None,
    is_dry_run: bool = False,
):
    """
    Sends a rich Discord embed notification, optionally with a log file attachment.

    Args:
        webhook_url (str): The Discord webhook URL.
        title (str): The title of the embed.
        description (str): The main description of the embed.
        color (int): The color of the embed sidebar (e.g., 0x00FF00 for green).
        fields (list, optional): A list of field dictionaries for the embed. Defaults to None.
        log_file_path (str, optional): Path to a log file to attach. Defaults to None.
        is_dry_run (bool, optional): If True, prefixes title and description as a dry run. Defaults to False.
    """
    if not webhook_url:
        logger.warning(
            "Discord webhook URL is not configured. Skipping Discord notification."
        )
        return

    # Apply dry run prefixes
    if is_dry_run:
        title = f"[DRY RUN] {title}"
        description = f"**This is a dry run. No actual downloads were initiated or state changed.**\n\n{description}"
        color = 0xAAAAAA  # Grey color for dry runs

    payload = {
        "embeds": [
            {
                "title": _truncate_text(title, DISCORD_MAX_TITLE_LENGTH),
                "description": _truncate_text(
                    description, DISCORD_MAX_DESCRIPTION_LENGTH
                ),
                "color": color,
                "timestamp": datetime.now(timezone.utc).isoformat(),
                "fields": fields if fields else [],
                "footer": {"text": "Comic Grabber Bot"},
            }
        ]
    }

    has_file = bool(log_file_path and os.path.exists(log_file_path))
    logger.debug(f"Attempting to send Discord notification: '{title}'")

    max_attempts = 3
    for attempt in range(max_attempts):
        file_handle = None
        try:
            if has_file:
                try:
                    file_handle = open(log_file_path, "rb")
                    files = {
                        "file": (
                            os.path.basename(log_file_path),
                            file_handle,
                            "text/plain",
                        )
                    }
                    # Discord expects raw JSON in the `payload_json` multipart field.
                    response = requests.post(
                        webhook_url,
                        data={"payload_json": json.dumps(payload)},
                        files=files,
                        timeout=DISCORD_REQUEST_TIMEOUT,
                    )
                except OSError as e:
                    logger.error(f"Failed to open log file for Discord upload: {e}")
                    has_file = False
                    response = requests.post(
                        webhook_url,
                        json=payload,
                        timeout=DISCORD_REQUEST_TIMEOUT,
                    )
            else:
                response = requests.post(
                    webhook_url,
                    json=payload,
                    timeout=DISCORD_REQUEST_TIMEOUT,
                )

            if response.status_code == 429 and attempt < max_attempts - 1:
                try:
                    retry_after = float(response.headers.get("Retry-After", "2"))
                except ValueError:
                    retry_after = 2.0
                sleep_seconds = min(max(retry_after, 0.5), 10.0)
                logger.warning(
                    f"Discord rate limited (429). Retrying in {sleep_seconds:.1f}s..."
                )
                time.sleep(sleep_seconds)
                continue

            response.raise_for_status()  # Raise an exception for HTTP errors (4xx or 5xx)
            logger.info("Successfully sent Discord notification.")
            return

        except requests.exceptions.HTTPError as errh:
            response_text = (
                errh.response.text if errh.response is not None else "No response body"
            )
            logger.error(f"Discord HTTP Error: {errh} - {response_text}")
            return
        except requests.exceptions.ConnectionError as errc:
            logger.error(f"Discord Connection Error: {errc}")
            return
        except requests.exceptions.Timeout as errt:
            logger.error(
                f"Discord Timeout Error after {DISCORD_REQUEST_TIMEOUT} seconds: {errt}"
            )
            return
        except requests.exceptions.RequestException as err:
            logger.error(f"Discord Request Error: {err}")
            return
        except Exception as e:
            logger.error(
                f"An unexpected error occurred while sending Discord notification: {e}",
                exc_info=True,
            )
            return
        finally:
            if file_handle is not None:
                file_handle.close()


# --- League of Comic Geeks Interaction ---

# Markers present only in Cloudflare challenge/block pages (matched case-insensitively).
# Do not match `/cdn-cgi/challenge-platform/` alone: Cloudflare also injects a
# background script from that path into normal, already-cleared pages.
CLOUDFLARE_CHALLENGE_MARKERS = (
    "<title>just a moment...</title>",
    "_cf_chl_opt",
    "<title>restricted</title>",
)


class CloudflareSolverError(Exception):
    """Raised when FlareSolverr cannot provide Cloudflare clearance."""


class LCGCloudflareBlocked(Exception):
    """Raised when Cloudflare serves a challenge/block page instead of LCG content."""


class _CSRFTokenParser(HTMLParser):
    """Minimal HTML parser that extracts `value` from `<input name="ci_csrf_token">`."""

    def __init__(self):
        super().__init__()
        self.token = None

    def handle_starttag(self, tag, attrs):
        if self.token is not None or tag.lower() != "input":
            return
        attr_map = {k.lower(): v for k, v in attrs if k}
        if attr_map.get("name") == "ci_csrf_token" and "value" in attr_map:
            self.token = attr_map["value"] or ""


def _extract_csrf_token(html):
    """Return the `ci_csrf_token` input value from LCG login HTML, or None if missing."""
    if not html:
        return None
    parser = _CSRFTokenParser()
    parser.feed(html)
    parser.close()
    return parser.token


def _lcg_request_exceptions():
    """Return the HTTP exception classes raised by the possible LCG session clients."""
    exceptions = [requests.exceptions.RequestException]
    if curl_requests is not None:
        curl_exc_mod = getattr(curl_requests, "exceptions", None)
        curl_exc = (
            getattr(curl_exc_mod, "RequestException", None)
            or getattr(curl_requests, "RequestsError", None)
        )
        if isinstance(curl_exc, type) and issubclass(curl_exc, BaseException):
            exceptions.append(curl_exc)
    return tuple(exceptions)


def _redact_url(url):
    """Strip embedded username/password credentials from a URL before logging or alerting."""
    if not url:
        return ""
    parts = urlsplit(url)
    if not parts.username and not parts.password:
        return url
    host = parts.hostname or ""
    if ":" in host and not host.startswith("["):
        host = f"[{host}]"
    netloc = f"{host}:{parts.port}" if parts.port is not None else host
    return urlunsplit((parts.scheme, netloc, parts.path, parts.query, parts.fragment))


def _get_cf_solver_endpoint():
    """Return the normalized FlareSolverr `/v1` endpoint, or None when not configured."""
    url = (CF_SOLVER_URL or "").strip().rstrip("/")
    if not url:
        return None
    if not url.endswith("/v1"):
        url = f"{url}/v1"
    return url


def _contains_cloudflare_challenge(text):
    """Return True if HTML text looks like a Cloudflare challenge/block page."""
    if not text:
        return False
    lower_text = text.lower()
    return any(marker in lower_text for marker in CLOUDFLARE_CHALLENGE_MARKERS)


def _has_cf_mitigated_challenge_header(headers):
    """Return True if HTTP headers contain `cf-mitigated: challenge` (case-insensitive)."""
    if not headers:
        return False
    for key, value in headers.items():
        if str(key).lower() == "cf-mitigated" and str(value or "").strip().lower() == "challenge":
            return True
    return False


def _is_cloudflare_challenge(response):
    """Return True if an HTTP response is a Cloudflare challenge or block page."""
    if response is None:
        return False
    if _has_cf_mitigated_challenge_header(getattr(response, "headers", None)):
        return True
    if response.status_code not in (403, 503):
        return False
    try:
        body = response.text or ""
    except Exception:
        body = ""
    return _contains_cloudflare_challenge(body)


def _raise_if_cloudflare_blocked(response, step):
    """Raise LCGCloudflareBlocked if `response` is a Cloudflare challenge/block page."""
    if _is_cloudflare_challenge(response):
        raise LCGCloudflareBlocked(
            f"Cloudflare blocked the LCG {step} request (HTTP {response.status_code})."
        )


def solve_cloudflare_challenge(url):
    """
    Ask the configured FlareSolverr instance to load `url` and solve any
    Cloudflare challenge using its `request.get` command.

    Returns:
        dict: `url`, `cookies` (list of cookie dicts), `user_agent`, and `html`.

    Raises:
        CloudflareSolverError: If FlareSolverr is not configured or cannot solve the challenge.
    """
    endpoint = _get_cf_solver_endpoint()
    if not endpoint:
        raise CloudflareSolverError("CF_SOLVER_URL is not configured.")

    parsed_endpoint = urlsplit(endpoint)
    if parsed_endpoint.scheme not in ("http", "https") or not parsed_endpoint.netloc:
        raise CloudflareSolverError(
            "CF_SOLVER_URL must include an http:// or https:// scheme and host "
            "(e.g. http://127.0.0.1:8191/v1)."
        )

    safe_endpoint = _redact_url(endpoint)
    payload = {
        "cmd": "request.get",
        "url": url,
        "maxTimeout": CF_SOLVER_TIMEOUT * 1000,
    }
    logger.info(f"Requesting Cloudflare clearance for {url} via FlareSolverr at {safe_endpoint}...")
    try:
        response = requests.post(
            endpoint,
            json=payload,
            timeout=CF_SOLVER_TIMEOUT + CF_SOLVER_HTTP_TIMEOUT_MARGIN,
        )
    except requests.exceptions.Timeout as e:
        raise CloudflareSolverError(f"FlareSolverr at {safe_endpoint} timed out: {e}") from e
    except requests.exceptions.RequestException as e:
        raise CloudflareSolverError(f"Could not reach FlareSolverr at {safe_endpoint}: {e}") from e

    try:
        data = response.json()
    except ValueError:
        data = None
    if not isinstance(data, dict):
        raise CloudflareSolverError(
            f"FlareSolverr returned a non-JSON response (HTTP {response.status_code})."
        )

    # FlareSolverr reports failures as `status: "error"` with a `message` field;
    # HTTP errors with a `detail` field are also handled for compatible solvers.
    if response.status_code >= 400 or data.get("status") != "ok":
        message = data.get("message") or data.get("detail") or "unknown error"
        raise CloudflareSolverError(
            f"FlareSolverr failed (HTTP {response.status_code}): {message}"
        )

    solution = data.get("solution")
    if not isinstance(solution, dict):
        raise CloudflareSolverError("FlareSolverr response did not include a solution.")

    solution_headers = solution.get("headers")
    html = solution.get("response") or ""
    if (
        (isinstance(solution_headers, dict) and _has_cf_mitigated_challenge_header(solution_headers))
        or _contains_cloudflare_challenge(html)
    ):
        raise CloudflareSolverError(
            "FlareSolverr returned a Cloudflare challenge page; the challenge was not solved."
        )

    solution_status = solution.get("status")
    if isinstance(solution_status, int) and solution_status >= 400:
        raise CloudflareSolverError(
            f"FlareSolverr received HTTP {solution_status} from {url}."
        )

    cookies = [
        cookie
        for cookie in solution.get("cookies") or []
        if isinstance(cookie, dict) and cookie.get("name")
    ]
    cookie_names = sorted(cookie["name"] for cookie in cookies)
    logger.info(f"FlareSolverr returned {len(cookies)} cookie(s).")
    logger.debug(f"FlareSolverr cookie names: {', '.join(cookie_names) or '(none)'}")
    if "cf_clearance" not in cookie_names:
        logger.debug(
            "No cf_clearance cookie was returned; Cloudflare may not have challenged FlareSolverr."
        )

    return {
        "url": solution.get("url") or url,
        "cookies": cookies,
        "user_agent": solution.get("userAgent") or "",
        "html": html,
    }


def _apply_solver_result_to_session(session, result):
    """Copy FlareSolverr cookies and User-Agent into an LCG HTTP session."""
    for cookie in result["cookies"]:
        raw_value = cookie.get("value")
        session.cookies.set(
            cookie["name"],
            "" if raw_value is None else str(raw_value),
            domain=cookie.get("domain") or "",
            path=cookie.get("path") or "/",
        )
    # Cloudflare binds cf_clearance to the User-Agent that solved the challenge.
    if result["user_agent"]:
        session.headers["User-Agent"] = result["user_agent"]


def _create_lcg_session():
    """
    Create the HTTP session used for LCG requests.

    Uses curl_cffi browser TLS impersonation when LCG_IMPERSONATE is set and
    curl_cffi is installed; otherwise uses a `requests.Session`.
    """
    impersonate = (LCG_IMPERSONATE or "").strip()
    if impersonate:
        if curl_requests is not None:
            logger.info(
                f"Using curl_cffi '{impersonate}' browser impersonation for LCG requests."
            )
            return curl_requests.Session(impersonate=impersonate)
        logger.warning(
            "LCG_IMPERSONATE is set but curl_cffi is not installed "
            "(pip install curl_cffi). Falling back to requests."
        )

    session = requests.Session()
    session.headers.update(HEADERS)
    return session


def _fetch_lcg_login_page(session):
    """Return the LCG login page HTML, using FlareSolverr when configured."""
    if _get_cf_solver_endpoint():
        result = solve_cloudflare_challenge(LOGIN_URL)
        _apply_solver_result_to_session(session, result)
        if "ci_csrf_token" in result["html"]:
            return result["html"]
        logger.debug(
            "FlareSolverr HTML did not contain the login form. Fetching login page with its cookies..."
        )

    logger.debug(f"Fetching login page from {LOGIN_URL}...")
    login_page_response = session.get(LOGIN_URL, timeout=LCG_REQUEST_TIMEOUT)
    _raise_if_cloudflare_blocked(login_page_response, "login page")
    login_page_response.raise_for_status()
    return login_page_response.text


def login_and_download_pull_list(is_dry_run=False):
    """
    Logs into League of Comic Geeks, downloads the pull list Excel file,
    and returns its path.

    When CF_SOLVER_URL is set, the login page is loaded through FlareSolverr
    and the returned Cloudflare clearance cookies and User-Agent are reused for the
    login POST and Excel export download.

    Args:
        is_dry_run (bool, optional): If True, marks Discord notifications as dry runs.

    Returns:
        str or None: The path to the downloaded Excel file if successful, otherwise None.
    """
    if not LCG_USERNAME or not LCG_PASSWORD:
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: LCG Credentials Missing",
            description="LCG_USERNAME or LCG_PASSWORD not set. Cannot download pull list.",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return None

    solver_configured = bool(_get_cf_solver_endpoint())

    try:
        with _create_lcg_session() as session:
            login_page_html = _fetch_lcg_login_page(session)
            csrf_token = _extract_csrf_token(login_page_html)

            if csrf_token is not None:
                logger.debug("Extracted CSRF token.")
            else:
                logger.error(
                    "CSRF token not found. Website structure might have changed."
                )
                send_discord_notification(
                    webhook_url=DISCORD_WEBHOOK_URL,
                    title="Error: LCG CSRF Token",
                    description="LCG CSRF token not found during login. Website structure might have changed.",
                    color=0xFF0000,
                    is_dry_run=is_dry_run,
                )
                return None

            payload = {
                "username": LCG_USERNAME,
                "password": LCG_PASSWORD,
                "ci_csrf_token": csrf_token,
                "submit": "Continue »",
            }

            logger.debug(f"Attempting to log in to {LOGIN_URL}...")
            login_response = session.post(
                LOGIN_URL,
                data=payload,
                allow_redirects=True,
                timeout=LCG_REQUEST_TIMEOUT,
            )
            _raise_if_cloudflare_blocked(login_response, "login")
            login_response.raise_for_status()

            if "My Comics" in login_response.text or "member" in str(login_response.url):
                logger.info("Successfully logged in to League of Comic Geeks!")
                time.sleep(2)

                logger.debug(f"Attempting to download Excel file from {EXPORT_URL}...")
                excel_response = session.get(EXPORT_URL, timeout=LCG_REQUEST_TIMEOUT)
                _raise_if_cloudflare_blocked(excel_response, "export download")
                excel_response.raise_for_status()

                content_type = (excel_response.headers.get("content-type") or "").lower()
                excel_content = excel_response.content or b""
                if not excel_content:
                    logger.error(
                        "LCG returned an empty response instead of the pull-list Excel export."
                    )
                    send_discord_notification(
                        webhook_url=DISCORD_WEBHOOK_URL,
                        title="Error: Excel Download Failed",
                        description=(
                            "LCG returned an empty response instead of the pull-list Excel export. "
                            "The login session may have expired or been blocked."
                        ),
                        color=0xFF0000,
                        is_dry_run=is_dry_run,
                    )
                    return None

                leading_bytes = excel_content.lstrip()[:20].lower()
                if "text/html" in content_type or leading_bytes.startswith(
                    (b"<!doctype", b"<html")
                ):
                    logger.error(
                        "LCG returned an HTML page instead of the pull-list Excel export."
                    )
                    send_discord_notification(
                        webhook_url=DISCORD_WEBHOOK_URL,
                        title="Error: Excel Download Failed",
                        description=(
                            "LCG returned an HTML page instead of the pull-list Excel export. "
                            "The login session may have expired or been blocked."
                        ),
                        color=0xFF0000,
                        is_dry_run=is_dry_run,
                    )
                    return None

                if excel_response.status_code == 200:
                    os.makedirs(
                        os.path.dirname(OUTPUT_FILENAME) or ".", exist_ok=True
                    )
                    with open(OUTPUT_FILENAME, "wb") as f:
                        f.write(excel_content)
                    logger.info(
                        f"Excel file downloaded successfully to {OUTPUT_FILENAME}"
                    )
                    return OUTPUT_FILENAME
                else:
                    send_discord_notification(
                        webhook_url=DISCORD_WEBHOOK_URL,
                        title="Error: Excel Download Failed",
                        description=f"Failed to download Excel file from LCG. Status code: {excel_response.status_code}",
                        color=0xFF0000,
                        is_dry_run=is_dry_run,
                    )
                    return None
            else:
                logger.error("Login failed. Check LCG username/password.")
                send_discord_notification(
                    webhook_url=DISCORD_WEBHOOK_URL,
                    title="Error: LCG Login Failed",
                    description="LCG login failed. Check username/password.",
                    color=0xFF0000,
                    is_dry_run=is_dry_run,
                )
                return None

    except CloudflareSolverError as e:
        logger.error(f"FlareSolverr could not obtain LCG clearance: {e}")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: FlareSolverr Failed",
            description=(
                f"{e}\n\n"
                "Check that the FlareSolverr container is running and reachable."
            ),
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return None
    except LCGCloudflareBlocked as e:
        if solver_configured:
            logger.error(
                f"{e} FlareSolverr's clearance cookies were rejected. Ensure FlareSolverr "
                "and ComicGrabr share the same public IP, or try LCG_IMPERSONATE=chrome."
            )
            send_discord_notification(
                webhook_url=DISCORD_WEBHOOK_URL,
                title="Error: LCG Still Challenged After FlareSolverr",
                description=(
                    f"{e}\n\nThe Cloudflare clearance cookies from FlareSolverr were rejected. "
                    "Ensure the FlareSolverr container and ComicGrabr use the same public IP "
                    "(no VPN container), or set LCG_IMPERSONATE=chrome with curl_cffi installed."
                ),
                color=0xFF0000,
                is_dry_run=is_dry_run,
            )
        else:
            logger.error(
                f"{e} Configure CF_SOLVER_URL with FlareSolverr "
                "(see README 'Cloudflare Protection')."
            )
            send_discord_notification(
                webhook_url=DISCORD_WEBHOOK_URL,
                title="Error: LCG Blocked by Cloudflare",
                description=(
                    f"{e}\n\nConfigure CF_SOLVER_URL with a FlareSolverr "
                    "container (see README 'Cloudflare Protection'), or run ComicGrabr "
                    "with --excel-file using a manually downloaded export."
                ),
                color=0xFF0000,
                is_dry_run=is_dry_run,
            )
        return None
    except _lcg_request_exceptions() as e:
        logger.error(f"A network or HTTP error occurred during LCG interaction: {e}")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error during LCG Interaction",
            description=f"A network or HTTP error occurred during LCG login/download: {e}",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return None
    except Exception as e:
        logger.error(
            f"An unexpected error occurred during LCG interaction: {e}", exc_info=True
        )
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Unexpected Error during LCG Interaction",
            description=f"An unexpected error occurred during LCG interaction: {e}",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return None


def _parse_excel_release_date(cell, datemode):
    """Parse an xlrd cell into a `datetime.date`, or return None if unparseable."""
    if cell.ctype == xlrd.XL_CELL_EMPTY:
        return None
    if cell.ctype == xlrd.XL_CELL_DATE:
        return xlrd.xldate_as_datetime(cell.value, datemode).date()

    raw_str = str(cell.value).strip()
    if not raw_str:
        return None

    for date_format in ("%Y-%m-%d", "%m/%d/%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(raw_str, date_format).date()
        except ValueError:
            continue
    return None


def update_json_pull_list_from_excel(excel_file_path, is_dry_run=False):
    """
    Parses the Excel file (Pulls sheet, Comic and Release columns)
    and updates the JSON pull list file with current and future releases.

    Args:
        excel_file_path (str): The path to the downloaded Excel pull list file.
        is_dry_run (bool, optional): If True, parse and validate the Excel file
            without overwriting `pull_list.json` on disk.

    Returns:
        bool: True if the JSON pull list was successfully updated (or validated in
            dry-run mode), False otherwise.
    """
    if not os.path.exists(excel_file_path):
        logger.error(f"Error: Excel file not found at {excel_file_path}")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: Excel File Not Found",
            description=f"Excel pull list file not found at {excel_file_path}. Cannot update JSON.",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return False

    logger.info(
        f"Processing Excel file '{excel_file_path}' to update JSON pull list..."
    )
    try:
        logger.debug(
            "Attempting to parse Excel file with xlrd (for .xls format), ignoring corruption..."
        )
        workbook = xlrd.open_workbook_xls(
            excel_file_path, ignore_workbook_corruption=True
        )
        sheet = workbook.sheet_by_name("Pulls")
    except Exception as e:
        logger.critical(f"Error reading Excel file or 'Pulls' sheet: {e}.")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Critical Error: Excel Read Failure",
            description=f"Could not read Excel file or 'Pulls' sheet from '{excel_file_path}'. Details: {e}",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return False

    if sheet.nrows == 0:
        logger.error("Error: Excel 'Pulls' sheet is empty.")
        return False

    detected_columns = [str(sheet.cell_value(0, col)).strip() for col in range(sheet.ncols)]
    logger.debug(f"Excel file columns detected: {detected_columns}")

    if "Comic" not in detected_columns or "Release" not in detected_columns:
        logger.error(
            "Error: Missing 'Comic' or 'Release' column in Excel 'Pulls' sheet."
        )
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: Missing Excel Columns",
            description="Excel 'Pulls' sheet missing 'Comic' or 'Release' column. Cannot update JSON.",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return False

    comic_col = detected_columns.index("Comic")
    release_col = detected_columns.index("Release")

    # Preserve resolved flags from the existing pull_list.json so recent releases
    # retained within the lookback window are not re-searched once already handled.
    resolved_keys = set()
    if os.path.exists(PULL_LIST_DB_FILE):
        for existing in load_pull_list():
            if isinstance(existing, dict) and existing.get("resolved") is True:
                resolved_keys.add(
                    _retry_key(
                        existing.get("comic_name", ""),
                        existing.get("release_date", ""),
                    )
                )

    # Initialize a new map to store comics. We retain recent past releases within
    # PULL_LIST_LOOKBACK_DAYS so a missed daily run cannot silently drop a release.
    new_comics_map = {}
    comics_added_or_updated = 0
    today = datetime.now().date()
    earliest_keep_date = today - timedelta(days=PULL_LIST_LOOKBACK_DAYS)

    for row_idx in range(1, sheet.nrows):
        try:
            comic_cell = sheet.cell(row_idx, comic_col)
            release_cell = sheet.cell(row_idx, release_col)

            if (
                comic_cell.ctype == xlrd.XL_CELL_EMPTY
                or release_cell.ctype == xlrd.XL_CELL_EMPTY
            ):
                logger.debug(
                    f"Skipping row {row_idx}: Missing comic name or release date."
                )
                continue

            # Strip '#' and replace ':' with space, then collapse extra whitespace
            comic_name = " ".join(
                str(comic_cell.value).replace("#", "").replace(":", " ").split()
            )
            if not comic_name:
                continue

            release_date = _parse_excel_release_date(release_cell, workbook.datemode)
            if release_date is None:
                logger.warning(
                    f"Warning: Could not parse release date '{release_cell.value}' for comic '{comic_name}'. Skipping."
                )
                continue

            release_date_str = release_date.strftime("%Y-%m-%d")
            comic_data = {
                "comic_name": comic_name,
                "release_date": release_date_str,  # Store as string
            }
            if _retry_key(comic_name, release_date_str) in resolved_keys:
                comic_data["resolved"] = True

            key = f"{comic_name}-{release_date_str}"

            # Keep releases from the recent lookback window through all future dates
            if release_date >= earliest_keep_date:
                if key not in new_comics_map:
                    comics_added_or_updated += 1
                    logger.debug(
                        f"Adding new comic to JSON: {comic_name} ({release_date_str})"
                    )
                else:
                    logger.debug(
                        f"Updating existing comic in JSON: {comic_name} ({release_date_str})"
                    )
                new_comics_map[key] = comic_data  # Add or update

        except Exception as e:
            logger.warning(
                f"Warning: Could not process row {row_idx} for JSON update. Error: {e}."
            )

    # Convert new map back to list and sort by 'release_date'
    updated_comics_list = list(new_comics_map.values())
    updated_comics_list.sort(key=lambda comic: (comic["release_date"], comic["comic_name"]))

    if is_dry_run:
        logger.info(
            f"[DRY RUN] Would update {PULL_LIST_DB_FILE} with {len(updated_comics_list)} comic(s)."
        )
        return True

    try:
        atomic_write_json(PULL_LIST_DB_FILE, updated_comics_list)
        logger.info(
            f"Successfully updated/added {comics_added_or_updated} comics to {PULL_LIST_DB_FILE}."
        )
        return True
    except OSError as e:
        logger.error(f"Error writing to {PULL_LIST_DB_FILE}: {e}")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: JSON Write Failed",
            description=f"Error writing to JSON pull list file: {e}",
            color=0xFF0000,
        )
        return False



# --- Retry List Management ---


def _retry_key(comic_name, release_date):
    """
    Build a stable key for identifying a comic in the retry queue.

    The original release date is part of the key so the same series/issue text can
    safely coexist with another entry if LCG ever supplies a corrected/revised date.

    Args:
        comic_name (str): Comic name including issue number.
        release_date (str or datetime.date): Original publication/release date.

    Returns:
        tuple: `(comic_name, release_date_string)` suitable for comparisons/deduping.
    """
    if hasattr(release_date, "strftime"):
        release_date = release_date.strftime("%Y-%m-%d")

    return str(comic_name).strip(), str(release_date).strip()


def load_retry_list():
    """
    Load unresolved comics from `retry_list.json`.

    Missing retry files are treated as an empty queue. Malformed top-level JSON is
    reported and also treated as empty rather than crashing the entire comic run.

    Returns:
        list: Retry-entry dictionaries. Each valid entry includes at least
              `comic_name` and `release_date`.
    """
    if not os.path.exists(RETRY_LIST_DB_FILE):
        logger.debug(
            f"Retry list '{RETRY_LIST_DB_FILE}' does not exist yet. Starting with an empty retry queue."
        )
        return []

    try:
        with open(RETRY_LIST_DB_FILE, "r", encoding="utf-8") as f:
            retry_list = json.load(f)
    except (json.JSONDecodeError, OSError) as e:
        logger.error(f"Error reading or parsing {RETRY_LIST_DB_FILE}: {e}")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: Retry List Read Failed",
            description=f"Could not read or parse `{RETRY_LIST_DB_FILE}`: {e}",
            color=0xFF0000,
        )
        return []

    if not isinstance(retry_list, list):
        logger.error(
            f"Retry list '{RETRY_LIST_DB_FILE}' must contain a JSON list. Ignoring invalid contents."
        )
        return []

    # Keep only entries with the two fields required for searching. Additional
    # metadata fields are preserved exactly as stored.
    valid_entries = []
    for entry in retry_list:
        if not isinstance(entry, dict):
            logger.warning(f"Ignoring malformed retry entry: {entry!r}")
            continue

        comic_name = entry.get("comic_name")
        release_date = entry.get("release_date")
        if not comic_name or not release_date:
            logger.warning(f"Ignoring incomplete retry entry: {entry!r}")
            continue

        try:
            datetime.strptime(str(release_date), "%Y-%m-%d")
        except ValueError:
            logger.warning(
                f"Ignoring retry entry with invalid release date '{release_date}': {comic_name}"
            )
            continue

        valid_entries.append(entry)

    return valid_entries


def save_retry_list(retry_list, is_dry_run=False):
    """
    Persist the retry queue to disk using an atomic file replacement.

    An empty retry queue is intentionally written as `[]` rather than deleting the
    file. This makes it immediately obvious that the queue exists and is empty.

    Args:
        retry_list (list): Retry-entry dictionaries to save.
        is_dry_run (bool, optional): If True, do not change the retry file.

    Returns:
        bool: True when the queue was saved (or intentionally skipped in dry-run
              mode), otherwise False.
    """
    if is_dry_run:
        logger.debug(
            f"[DRY RUN] Would save {len(retry_list)} entr{'y' if len(retry_list) == 1 else 'ies'} to {RETRY_LIST_DB_FILE}."
        )
        return True

    # Sort for predictable, human-readable JSON. Metadata remains attached to its
    # original comic entry.
    retry_list.sort(
        key=lambda item: (
            item.get("release_date", "9999-12-31"),
            item.get("comic_name", ""),
        )
    )

    try:
        atomic_write_json(RETRY_LIST_DB_FILE, retry_list)
        logger.info(
            f"Retry list saved: {len(retry_list)} pending comic(s) in "
            f"{RETRY_LIST_DB_FILE}."
        )
        return True
    except OSError as e:
        logger.error(f"Error saving retry list '{RETRY_LIST_DB_FILE}': {e}")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: Retry List Write Failed",
            description=f"Could not save `{RETRY_LIST_DB_FILE}`: {e}",
            color=0xFF0000,
        )
        return False


def add_or_update_retry(retry_list, comic, failure_reason, is_dry_run=False):
    """
    Add a failed comic to the retry queue or update its existing retry metadata.

    The original publication date is never changed. Instead, failures are tracked
    independently with retry counters/timestamps so future LCG pull-list refreshes
    cannot erase unresolved comics.

    Args:
        retry_list (list): In-memory retry queue.
        comic (dict): Processing dictionary containing `series_name` and
                      `release_date` (a date object).
        failure_reason (str): Short machine/human-readable description of why the
                              comic remains unresolved.
        is_dry_run (bool, optional): If True, do not mutate or save retry state.

    Returns:
        bool: True when retry state was updated/saved, False otherwise.
    """
    comic_name = comic["series_name"]
    release_date = comic["release_date"]
    key = _retry_key(comic_name, release_date)
    now_string = datetime.now().isoformat(timespec="seconds")

    if is_dry_run:
        logger.info(
            f"[DRY RUN] Would add/update retry entry for {comic_name} ({key[1]}): {failure_reason}"
        )
        return True

    for entry in retry_list:
        if _retry_key(entry.get("comic_name"), entry.get("release_date")) == key:
            new_retry_count = int(entry.get("retry_count", 0)) + 1
            if MAX_RETRY_ATTEMPTS > 0 and new_retry_count >= MAX_RETRY_ATTEMPTS:
                logger.warning(
                    f"Retiring {comic_name} ({key[1]}) from retry list after "
                    f"{new_retry_count} failed attempt(s). Last reason: {failure_reason}"
                )
                retry_list[:] = [
                    item
                    for item in retry_list
                    if _retry_key(item.get("comic_name"), item.get("release_date"))
                    != key
                ]
                send_discord_notification(
                    webhook_url=DISCORD_WEBHOOK_URL,
                    title="Comic Retired from Retry Queue",
                    description=(
                        f"**{comic_name}** ({key[1]}) reached the maximum of "
                        f"{MAX_RETRY_ATTEMPTS} retry attempts and was removed from "
                        f"`retry_list.json`.\nLast failure: {failure_reason}"
                    ),
                    color=0xFF8C00,
                    is_dry_run=is_dry_run,
                )
                return save_retry_list(retry_list)

            entry["retry_count"] = new_retry_count
            entry["last_attempt_at"] = now_string
            entry["last_failure_reason"] = failure_reason
            logger.info(
                f"Updated retry entry for {comic_name} ({key[1]}). "
                f"Retry count: {entry['retry_count']}. Reason: {failure_reason}"
            )
            return save_retry_list(retry_list)

    retry_entry = {
        "comic_name": comic_name,
        "release_date": key[1],
        "retry_count": 1,
        "first_failed_at": now_string,
        "last_attempt_at": now_string,
        "last_failure_reason": failure_reason,
    }
    retry_list.append(retry_entry)
    logger.info(
        f"Added {comic_name} ({key[1]}) to retry list. Reason: {failure_reason}"
    )
    return save_retry_list(retry_list)


def remove_from_retry_list(retry_list, comic, resolution, is_dry_run=False):
    """
    Remove a resolved comic from the retry queue.

    A comic is considered resolved when its download is successfully queued or
    AirDC++ reports that the same file already exists on disk/in the download queue.

    Args:
        retry_list (list): In-memory retry queue.
        comic (dict): Processing dictionary containing `series_name` and
                      `release_date`.
        resolution (str): Description used in the log (for example, `queued` or
                          `already exists`).
        is_dry_run (bool, optional): If True, do not mutate or save retry state.

    Returns:
        bool: True if an entry was removed, False if no matching retry entry was
              present (or if running in dry-run mode).
    """
    comic_name = comic["series_name"]
    key = _retry_key(comic_name, comic["release_date"])

    matching_indexes = [
        index
        for index, entry in enumerate(retry_list)
        if _retry_key(entry.get("comic_name"), entry.get("release_date")) == key
    ]

    if not matching_indexes:
        return False

    if is_dry_run:
        logger.info(
            f"[DRY RUN] Would remove resolved retry entry for {comic_name} ({key[1]}): {resolution}"
        )
        return False

    # Remove every duplicate matching entry defensively, even though normal writes
    # keep the queue deduplicated by comic name + release date.
    retry_list[:] = [
        entry
        for entry in retry_list
        if _retry_key(entry.get("comic_name"), entry.get("release_date")) != key
    ]

    logger.info(
        f"Resolved retry entry for {comic_name} ({key[1]}): {resolution}. Removed from {RETRY_LIST_DB_FILE}."
    )
    save_retry_list(retry_list)
    return True


def load_pull_list():
    """
    Load the current/upcoming pull list from `pull_list.json`.

    Returns:
        list: Comic dictionaries from the pull-list database, or an empty list if
              the file is missing/unreadable.
    """
    if not os.path.exists(PULL_LIST_DB_FILE):
        logger.warning(
            f"JSON pull list file '{PULL_LIST_DB_FILE}' not found."
        )
        return []

    try:
        with open(PULL_LIST_DB_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (json.JSONDecodeError, OSError) as e:
        logger.error(f"Error reading or parsing {PULL_LIST_DB_FILE}: {e}")
        return []

    if not isinstance(data, list):
        logger.error(f"{PULL_LIST_DB_FILE} must contain a JSON list.")
        return []

    return data


def mark_pull_list_resolved(pull_list, comic, is_dry_run=False):
    """
    Mark a comic entry in `pull_list.json` as resolved so it is not re-searched
    during the `PULL_LIST_LOOKBACK_DAYS` retention window.
    """
    key = _retry_key(comic["series_name"], comic["release_date"])
    changed = False

    for entry in pull_list:
        if not isinstance(entry, dict):
            continue
        if _retry_key(entry.get("comic_name"), entry.get("release_date")) == key:
            if entry.get("resolved") is not True:
                if is_dry_run:
                    logger.debug(
                        f"[DRY RUN] Would mark {comic['series_name']} ({key[1]}) as resolved in {PULL_LIST_DB_FILE}."
                    )
                    return False
                entry["resolved"] = True
                changed = True

    if not changed:
        return False

    try:
        atomic_write_json(PULL_LIST_DB_FILE, pull_list)
        logger.debug(
            f"Marked {comic['series_name']} ({key[1]}) as resolved in {PULL_LIST_DB_FILE}."
        )
        return True
    except OSError as e:
        logger.error(f"Error updating resolved state in {PULL_LIST_DB_FILE}: {e}")
        return False


def build_comics_to_process(
    pull_list,
    retry_list,
    today_date,
    include_today_releases,
    lookback_days=None,
):
    """
    Build a deduplicated work list from recent/today's unresolved pull-list releases
    and all entries in the persistent retry queue.

    Retry entries are always eligible because they represent unresolved work. Pull-list
    releases dated within `[today_date - lookback_days, today_date]` (and not already
    marked `resolved: True`) are included when `include_today_releases` is True. This
    ensures Tuesday/Thursday releases are still caught even if a daily run was missed.

    Args:
        pull_list (list): Current/recent/upcoming LCG pull-list entries.
        retry_list (list): Persistent unresolved retry entries.
        today_date (datetime.date): Current local date.
        include_today_releases (bool): Whether due pull-list releases should be
                                       included alongside retries.
        lookback_days (int, optional): Past days to check in `pull_list`. Defaults
                                       to `PULL_LIST_LOOKBACK_DAYS`.

    Returns:
        list: Processing dictionaries containing `series_name`, `release_date`, and
              `source`.
    """
    if lookback_days is None:
        lookback_days = PULL_LIST_LOOKBACK_DAYS

    earliest_due_date = today_date - timedelta(days=max(0, lookback_days))
    comics_map = {}

    if include_today_releases:
        for comic_data in pull_list:
            if not isinstance(comic_data, dict):
                continue
            if comic_data.get("resolved") is True:
                continue

            try:
                release_date_obj = datetime.strptime(
                    comic_data.get("release_date", ""), "%Y-%m-%d"
                ).date()
            except (TypeError, ValueError):
                logger.warning(
                    f"Skipping pull-list entry with invalid release date: {comic_data!r}"
                )
                continue

            if not (earliest_due_date <= release_date_obj <= today_date):
                continue

            comic_name = comic_data.get("comic_name")
            if not comic_name:
                continue

            key = _retry_key(comic_name, release_date_obj)
            comics_map[key] = {
                "series_name": comic_name,
                "release_date": release_date_obj,
                "source": "release",
            }

    for retry_entry in retry_list:
        try:
            release_date_obj = datetime.strptime(
                retry_entry.get("release_date", ""), "%Y-%m-%d"
            ).date()
        except (TypeError, ValueError):
            logger.warning(
                f"Skipping retry entry with invalid release date: {retry_entry!r}"
            )
            continue

        comic_name = retry_entry.get("comic_name")
        if not comic_name:
            continue

        key = _retry_key(comic_name, release_date_obj)
        if key in comics_map:
            comics_map[key]["source"] = "release+retry"
        else:
            comics_map[key] = {
                "series_name": comic_name,
                "release_date": release_date_obj,
                "source": "retry",
            }

    return list(comics_map.values())


# --- AirDC++ Interaction ---


class DownloadStatus(Enum):
    """Explicit outcome returned by `download_airdcpp()`."""

    QUEUED = "queued"
    SKIPPED = "skipped"
    FAILED = "failed"


def _get_airdcpp_base_url():
    """Return `AIRDCPP_API_URL` normalized with a single trailing slash, or None."""
    if not AIRDCPP_API_URL:
        return None
    return AIRDCPP_API_URL.rstrip("/") + "/"


def _get_airdcpp_session():
    """Return a shared `requests.Session` for AirDC++ API calls."""
    global _AIRDCPP_SESSION
    if _AIRDCPP_SESSION is None:
        _AIRDCPP_SESSION = requests.Session()
    return _AIRDCPP_SESSION


def get_bearer_token(is_dry_run=False, force_refresh=False):
    """
    Obtains a Bearer token from the AirDC++ API for authentication.

    Args:
        is_dry_run (bool, optional): If True, indicates a dry run, affecting notifications. Defaults to False.
        force_refresh (bool, optional): If True, ignores any cached token and re-authenticates.

    Returns:
        str or None: The Bearer token string if successful, otherwise None.
    """
    global AIRDCPP_AUTH_TOKEN
    if AIRDCPP_AUTH_TOKEN and not force_refresh:  # Reuse token if already obtained
        logger.debug("Reusing existing AirDC++ Bearer token.")
        return AIRDCPP_AUTH_TOKEN

    base_url = _get_airdcpp_base_url()
    if not base_url or not AIRDCPP_USERNAME or not AIRDCPP_PASSWORD:
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: AirDC++ Credentials Missing",
            description="AirDC++ API URL or credentials not set. Cannot obtain Bearer token.",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return None

    auth_endpoint = f"{base_url}sessions/authorize"
    auth_data = {
        "username": AIRDCPP_USERNAME,
        "password": AIRDCPP_PASSWORD,
        "max_inactivity": 3600,  # Token valid for 1 hour of inactivity
    }

    logger.debug(f"Attempting to obtain Bearer token from {auth_endpoint}...")
    try:
        response = _get_airdcpp_session().post(auth_endpoint, json=auth_data, timeout=10)
        response.raise_for_status()
        auth_response = response.json()

        if "auth_token" in auth_response:
            AIRDCPP_AUTH_TOKEN = auth_response["auth_token"]
            logger.info("Successfully obtained AirDC++ Bearer token.")
            return AIRDCPP_AUTH_TOKEN
        else:
            logger.error("Bearer token not found in AirDC++ authorization response.")
            send_discord_notification(
                webhook_url=DISCORD_WEBHOOK_URL,
                title="Error: Bearer Token Missing",
                description="Bearer token not found in AirDC++ authorization response.",
                color=0xFF0000,
                is_dry_run=is_dry_run,
            )
            return None
    except requests.exceptions.Timeout:
        logger.warning("AirDC++ token authorization timed out.")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Warning: AirDC++ Timeout",
            description="AirDC++ token authorization timed out.",
            color=0xFF8C00,
            is_dry_run=is_dry_run,
        )
        return None
    except requests.exceptions.RequestException as e:
        logger.error(f"Error obtaining AirDC++ Bearer token: {e}")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: AirDC++ Token Failed",
            description=f"Error obtaining AirDC++ Bearer token: {e}",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return None


def get_airdcpp_auth_headers(is_dry_run=False, force_refresh=False):
    """
    Returns authentication headers for AirDC++ API using the Bearer token.

    Args:
        is_dry_run (bool, optional): If True, indicates a dry run, affecting token acquisition notifications. Defaults to False.
        force_refresh (bool, optional): If True, forces a fresh token before returning headers.

    Returns:
        dict: A dictionary containing the Authorization header, or an empty dictionary if authentication fails.
    """
    token = get_bearer_token(is_dry_run=is_dry_run, force_refresh=force_refresh)
    if token:
        return {"Authorization": f"Bearer {token}"}
    return {}


def _airdcpp_request(method, endpoint, is_dry_run=False, **kwargs):
    """
    Execute an authenticated AirDC++ API request via the shared session.

    Automatically refreshes the Bearer token once if AirDC++ responds with HTTP 401.
    """
    headers = get_airdcpp_auth_headers(is_dry_run=is_dry_run)
    if not headers:
        return None

    session = _get_airdcpp_session()
    response = session.request(method, endpoint, headers=headers, **kwargs)
    if response.status_code == 401:
        logger.warning("AirDC++ returned 401 Unauthorized. Refreshing Bearer token...")
        headers = get_airdcpp_auth_headers(is_dry_run=is_dry_run, force_refresh=True)
        if not headers:
            return response
        response = session.request(method, endpoint, headers=headers, **kwargs)
    return response


def _delete_search_instance(session_search_id, is_dry_run=False):
    """Best-effort cleanup of a temporary AirDC++ search instance."""
    base_url = _get_airdcpp_base_url()
    if not base_url or not session_search_id:
        return
    try:
        response = _airdcpp_request(
            "DELETE",
            f"{base_url}search/{session_search_id}",
            is_dry_run=is_dry_run,
            timeout=10,
        )
        if response is not None and response.ok:
            logger.debug(f"  Cleaned up AirDC++ search instance {session_search_id}.")
    except requests.exceptions.RequestException as e:
        logger.debug(
            f"  Could not delete AirDC++ search instance {session_search_id}: {e}"
        )


def is_late_year_rollover_eligible(release_date, expected_year):
    """Return True if an October-December release may legitimately carry `expected_year + 1`."""
    return (
        release_date is not None
        and release_date.year == expected_year
        and release_date.month >= LATE_YEAR_ROLLOVER_START_MONTH
    )

ISSUE_PATTERN = r"\d+(?:\.\d+)?[A-Za-z]*"


def normalize_title(text):
    """
    Normalize comic titles for comparison.

    Examples:
        "Dungeons & Dragons - Ravenloft"
        "Dungeons and Dragons Ravenloft"

    become effectively equivalent.
    """
    text = unicodedata.normalize("NFKD", str(text)).casefold()

    # Treat & and "and" equivalently
    text = text.replace("&", " and ")

    # Normalize punctuation/dashes
    text = re.sub(r"[’'`:–—_\-]+", " ", text)

    # Remove remaining punctuation
    text = re.sub(r"[^a-z0-9]+", " ", text)

    return " ".join(text.split())


def normalize_issue(issue):
    """
    Normalize issue numbers.

    001 -> 1
    019 -> 19
    1A  -> 1a
    1.1 -> 1.1
    """
    issue = str(issue).strip().casefold()

    match = re.fullmatch(r"0*(\d+)(.*)", issue)
    if not match:
        return issue

    number = str(int(match.group(1)))
    suffix = match.group(2)

    return number + suffix


def parse_requested_comic(comic_name):
    """
    Split an LCG comic name into series title and issue number.

    Supports both numbered issues and unnumbered one-shots/specials:
        "Absolute Flash 19" -> {"title": "Absolute Flash", "issue": "19"}
        "X-Men 37" -> {"title": "X-Men", "issue": "37"}
        "Batman The Long Halloween Special" -> {"title": "Batman The Long Halloween Special", "issue": None}
    """
    cleaned = str(comic_name).strip() if comic_name is not None else ""
    if not cleaned:
        return None

    match = re.match(
        rf"^(?P<title>.+?)\s+#?(?P<issue>{ISSUE_PATTERN})\s*$",
        cleaned,
        re.IGNORECASE,
    )

    if match:
        return {
            "title": match.group("title").strip(),
            "issue": normalize_issue(match.group("issue")),
        }

    # Unnumbered one-shot / special / graphic novel
    return {
        "title": cleaned,
        "issue": None,
    }


def parse_result_filename(path):
    """
    Parse common scene/comic filenames (both numbered issues and unnumbered one-shots).

    Examples:
        "Absolute Flash 018 (2026) (Digital) (F) (Shan-Empire).cbz"
            -> {"title": "Absolute Flash", "issue": "18", "year": 2026}
        "Batman The Long Halloween Special (2026) (Digital).cbz"
            -> {"title": "Batman The Long Halloween Special", "issue": None, "year": 2026}
    """
    filename = PurePosixPath(path).stem

    match = re.match(
        rf"^(?P<title>.+?)\s+#?(?P<issue>{ISSUE_PATTERN})"
        rf"\s*\((?P<year>(?:19|20)\d{{2}})\)",
        filename,
        re.IGNORECASE,
    )

    if match:
        return {
            "title": match.group("title").strip(),
            "issue": normalize_issue(match.group("issue")),
            "year": int(match.group("year")),
        }

    oneshot_match = re.match(
        r"^(?P<title>.+?)\s*\((?P<year>(?:19|20)\d{2})\)",
        filename,
        re.IGNORECASE,
    )
    if oneshot_match:
        return {
            "title": oneshot_match.group("title").strip(),
            "issue": None,
            "year": int(oneshot_match.group("year")),
        }

    return None


def validate_comic_result(
    comic_name,
    result_path,
    expected_year,
    release_date=None,
):
    """
    Validate an AirDC++ result against the requested comic.

    Validation normally requires the filename year to match the comic's actual
    release year. For comics released late in the calendar year (October through
    December), publishers/distributors may label an issue with the following
    year's cover date. In that specific case, ``expected_year + 1`` is allowed
    only when both the issue number and normalized series title match exactly.

    Args:
        comic_name (str): Requested comic title including the issue number (or
            one-shot title without an issue number).
        result_path (str): Candidate AirDC++ file path.
        expected_year (int): Calendar year of the actual release date.
        release_date (date, optional): Actual comic release date. Supplying this
            enables the narrow late-year cover-date rollover exception.

    Returns:
        tuple: ``(score, reason)``. ``score`` is None when the candidate should
        be rejected.
    """

    requested = parse_requested_comic(comic_name)
    candidate = parse_result_filename(result_path)

    if requested is None:
        return None, f"Unable to parse requested comic: {comic_name}"

    if candidate is None:
        return None, "Unable to parse candidate filename"

    # HARD GATE #1: issue number must always match exactly (None == None for one-shots).
    if candidate["issue"] != requested["issue"]:
        return (
            None,
            f"Issue mismatch: wanted {requested['issue']}, "
            f"found {candidate['issue']}",
        )

    requested_title = normalize_title(requested["title"])
    candidate_title = normalize_title(candidate["title"])

    # Determine whether this request is eligible for the narrow cover-date
    # rollover exception. October-December releases may legitimately appear as
    # the following year in publisher/distributor filenames.
    late_year_release = is_late_year_rollover_eligible(release_date, expected_year)

    rollover_year_match = (
        late_year_release
        and candidate["year"] == expected_year + 1
    )

    # HARD GATE #2: filename year.
    #
    # Normal case: candidate year must equal expected_year.
    # Late-year exception: expected_year + 1 is accepted only with an exact
    # normalized title match. This prevents a loose title-similarity match from
    # using the rollover exception to select a different series.
    if candidate["year"] != expected_year and not rollover_year_match:
        allowed_years = str(expected_year)
        if late_year_release:
            allowed_years += (
                f" or {expected_year + 1} for an exact-title late-year rollover"
            )
        return (
            None,
            f"Year mismatch: wanted {allowed_years}, "
            f"found {candidate['year']}",
        )

    if rollover_year_match and candidate_title != requested_title:
        return (
            None,
            "Late-year rollover title mismatch: "
            f"wanted exact normalized title '{requested_title}', "
            f"found '{candidate_title}'",
        )

    similarity = SequenceMatcher(
        None,
        requested_title,
        candidate_title,
    ).ratio()

    # HARD GATE #3: title similarity for normal same-year candidates.
    # One-shots (no issue number) require a stricter threshold to avoid false positives.
    min_similarity = 0.90 if requested["issue"] is None else 0.80
    if similarity < min_similarity:
        return (
            None,
            f"Title mismatch: similarity {similarity:.2f} "
            f"('{requested['title']}' vs '{candidate['title']}')",
        )

    if rollover_year_match:
        return (
            similarity,
            f"Valid late-year cover-date rollover match ({expected_year} release, "
            f"{candidate['year']} filename)",
        )

    return similarity, "Valid match"

def _select_best_validated_match(results, comic_name, expected_year, release_date):
    """Filter and score AirDC++ results, returning the best validated match dict or None."""
    comic_files = [
        r
        for r in results
        if r.get("path")
        and (
            r["path"].lower().endswith(".cbz") or r["path"].lower().endswith(".cbr")
        )
    ]

    if not comic_files:
        return None, "no_comic_files"

    valid_matches = []
    for candidate in comic_files:
        score, reason = validate_comic_result(
            comic_name,
            candidate["path"],
            expected_year,
            release_date=release_date,
        )

        if score is None:
            logger.info(f"  Rejected candidate: {candidate['path']} ({reason})")
            continue

        logger.info(
            f"  Valid candidate: {candidate['path']} (title score: {score:.2f})"
        )

        # Slight preference for CBZ when otherwise equivalent
        cbz_bonus = 0.01 if candidate["path"].lower().endswith(".cbz") else 0
        valid_matches.append((score + cbz_bonus, candidate))

    if not valid_matches:
        return None, "none_passed_validation"

    valid_matches.sort(key=lambda item: item[0], reverse=True)
    best_score, best_match = valid_matches[0]
    logger.info(
        f"  Selected validated match: {best_match.get('path')} "
        f"(score: {best_score:.2f}, ID: {best_match.get('id')})"
    )

    return {
        "id": best_match.get("id"),
        "name": best_match.get("name"),
        "path": best_match.get("path"),
        "size": best_match.get("size"),
        "tth": best_match.get("tth"),
    }, "matched"


def search_airdcpp(comic_name, expected_year, release_date=None, is_dry_run=False):
    """
    Performs the three-step AirDC++ search process:
    1. Creates a search instance.
    2. Executes the hub search (CBZ/CBR filtered first, then unfiltered fallback if needed).
    3. Retrieves results with retries and validates candidates.

    Args:
        comic_name (str): The name of the comic to search for.
        expected_year (int): Calendar year of the actual comic release.
        release_date (date, optional): Actual comic release date. Used to permit
            the tightly constrained next-year cover-date match for October-December
            releases.
        is_dry_run (bool, optional): If True, indicates a dry run, affecting
            notifications. Defaults to False.

    Returns:
        tuple: A tuple containing (dict, str) if a suitable match is found,
               where the dict includes 'id', 'name', 'path', 'size', 'tth' of the best match,
               and the str is the session_search_id.
               Returns (None, str) if no match is found but session_search_id was obtained.
               Returns (None, None) if search instance creation failed.
    """
    base_url = _get_airdcpp_base_url()
    if not base_url:
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: AirDC++ URL Missing",
            description="AIRDCPP_API_URL not set. Cannot perform AirDC++ search.",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return None, None

    if not get_airdcpp_auth_headers(is_dry_run):
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: AirDC++ Auth Failed",
            description="AirDC++ authentication failed. Cannot search.",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return None, None

    patterns_to_try = [f"{comic_name} {expected_year}"]

    # Late-year issues may be distributed with the following year's cover date.
    # Search that year as a fallback as well; validation still requires an exact
    # normalized title and exact issue number before accepting the rollover.
    if is_late_year_rollover_eligible(release_date, expected_year):
        patterns_to_try.append(f"{comic_name} {expected_year + 1}")

    last_session_search_id = None

    for i, search_pattern in enumerate(patterns_to_try):
        is_last_pattern = i == len(patterns_to_try) - 1
        session_search_id = None

        # --- Step 1: Create a search instance (POST /api/v1/search) ---
        search_instance_create_endpoint = f"{base_url}search"
        initial_instance_payload = {
            "pattern": search_pattern,
            "limit": 10,
            "expiration": 5,
        }  # 5 minutes expiration

        logger.debug(
            f"  Attempting to create search instance for '{search_pattern}'..."
        )
        try:
            response = _airdcpp_request(
                "POST",
                search_instance_create_endpoint,
                is_dry_run=is_dry_run,
                json=initial_instance_payload,
                timeout=15,
            )
            if response is None:
                continue
            response.raise_for_status()
            response_json = response.json()

            if "id" in response_json:
                session_search_id = response_json["id"]
                last_session_search_id = session_search_id
                logger.info(
                    f"  Successfully created search instance. Session Search ID: {session_search_id}"
                )
            else:
                logger.error(
                    f"  No 'id' found in search instance creation response for '{search_pattern}'. Cannot proceed."
                )
                if is_last_pattern:
                    send_discord_notification(
                        webhook_url=DISCORD_WEBHOOK_URL,
                        title="Error: AirDC++ Search Instance Failed",
                        description=f"Error creating AirDC++ search instance for '{search_pattern}'. No ID found in response.",
                        color=0xFF8C00,
                        is_dry_run=is_dry_run,
                    )
                continue
        except requests.exceptions.RequestException as e:
            logger.error(
                f"  Error creating search instance for '{search_pattern}': {e}"
            )
            if is_last_pattern:
                send_discord_notification(
                    webhook_url=DISCORD_WEBHOOK_URL,
                    title="Error: AirDC++ Search Instance Creation",
                    description=f"Error creating AirDC++ search instance for '{search_pattern}': {e}",
                    color=0xFF0000,
                    is_dry_run=is_dry_run,
                )
            continue

        try:
            # --- Step 2 & 3: Hub Search + Result Retrieval ---
            # Search both CBZ and CBR extensions first; only fall back to an
            # unfiltered hub search if the extension-filtered search yields no
            # validated match.
            hub_search_execute_endpoint = (
                f"{base_url}search/{session_search_id}/hub_search"
            )
            hub_search_payload_base = {"pattern": search_pattern, "limit": 10}
            hub_search_strategies = [
                (
                    "cbz/cbr",
                    {
                        "query": {
                            **hub_search_payload_base,
                            "file_extensions": ["cbz", "cbr"],
                        }
                    },
                ),
                ("unfiltered", {"query": hub_search_payload_base}),
            ]

            start_index = 0
            count_limit = 100
            max_retries = 3
            initial_delay = 7  # seconds
            delay_increment = 5  # seconds
            results_fetch_endpoint = (
                f"{base_url}search/{session_search_id}/results/{start_index}/{count_limit}"
            )

            for strategy_idx, (strategy_name, payload_attempt) in enumerate(
                hub_search_strategies
            ):
                is_last_attempt = is_last_pattern and (
                    strategy_idx == len(hub_search_strategies) - 1
                )
                hub_search_operation_id = None

                logger.debug(
                    f"  Performing {strategy_name} hub search for '{search_pattern}' "
                    f"(Session ID: {session_search_id})..."
                )
                try:
                    time.sleep(2)
                    response = _airdcpp_request(
                        "POST",
                        hub_search_execute_endpoint,
                        is_dry_run=is_dry_run,
                        json=payload_attempt,
                        timeout=20,
                    )
                    if response is None:
                        continue
                    response.raise_for_status()
                    response_json = response.json()

                    if "search_id" in response_json:
                        hub_search_operation_id = response_json["search_id"]
                        logger.debug(
                            f"  Hub search ({strategy_name}) initiated. Operation ID: {hub_search_operation_id}"
                        )
                    else:
                        logger.debug(
                            f"  No 'search_id' found in {strategy_name} hub search response. Trying next strategy."
                        )
                        continue
                except requests.exceptions.RequestException as e:
                    logger.error(
                        f"  Error during {strategy_name} hub search execution: {e}"
                    )
                    if is_last_attempt:
                        send_discord_notification(
                            webhook_url=DISCORD_WEBHOOK_URL,
                            title="Error: AirDC++ Hub Search Execution",
                            description=f"Error during AirDC++ hub search for '{search_pattern}': {e}",
                            color=0xFF0000,
                            is_dry_run=is_dry_run,
                        )
                    continue

                if not hub_search_operation_id:
                    continue

                results = []
                for attempt in range(max_retries):
                    current_delay = initial_delay + (attempt * delay_increment)
                    logger.debug(
                        f"  Waiting {current_delay} seconds before fetching results "
                        f"(Attempt {attempt + 1}/{max_retries})..."
                    )
                    time.sleep(current_delay)

                    try:
                        response = _airdcpp_request(
                            "GET",
                            results_fetch_endpoint,
                            is_dry_run=is_dry_run,
                            timeout=30,
                        )
                        if response is None:
                            results = []
                            continue
                        response.raise_for_status()
                        results = response.json()

                        if isinstance(results, list) and results:
                            logger.debug(
                                f"  Results found on attempt {attempt + 1} ({strategy_name})."
                            )
                            break
                        logger.debug(
                            f"  No results found on attempt {attempt + 1}. Retrying..."
                        )
                        results = []
                    except requests.exceptions.Timeout:
                        logger.warning(
                            f"  AirDC++ results fetching for '{search_pattern}' timed out on attempt {attempt + 1}."
                        )
                        results = []
                    except requests.exceptions.RequestException as e:
                        logger.error(
                            f"  Error fetching AirDC++ search results for '{search_pattern}' on attempt {attempt + 1}: {e}"
                        )
                        if is_last_attempt:
                            send_discord_notification(
                                webhook_url=DISCORD_WEBHOOK_URL,
                                title="Error: AirDC++ Results Fetching",
                                description=f"Error fetching AirDC++ search results for '{search_pattern}' on attempt {attempt + 1}: {e}",
                                color=0xFF0000,
                                is_dry_run=is_dry_run,
                            )
                        results = []

                if isinstance(results, list) and results:
                    best_match, status = _select_best_validated_match(
                        results, comic_name, expected_year, release_date
                    )
                    if best_match is not None:
                        return best_match, session_search_id
                    if status == "none_passed_validation":
                        logger.info(
                            f"  Search ({strategy_name}) returned comic files, but none passed validation for '{comic_name}'."
                        )
                    else:
                        logger.info(
                            f"  No .cbz/.cbr file found among {strategy_name} results for '{search_pattern}'."
                        )
                else:
                    logger.info(
                        f"  No search results found on AirDC++ for '{search_pattern}' ({strategy_name})."
                    )
        finally:
            _delete_search_instance(session_search_id, is_dry_run=is_dry_run)

    return None, last_session_search_id


def download_airdcpp(file_info, is_dry_run=False):
    """
    Initiates a download on AirDC++ given `file_info` (containing id, name, size, tth).

    Args:
        file_info (dict): A dictionary containing 'id', 'name', 'size', and 'tth' of the file to download.
        is_dry_run (bool, optional): If True, indicates a dry run, affecting notifications. Defaults to False.

    Returns:
        DownloadStatus: `QUEUED` if the download command was sent, `SKIPPED` if
            the file already exists, or `FAILED` otherwise.
    """
    if is_dry_run:
        logger.info(
            f"  [DRY RUN] Would queue download for file ID: {file_info.get('id')} "
            f"(Name: {file_info.get('name')})."
        )
        return DownloadStatus.QUEUED  # Simulate success for dry run

    base_url = _get_airdcpp_base_url()
    if not base_url or not get_airdcpp_auth_headers(is_dry_run):
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: AirDC++ Auth Failed",
            description="AirDC++ authentication failed. Cannot download.",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return DownloadStatus.FAILED

    # Extract required fields for download bundle directly from file_info
    target_name = file_info.get("name")
    size = file_info.get("size")
    tth = file_info.get("tth")

    if target_name is None or size is None or tth is None:
        logger.error(
            f"  Error: Missing 'name', 'size', or 'tth' in file info for {file_info.get('id')}."
        )
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Error: Missing File Details for Download",
            description=f"Missing required file details (name, size, or TTH) for {file_info.get('path', 'unknown comic')}.",
            color=0xFF0000,
            is_dry_run=is_dry_run,
        )
        return DownloadStatus.FAILED

    # --- Queue download bundle (POST /api/v1/queue/bundles/file) ---
    download_bundle_endpoint = f"{base_url}queue/bundles/file"
    download_data = {"target_name": target_name, "size": size, "tth": tth}

    logger.debug(
        f"Attempting to queue download bundle to {download_bundle_endpoint} for '{target_name}'..."
    )
    try:
        response = _airdcpp_request(
            "POST",
            download_bundle_endpoint,
            is_dry_run=is_dry_run,
            json=download_data,
            timeout=10,
        )
        if response is None:
            return DownloadStatus.FAILED
        response.raise_for_status()
        logger.info(f"  Successfully sent download command for '{target_name}'.")
        return DownloadStatus.QUEUED

    except requests.exceptions.Timeout:
        logger.warning(f"  AirDC++ download queue for '{target_name}' timed out.")
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Warning: AirDC++ Download Timeout",
            description=f"AirDC++ download queue for '{target_name}' timed out.",
            color=0xFF8C00,
            is_dry_run=is_dry_run,
        )
        return DownloadStatus.FAILED
    except requests.exceptions.RequestException as e:
        # Check for the specific "File exists" message in the response text
        if (
            e.response is not None
            and "File exists on the disk already" in e.response.text
        ):
            logger.info(
                f"  Download skipped for '{target_name}': File already exists on disk or in queue. (TTH: {tth})"
            )
            send_discord_notification(
                webhook_url=DISCORD_WEBHOOK_URL,
                title="Comic Already Exists",
                description=f"**Skipped:** {target_name}\nThis comic is already on disk or in AirDC++ queue. (TTH: `{tth}`)",
                color=0xFFFF00,  # Yellow for warning/info
                is_dry_run=is_dry_run,
            )
            return DownloadStatus.SKIPPED
        else:
            logger.error(
                f"  Error initiating AirDC++ download for '{target_name}': {e}"
            )
            send_discord_notification(
                webhook_url=DISCORD_WEBHOOK_URL,
                title="Error: AirDC++ Download Failed",
                description=f"Error queuing AirDC++ download for '{target_name}': {e}",
                color=0xFF0000,
                is_dry_run=is_dry_run,
            )
            return DownloadStatus.FAILED


# --- Main Automation Logic ---


def main():
    """
    Main function for the Comic Grabber Bot.

    Normal behavior:
    - Synchronize the LCG pull list on every run (unless `--retry-missing`).
    - Search any pull-list releases scheduled for today (including Tuesday/Wednesday/Thursday releases).
    - On every day, search all unresolved comics in `retry_list.json`.
    - Add failed searches/downloads to the retry list (retiring entries after `MAX_RETRY_ATTEMPTS`).
    - Remove retry entries as soon as a comic is queued or confirmed to already exist.

    Manual retry behavior:
    - `--retry-missing` (or the legacy alias `--search-past-releases`) skips the
      LCG refresh and processes only the existing retry list.

    This separation prevents historical failures from disappearing when LCG refreshes
    `pull_list.json` and removes releases whose dates are already in the past.
    """
    script_start_time = datetime.now()
    load_config()

    # Setup command-line argument parsing.
    parser = argparse.ArgumentParser(
        description=(
            "Monitors League of Comic Geeks, downloads scheduled releases through "
            "AirDC++, and automatically retries unresolved comics from retry_list.json."
        )
    )
    parser.add_argument(
        "--excel-file",
        "-f",
        type=str,
        help=(
            "Path to a previously downloaded LCG pull-list Excel file. The file is "
            "used instead of downloading a fresh export."
        ),
    )
    parser.add_argument(
        "--retry-missing",
        "--search-past-releases",
        dest="retry_missing",
        action="store_true",
        help=(
            "Process only unresolved comics in retry_list.json without refreshing "
            "the LCG pull list. --search-past-releases is retained as a legacy alias."
        ),
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help=(
            "Search and validate normally, but do not initiate downloads or modify "
            "pull_list.json or retry_list.json. Discord messages are marked as dry-run notifications."
        ),
    )
    parser.add_argument(
        "--log-level",
        type=str.upper,
        default="INFO",
        choices=["DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL"],
        help="Set the logging level. Default: INFO.",
    )
    args = parser.parse_args()

    # Configure console and file logging now that CLI args are parsed.
    numeric_log_level = getattr(logging, args.log_level, DEFAULT_LOG_LEVEL)
    configure_logging(numeric_log_level)

    # Clean up old logs at the start of the main execution.
    cleanup_old_logs()

    today_date = datetime.now().date()

    logger.info("--- Starting Comic Grabber Bot ---")
    send_discord_notification(
        webhook_url=DISCORD_WEBHOOK_URL,
        title="Comic Grabber Bot",
        description=(
            f"Script execution commenced at: "
            f"{script_start_time.strftime('%Y-%m-%d %H:%M:%S')}"
        ),
        color=0x3498DB,
        is_dry_run=args.dry_run,
    )

    # -------------------------------------------------------------------------
    # Step 1: Refresh the normal LCG pull list unless this is an explicit
    # retry-only run. The retry database is intentionally never rebuilt from LCG.
    # -------------------------------------------------------------------------
    json_update_success = True
    pulled_comics_source_file = None
    file_was_downloaded = False

    if args.retry_missing:
        logger.info(
            "Retry-only mode enabled. Using existing retry_list.json without refreshing LCG."
        )
    else:
        if args.excel_file:
            if os.path.exists(args.excel_file):
                pulled_comics_source_file = args.excel_file
                logger.info(f"Using provided Excel file: {pulled_comics_source_file}")
            else:
                logger.error(
                    f"Provided Excel file '{args.excel_file}' was not found. "
                    "Falling back to a fresh LCG download."
                )
                pulled_comics_source_file = login_and_download_pull_list(
                    is_dry_run=args.dry_run
                )
                file_was_downloaded = bool(pulled_comics_source_file)
        else:
            pulled_comics_source_file = login_and_download_pull_list(
                is_dry_run=args.dry_run
            )
            file_was_downloaded = bool(pulled_comics_source_file)

        if pulled_comics_source_file:
            json_update_success = update_json_pull_list_from_excel(
                pulled_comics_source_file,
                is_dry_run=args.dry_run,
            )
        else:
            json_update_success = False
            logger.error(
                "Could not obtain an LCG pull list. Continuing with existing local "
                "pull/retry data so pending retries can still be attempted."
            )
            send_discord_notification(
                webhook_url=DISCORD_WEBHOOK_URL,
                title="Warning: LCG Pull List Unavailable",
                description=(
                    "The LCG pull list could not be refreshed. Existing local data "
                    "will be used and pending retry entries will still be processed."
                ),
                color=0xFF8C00,
                is_dry_run=args.dry_run,
            )

        # Clean up only files downloaded by this run. A user-provided --excel-file
        # is intentionally left untouched.
        if (
            file_was_downloaded
            and pulled_comics_source_file
            and os.path.exists(pulled_comics_source_file)
        ):
            try:
                os.remove(pulled_comics_source_file)
                logger.info(
                    f"Cleaned up downloaded file: {pulled_comics_source_file}"
                )
            except OSError as e:
                logger.warning(
                    f"Could not remove temporary file {pulled_comics_source_file}: {e}"
                )

    # -------------------------------------------------------------------------
    # Step 2: Load the two independent data stores.
    # - pull_list.json: current/upcoming LCG schedule
    # - retry_list.json: unresolved comics only
    # -------------------------------------------------------------------------
    all_comics_from_json = load_pull_list()
    retry_list = load_retry_list()

    # Create an explicit empty retry database on first run so its state is visible
    # even before the first failure occurs. Dry runs never create or change files.
    if not args.dry_run and not os.path.exists(RETRY_LIST_DB_FILE):
        save_retry_list(retry_list)

    logger.info(
        f"Loaded {len(all_comics_from_json)} pull-list comic(s) and "
        f"{len(retry_list)} pending retry comic(s)."
    )

    # -------------------------------------------------------------------------
    # Step 3: Build the work list.
    # Normal runs process any pull-list releases scheduled for today (any day
    # of the week, including Tuesday DC releases and holiday weeks) PLUS every retry.
    # Retry-only mode processes only retry_list.json.
    # -------------------------------------------------------------------------
    include_today_releases = not args.retry_missing
    comics_to_search = build_comics_to_process(
        pull_list=all_comics_from_json,
        retry_list=retry_list,
        today_date=today_date,
        include_today_releases=include_today_releases,
    )

    if include_today_releases:
        today_release_count = sum(
            1
            for comic in comics_to_search
            if comic.get("source") in ("release", "release+retry")
        )
        logger.info(
            f"Found {today_release_count} release-day comic(s) for {today_date}."
        )

    if retry_list:
        logger.info(
            f"Retry queue contains {len(retry_list)} unresolved comic(s) to re-search."
        )

    if not comics_to_search:
        if args.retry_missing:
            logger.info(f"No pending comics in {RETRY_LIST_DB_FILE}.")
            send_discord_notification(
                webhook_url=DISCORD_WEBHOOK_URL,
                title="Retry Queue Empty",
                description=f"No unresolved comics are currently stored in `{RETRY_LIST_DB_FILE}`.",
                color=0x00FF00,
                is_dry_run=args.dry_run,
            )
        else:
            logger.info(
                f"No release-day or retry comics require processing today ({today_date})."
            )
            if today_date.weekday() == 2:
                send_discord_notification(
                    webhook_url=DISCORD_WEBHOOK_URL,
                    title="No Comics for Today",
                    description=(
                        f"No release-day or retry comics require processing today "
                        f"({today_date})."
                    ),
                    color=0xFFFF00,
                    is_dry_run=args.dry_run,
                )
    else:
        logger.info(
            f"Found {len(comics_to_search)} comic(s) to process for download/retry."
        )

        grabbed_count = 0
        skipped_count = 0
        failed_count = 0
        resolved_retry_count = 0

        # -------------------------------------------------------------------------
        # Step 4: Search/download each comic and maintain retry_list.json immediately.
        # Writing retry changes after each comic protects state if a later comic crashes.
        # -------------------------------------------------------------------------
        for comic in comics_to_search:
            comic_title_full = comic["series_name"]
            release_date_string = comic["release_date"].strftime("%Y-%m-%d")
            source = comic.get("source", "unknown")

            logger.info(
                f"Processing comic: {comic_title_full} "
                f"(Release Date: {release_date_string}, Source: {source})"
            )

            found_match_info, session_id_for_search = search_airdcpp(
                comic_title_full,
                expected_year=comic["release_date"].year,
                release_date=comic["release_date"],
                is_dry_run=args.dry_run,
            )

            if found_match_info and session_id_for_search:
                download_result = download_airdcpp(
                    found_match_info,
                    is_dry_run=args.dry_run,
                )

                if download_result is DownloadStatus.QUEUED:
                    grabbed_count += 1
                    mark_pull_list_resolved(
                        all_comics_from_json,
                        comic,
                        is_dry_run=args.dry_run,
                    )
                    if remove_from_retry_list(
                        retry_list,
                        comic,
                        resolution="download queued successfully",
                        is_dry_run=args.dry_run,
                    ):
                        resolved_retry_count += 1

                    size_mb = round((found_match_info.get("size") or 0) / (1024 * 1024), 2)
                    notification_message = (
                        f"**Queued download for:** {comic_title_full}\n"
                        f"Found file: `{found_match_info['path']}`\n"
                        f"Size: {size_mb} MB\n"
                        f"Will download as: `{found_match_info['name']}`"
                    )
                    send_discord_notification(
                        webhook_url=DISCORD_WEBHOOK_URL,
                        title="Comic Download Queued",
                        description=notification_message,
                        color=0x00FF00,
                        is_dry_run=args.dry_run,
                    )

                elif download_result is DownloadStatus.SKIPPED:
                    skipped_count += 1
                    mark_pull_list_resolved(
                        all_comics_from_json,
                        comic,
                        is_dry_run=args.dry_run,
                    )
                    if remove_from_retry_list(
                        retry_list,
                        comic,
                        resolution="already exists on disk or in AirDC++ queue",
                        is_dry_run=args.dry_run,
                    ):
                        resolved_retry_count += 1
                    # `download_airdcpp()` already sends the detailed Discord message.

                else:
                    failed_count += 1
                    add_or_update_retry(
                        retry_list,
                        comic,
                        failure_reason="valid file found but AirDC++ download queue request failed",
                        is_dry_run=args.dry_run,
                    )

            else:
                failed_count += 1

                # If a search session existed, AirDC++ was reachable but no candidate
                # survived validation/search. If there is no session ID, the failure was
                # earlier (authentication/API/search-instance failure). Both are retryable.
                if session_id_for_search:
                    failure_reason = "no validated comic file found on AirDC++"
                else:
                    failure_reason = (
                        "AirDC++ search unavailable or could not be started"
                    )

                logger.info(
                    f"No suitable file found for {comic_title_full}. "
                    f"Adding/updating retry queue: {failure_reason}."
                )
                add_or_update_retry(
                    retry_list,
                    comic,
                    failure_reason=failure_reason,
                    is_dry_run=args.dry_run,
                )

            time.sleep(1)

        # Reload from disk after processing so the final pending count reflects exactly
        # what was persisted. In dry-run mode, use the unchanged in-memory queue.
        if not args.dry_run:
            retry_list = load_retry_list()

        final_message = (
            f"**Run Complete!**\n"
            f"Successfully queued: {grabbed_count} comic(s)\n"
            f"Skipped (already exists): {skipped_count} comic(s)\n"
            f"Failed/requeued: {failed_count} comic(s)\n"
            f"Resolved retry entries: {resolved_retry_count} comic(s)\n"
            f"Retry queue remaining: {len(retry_list)} comic(s)"
        )
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Comic Grabber Run Summary",
            description=final_message,
            color=0x00FF00 if failed_count == 0 else 0xFF8C00,
            is_dry_run=args.dry_run,
        )

    # Upcoming-release reporting always uses the normal LCG pull list rather than
    # the retry database, covering the next UPCOMING_LOOKAHEAD_DAYS (default 7).
    _check_upcoming_releases(all_comics_from_json, is_dry_run=args.dry_run)

    script_end_time = datetime.now()
    script_duration = script_end_time - script_start_time

    logger.info("--- Comic Grabber Bot Finished ---")
    send_discord_notification(
        webhook_url=DISCORD_WEBHOOK_URL,
        title="Comic Grabber Bot Status",
        description=(
            f"Script execution completed at: "
            f"{script_end_time.strftime('%Y-%m-%d %H:%M:%S')}\n"
            f"Duration: {script_duration}\n"
            f"LCG refresh successful: {json_update_success}"
        ),
        color=0x3498DB,
        is_dry_run=args.dry_run,
    )


def _check_upcoming_releases(
    all_comics,
    is_dry_run=False,
    lookahead_days=None,
    today=None,
):
    """
    Checks for comics releasing in the next `lookahead_days` (default 7 days,
    starting tomorrow) and sends a Discord notification grouped by release date.

    Covers all release days (Tuesday DC releases, Wednesday releases, holiday
    Thursday releases, and Saturday specials).

    Args:
        all_comics (list): Pull-list dictionaries containing 'comic_name' and 'release_date'.
        is_dry_run (bool, optional): If True, marks Discord notifications as dry runs.
        lookahead_days (int, optional): Days ahead to include. Defaults to `UPCOMING_LOOKAHEAD_DAYS`.
        today (datetime.date, optional): Reference date (defaults to today).
    """
    if lookahead_days is None:
        lookahead_days = UPCOMING_LOOKAHEAD_DAYS
    if today is None:
        today = datetime.now().date()

    start_date = today + timedelta(days=1)
    end_date = today + timedelta(days=lookahead_days)

    logger.info(
        f"Checking for upcoming comics releasing between "
        f"{start_date.strftime('%Y-%m-%d')} and {end_date.strftime('%Y-%m-%d')}"
    )

    upcoming_by_date = {}
    for comic_data in all_comics:
        if not isinstance(comic_data, dict):
            continue
        try:
            release_date_obj = datetime.strptime(
                comic_data.get("release_date", ""), "%Y-%m-%d"
            ).date()
            if start_date <= release_date_obj <= end_date:
                comic_name = comic_data.get("comic_name")
                if comic_name:
                    upcoming_by_date.setdefault(release_date_obj, []).append(comic_name)
        except (TypeError, ValueError):
            # Date parsing errors are handled during update_json_pull_list_from_excel
            pass

    total_upcoming = sum(len(names) for names in upcoming_by_date.values())
    if upcoming_by_date:
        sections = [
            f"**Comics Releasing in the Next {lookahead_days} Days "
            f"({start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')}):**"
        ]
        for release_date_obj in sorted(upcoming_by_date):
            day_header = f"\n**{release_date_obj.strftime('%A, %Y-%m-%d')}:**"
            lines = [
                f"- {comic_name}"
                for comic_name in sorted(upcoming_by_date[release_date_obj])
            ]
            sections.append("\n".join([day_header, *lines]))

        message = "\n".join(sections)
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Upcoming Comic Releases",
            description=message,
            color=0x3498DB,
            is_dry_run=is_dry_run,
        )
        logger.info(
            f"Sent Discord notification for {total_upcoming} upcoming comic(s) "
            f"across {len(upcoming_by_date)} release date(s)."
        )
    else:
        logger.info(
            f"No comics found releasing between {start_date.strftime('%Y-%m-%d')} "
            f"and {end_date.strftime('%Y-%m-%d')}."
        )
        send_discord_notification(
            webhook_url=DISCORD_WEBHOOK_URL,
            title="Upcoming Comic Releases",
            description=(
                f"No comics scheduled for release in the next {lookahead_days} days "
                f"({start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')})."
            ),
            color=0xADD8E6,
            is_dry_run=is_dry_run,
        )


if __name__ == "__main__":
    main()
