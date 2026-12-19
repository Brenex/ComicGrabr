# ComicGrabr

ComicGrabr is a Python automation tool that synchronizes a comic pull list from [League of Comic Geeks](https://leagueofcomicgeeks.com/), searches for released issues through the AirDC++ Web API, validates candidate files, queues valid downloads, and automatically retries unresolved comics until they are found.

The script is designed to run unattended, including from cron or Unraid User Scripts.

## Table of Contents

- [Features](#features)
- [How ComicGrabr Works](#how-comicgrabr-works)
- [Prerequisites](#prerequisites)
- [Installation](#installation)
- [Configuration](#configuration)
- [State Files](#state-files)
- [Usage](#usage)
- [Automatic Retry Queue](#automatic-retry-queue)
- [Comic Matching and Validation](#comic-matching-and-validation)
- [Cloudflare Protection (Byparr / FlareSolverr)](#cloudflare-protection-byparr--flaresolverr)
- [Scheduling](#scheduling)
- [Logging](#logging)
- [Discord Notifications](#discord-notifications)
- [Troubleshooting and Notes](#troubleshooting-and-notes)

## Features

- **League of Comic Geeks integration**
  - Logs into your LCG account.
  - Downloads the current pull-list Excel export.
  - Rebuilds `pull_list.json` with current and upcoming releases.
  - Optionally passes Cloudflare challenges through a [Byparr](https://github.com/ThePhaseless/Byparr) or [FlareSolverr](https://github.com/FlareSolverr/FlareSolverr) container (interchangeable).

- **Persistent retry queue**
  - Failed searches and failed download attempts are stored separately in `retry_list.json`.
  - Retry entries survive normal LCG refreshes even after their original release dates have passed.
  - Pending retries are processed automatically on every normal run.
  - Successfully queued comics and comics AirDC++ reports as already present are removed from the retry queue.
  - Unresolved entries are automatically retired after `MAX_RETRY_ATTEMPTS` (default: 14) with a Discord notification so stale items don't loop forever.
  - When there is nothing left to retry, `retry_list.json` remains as an empty JSON list: `[]`.

- **AirDC++ search and download**
  - Searches AirDC++ hubs for release-day comics (on any day of the week, including Tuesday DC releases and holiday weeks) and pending retries.
  - Searches both CBZ and CBR extensions first (preferring CBZ slightly over otherwise equivalent CBR results), falling back to an unfiltered hub search if needed.
  - Reuses HTTP sessions, refreshes expired Bearer tokens automatically on HTTP 401, and cleans up temporary search instances after each search.
  - Queues validated files through the AirDC++ Web API.
  - Detects the AirDC++ "file already exists" condition and treats it as a resolved comic rather than a failure.

- **Strict candidate validation**
  - Requires an exact issue-number match (and supports unnumbered one-shots/specials with a stricter title threshold).
  - Validates publication/cover year.
  - Compares normalized series titles before accepting a result.
  - Rejects unrelated titles, wrong issue numbers, old volumes, and malformed filenames instead of simply taking the first search result.
  - Supports a tightly constrained late-year cover-date rollover for October-December releases.

- **Safe unattended execution**
  - Persistent files, the `.env` file, temporary LCG export, and logs are resolved relative to the directory containing `comicgrabr.py`.
  - Both `pull_list.json` and `retry_list.json` are written atomically to avoid corruption if a run is interrupted.
  - HTTP requests to LCG, AirDC++, and Discord all use finite timeouts, and Discord notifications handle HTTP 429 rate limits and embed length limits safely.

- **Discord notifications**
  - Script start/completion.
  - Successfully queued downloads.
  - Comics already present in AirDC++.
  - Search/download/API errors.
  - Upcoming releases for the next 7 days, grouped by release date (covering Tuesday, Wednesday, Thursday, and weekend releases).
  - Dry-run notifications are clearly marked.

- **Logging**
  - Console logging.
  - Timestamped log files in `logs/`.
  - Configurable log level.
  - Automatic cleanup of logs older than 56 days.

## How ComicGrabr Works

A normal run follows this workflow:

```text
Refresh LCG pull list
        |
        v
Update pull_list.json
        |
        +---- Releases scheduled today? ---- yes ----> Search today's releases
        |
        +--------------------------------------------> Load retry_list.json
                                                        |
                                                        v
                                                 Retry unresolved comics
                                                        |
                                +-----------------------+-----------------------+
                                |                       |                       |
                                v                       v                       v
                            Queued               Already exists             Failed
                                |                       |                       |
                                +------ remove from retry_list.json            |
                                                                                v
                                                                     add/update retry entry
                                                                   (or retire at max retries)
```

The key design choice is that the current LCG schedule and unresolved work are stored separately:

- `pull_list.json` is disposable current/upcoming schedule data rebuilt from LCG.
- `retry_list.json` is persistent unresolved state and is not rebuilt from LCG.

This prevents a comic that was missed on release day from disappearing simply because its release date is now in the past.

## Prerequisites

Before running ComicGrabr, ensure you have:

- **Python 3**
- **AirDC++ with its Web API enabled**
- **A League of Comic Geeks account**
- **An LCG pull list**
- Network access from the machine running ComicGrabr to the AirDC++ Web API

Optional:

- **Discord webhook** for notifications
- **Byparr or FlareSolverr container** if League of Comic Geeks serves a Cloudflare challenge (see [Cloudflare Protection](#cloudflare-protection-byparr--flaresolverr))
- **`curl_cffi`** only if you enable `LCG_IMPERSONATE`

## Installation

1. Clone the repository:

   ```bash
   git clone https://github.com/Brenex/ComicGrabr.git
   cd ComicGrabr
   ```

2. Create a virtual environment:

   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```

3. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```

   If installing manually:

   ```bash
   pip install requests xlrd beautifulsoup4 python-dotenv
   ```

4. Create a `.env` file in the same directory as `comicgrabr.py`.

## Configuration

ComicGrabr loads `.env` from the directory containing the script rather than from the process's current working directory.

Example:

```dotenv
# League of Comic Geeks credentials
LCG_USERNAME="your_lcg_username"
LCG_PASSWORD="your_lcg_password"

# AirDC++ Web API
AIRDCPP_API_URL="http://127.0.0.1:5600/api/v1/"
AIRDCPP_USERNAME="your_airdcpp_api_username"
AIRDCPP_PASSWORD="your_airdcpp_api_password"

# Optional Discord notifications
DISCORD_WEBHOOK_URL="https://discord.com/api/webhooks/YOUR_WEBHOOK_ID/YOUR_WEBHOOK_TOKEN"

# Optional retry limit before retiring unresolved comics (default: 14; set 0 to disable)
MAX_RETRY_ATTEMPTS=14

# Optional lookback window (days) to retain recent releases in pull_list.json (default: 3)
PULL_LIST_LOOKBACK_DAYS=3

# Optional lookahead window (days) for Discord "Upcoming Comic Releases" previews (default: 7)
UPCOMING_LOOKAHEAD_DAYS=7

# Optional Cloudflare solver (Byparr or FlareSolverr). Leave unset to contact LCG directly.
# CF_SOLVER_URL="http://127.0.0.1:8191/v1"
# CF_SOLVER_TIMEOUT=60

# Optional browser TLS impersonation for LCG requests (requires: pip install curl_cffi).
# Use "firefox" with Byparr or "chrome" with FlareSolverr. Leave unset to disable.
# LCG_IMPERSONATE="firefox"
```

| Variable | Default | Description |
|---|---|---|
| `CF_SOLVER_URL` | *(unset)* | Byparr/FlareSolverr API URL. `http://host:8191`, `http://host:8191/` and `http://host:8191/v1` are all accepted. |
| `CF_SOLVER_TIMEOUT` | `60` | Seconds the solver may spend solving the Cloudflare challenge. |
| `LCG_IMPERSONATE` | *(unset)* | `curl_cffi` impersonation target for LCG requests (e.g. `firefox`, `chrome`). Off by default; only use it if Cloudflare still challenges ComicGrabr after the solver succeeds. |

### AirDC++ URL

The URL should include the API path (a missing trailing slash is normalized automatically):

```text
http://127.0.0.1:5600/api/v1/
```

If AirDC++ is running elsewhere on your network, use the appropriate IP address or hostname instead.

## State Files

ComicGrabr keeps its runtime state beside `comicgrabr.py`, regardless of the working directory from which it is launched.

| File | Purpose |
|---|---|
| `.env` | Credentials and API configuration |
| `pull_list.json` | Current/upcoming releases imported from LCG |
| `retry_list.json` | Persistent unresolved comics awaiting another search/download attempt |
| `league_of_comic_geeks_pulls.xls` | Temporary LCG export; normally deleted after processing |
| `logs/` | Timestamped execution logs |

### `pull_list.json`

This file is rebuilt from LCG and retains releases from the past `PULL_LIST_LOOKBACK_DAYS` (default: `3` days) through all upcoming dates. That way, if a daily run is missed (for example, the host is offline on a Tuesday DC release day), the unresolved comic is still caught on the next run.

Once a comic is queued or confirmed to already exist, its entry is marked `"resolved": true` (and that flag is preserved across LCG refreshes during the lookback window) so it is not re-searched. Older releases beyond the lookback window are pruned automatically.

Example:

```json
[
    {
        "comic_name": "Batman 150",
        "release_date": "2026-12-08",
        "resolved": true
    },
    {
        "comic_name": "X-Men 42",
        "release_date": "2026-12-09"
    }
]
```

### `retry_list.json`

This file contains only unresolved comics and persists independently of the LCG pull list.

Example:

```json
[
    {
        "comic_name": "X-Men 41",
        "release_date": "2026-11-11",
        "retry_count": 1,
        "first_failed_at": "2026-11-11T14:00:30",
        "last_attempt_at": "2026-11-11T14:00:30",
        "last_failure_reason": "no validated comic file found on AirDC++"
    }
]
```

When all retries are resolved:

```json
[]
```

Retry writes use an atomic temporary-file replacement to reduce the chance of leaving a partially written JSON database if execution is interrupted.

## Usage

Basic execution:

```bash
python comicgrabr.py
```

### Normal Run

```bash
python comicgrabr.py
```

Normal behavior:

1. Refresh the LCG pull list.
2. Update `pull_list.json` atomically.
3. Search any pull-list releases scheduled for today (including Tuesday DC releases, Wednesday releases, and holiday-week shifts).
4. Process every unresolved entry in `retry_list.json`.
5. Add failed releases to the retry queue (or retire entries that reach `MAX_RETRY_ATTEMPTS`).
6. Remove retry entries when successfully queued or already present.

If LCG cannot be refreshed, ComicGrabr can still continue using its existing local data so pending retries are not blocked by an LCG outage.

### Retry Missing Comics Only

```bash
python comicgrabr.py --retry-missing
```

This:

- skips the LCG refresh;
- does not rebuild `pull_list.json`;
- processes only unresolved comics currently stored in `retry_list.json`.

The old option remains available as a compatibility alias:

```bash
python comicgrabr.py --search-past-releases
```

It now has the same behavior as `--retry-missing`. It no longer means "search every historical item in `pull_list.json`."

### Use an Existing LCG Excel Export

```bash
python comicgrabr.py --excel-file /path/to/pulls.xls
```

or:

```bash
python comicgrabr.py -f /path/to/pulls.xls
```

The supplied file is used instead of downloading a fresh LCG export. ComicGrabr updates `pull_list.json` and then continues normal processing; it does **not** delete a user-supplied Excel file.

If the supplied path does not exist, ComicGrabr attempts to download a fresh LCG export instead.

### Dry Run

```bash
python comicgrabr.py --dry-run
```

Dry-run mode searches and validates normally but:

- does not queue downloads;
- does not modify `pull_list.json` or `retry_list.json`;
- marks Discord notifications as dry-run messages.

This is useful for validating search behavior and candidate matching without changing state.

### Log Level

```bash
python comicgrabr.py --log-level DEBUG
```

Supported values:

- `DEBUG`
- `INFO`
- `WARNING`
- `ERROR`
- `CRITICAL`

Default:

```text
INFO
```

Options may be combined where appropriate:

```bash
python comicgrabr.py --retry-missing --dry-run --log-level DEBUG
```

## Automatic Retry Queue

A comic is added to `retry_list.json` when it cannot be successfully resolved, such as when:

- no valid AirDC++ candidate is found;
- AirDC++ authentication/search is unavailable;
- a valid candidate is found but the download cannot be queued.

The retry entry keeps the comic's **original release date**. ComicGrabr never moves the publication date forward just to schedule another attempt.

A retry entry records:

- comic name;
- original release date;
- retry count;
- first failure time;
- most recent attempt time;
- most recent failure reason.

On subsequent normal runs, pending retry entries are processed automatically, regardless of the day of the week.

A retry entry is removed when:

- the file is successfully queued; or
- AirDC++ reports that the file already exists on disk or in its queue.

The work list is deduplicated by comic name and release date. If a comic is both today's release and already present in the retry queue, ComicGrabr processes it only once.

## Comic Matching and Validation

ComicGrabr does not blindly select the first CBZ/CBR returned by AirDC++.

Candidate filenames are parsed and checked against the requested comic.

### Issue Number

For numbered issues, the issue number must match exactly after normalization.

Examples:

```text
019 -> 19
001 -> 1
1A  -> 1a
```

Searching for issue 19 will therefore reject issue 18, 20, 119, and unrelated results.

Unnumbered one-shots and specials are also supported: when a requested comic has no issue number, candidate files must also be unnumbered and meet a stricter title-similarity threshold (`0.90` instead of `0.80`).

### Series Title

Titles are normalized before comparison. Normalization includes:

- case folding;
- punctuation cleanup;
- dash normalization;
- treating `&` and `and` equivalently.

For normal same-year results, the normalized title must meet the configured similarity threshold.

### Year Validation

Normally the filename year must equal the comic's release year.

For releases dated **October through December**, ComicGrabr also searches the following year and may accept a filename with `release_year + 1`.

This exception is intentionally strict. A next-year candidate is accepted only when:

1. the original release is in October, November, or December;
2. the issue number matches exactly;
3. the normalized series title matches exactly;
4. the candidate year is exactly one year after the actual release year.

For example, a comic released in November 2026 may legitimately be distributed as:

```text
X-Men 041 (2027) (Digital).cbz
```

But the rollover exception will not accept:

- the wrong issue number;
- a different X-Men series;
- a September release with the following year;
- a file two or more years ahead.

### CBZ Preference

When multiple otherwise valid candidates are available, CBZ receives a small preference over CBR.

## Cloudflare Protection (Byparr / FlareSolverr)

League of Comic Geeks may serve a Cloudflare "Just a moment..." / "Verify you are human" challenge. Normal browsers pass it automatically, but plain HTTP clients such as Python `requests` (and even `curl_cffi` on its own) cannot. When this happens, ComicGrabr logs and sends:

```text
Error: LCG Blocked by Cloudflare
```

and continues with its existing local pull/retry data.

To fix this, run a challenge solver container and point ComicGrabr at it. ComicGrabr only uses the FlareSolverr-compatible `request.get` API, so **Byparr and FlareSolverr are interchangeable**: they use the same port (`8191`), the same URL, and the same `.env` settings.

### How it works

1. ComicGrabr asks the solver to open the LCG login page in a real browser, which passes the Cloudflare challenge.
2. The solver returns the page HTML, its cookies (including `cf_clearance` and the LCG session cookie), and its browser User-Agent.
3. ComicGrabr reads the login CSRF token from that HTML, copies the cookies and User-Agent into its own session, then logs in and downloads the Excel export itself.

The solver never sees your LCG password; only the login page is loaded through it.

### 1. Run Byparr (recommended)

Byparr uses a hardened Firefox-based browser and generally handles Cloudflare managed/Turnstile challenges better than FlareSolverr.

On Unraid, install **Byparr** from Community Applications, or run it from the terminal:

```bash
docker run -d \
  --name=byparr \
  -p 8191:8191 \
  --shm-size=1g \
  --tmpfs /tmp:exec,mode=1777,size=1G \
  -e BROWSER_TIMEZONE=America/Los_Angeles \
  -e BROWSER_LOCALE=en-US \
  --restart unless-stopped \
  ghcr.io/thephaseless/byparr:latest
```

Notes:

- `--tmpfs /tmp` keeps Byparr's heavy temporary browser writes in RAM instead of on your array/cache drive.
- Setting `BROWSER_TIMEZONE` and `BROWSER_LOCALE` (adjust to your location) skips Byparr's GeoIP lookup at start-up. Byparr does not accept connections until start-up is finished.
- **Do not expose port 8191 to the internet.** Anyone who can reach it can use it as a browser proxy.
- **The solver must use the same public IP as ComicGrabr.** Cloudflare ties `cf_clearance` to the IP and User-Agent that solved the challenge, so do not route the solver through a VPN container (e.g. Gluetun) unless ComicGrabr uses the same VPN.

### 2. Configure ComicGrabr

Add to `.env` beside `comicgrabr.py`:

```dotenv
CF_SOLVER_URL="http://127.0.0.1:8191/v1"
```

Use `127.0.0.1` when ComicGrabr runs on the same Unraid host as the container (the port is published to the host). Otherwise use the host's LAN IP, e.g. `http://192.168.1.10:8191/v1`.

When `CF_SOLVER_URL` is set, ComicGrabr always loads the LCG login page through the solver. Remove or empty it to go back to direct requests.

### 3. Verify

Check that the solver can pass the LCG challenge:

```bash
curl -s -X POST http://127.0.0.1:8191/v1 \
  -H 'Content-Type: application/json' \
  -d '{"cmd":"request.get","url":"https://leagueofcomicgeeks.com/login","maxTimeout":60000}' \
  | head -c 600
```

A working solver returns `"status":"ok"` with a `solution` containing cookies and the LCG login page HTML (not a "Just a moment..." page). Then test ComicGrabr without changing any state:

```bash
/mnt/user/scripts/ComicGrabr/.venv/bin/python /mnt/user/scripts/ComicGrabr/comicgrabr.py --dry-run --log-level DEBUG
```

Look for:

```text
Requesting Cloudflare clearance for https://leagueofcomicgeeks.com/login via solver at http://127.0.0.1:8191/v1...
Cloudflare solver returned N cookie(s).
Successfully logged in to League of Comic Geeks!
Excel file downloaded successfully to ...
```

### Switching to FlareSolverr

Stop and remove Byparr, then run FlareSolverr on the same port:

```bash
docker stop byparr && docker rm byparr
docker run -d \
  --name=flaresolverr \
  -p 8191:8191 \
  --tmpfs /tmp:size=256M,mode=1777 \
  -e TZ=America/Los_Angeles \
  --restart unless-stopped \
  ghcr.io/flaresolverr/flaresolverr:latest
```

No ComicGrabr code or `.env` changes are required. If you use `LCG_IMPERSONATE`, change it to `chrome` because FlareSolverr uses Chrome.

### Optional: browser TLS impersonation (`LCG_IMPERSONATE`)

Cloudflare can also compare the TLS fingerprint of later requests with the browser that solved the challenge. If the solver succeeds but you receive `Error: LCG Still Challenged After Solver`, enable `curl_cffi` impersonation for ComicGrabr's own LCG requests:

```bash
/mnt/user/scripts/ComicGrabr/.venv/bin/pip install curl_cffi
```

```dotenv
LCG_IMPERSONATE="firefox"   # Byparr (Firefox-based)
# LCG_IMPERSONATE="chrome"  # FlareSolverr (Chrome-based)
```

This is off by default. If `LCG_IMPERSONATE` is set but `curl_cffi` is not installed, ComicGrabr logs a warning and falls back to `requests`. The solver's User-Agent is still used so it matches `cf_clearance`.

## Scheduling

ComicGrabr works best when run **daily**, because pending retry entries are processed on every normal run.

Example cron entry, daily at 03:00:

```cron
0 3 * * * /path/to/ComicGrabr/.venv/bin/python /path/to/ComicGrabr/comicgrabr.py >> /path/to/ComicGrabr/cron_output.log 2>&1
```

### Unraid User Scripts

The User Scripts plugin runs scripts with `bash`, so call the virtual environment's Python explicitly:

```bash
#!/bin/bash
/mnt/user/scripts/ComicGrabr/.venv/bin/python /mnt/user/scripts/ComicGrabr/comicgrabr.py
```

Do not run `sh comicgrabr.py` or `bash comicgrabr.py`; errors such as `import: command not found` mean the Python file was interpreted by the shell.

On Wednesday, the same run also processes that day's new releases.

On other days, ComicGrabr still:

- refreshes LCG;
- updates the upcoming pull list (retaining the last `PULL_LIST_LOOKBACK_DAYS` days);
- processes any releases scheduled for that day or missed within the lookback window;
- retries unresolved comics;
- reports upcoming releases for the next `UPCOMING_LOOKAHEAD_DAYS` days (default: 7), grouped by date.

Because ComicGrabr resolves its state paths relative to `comicgrabr.py`, the scheduler's working directory does not determine where `pull_list.json`, `retry_list.json`, `.env`, or the temporary Excel file are stored.

## Logging

ComicGrabr logs to both standard output and timestamped files under:

```text
logs/
```

Example:

```text
logs/comic_grabber_bot_2026-11-11_14-00-17.log
```

Log behavior:

- console and file verbosity follow `--log-level`;
- old ComicGrabr log files are cleaned up automatically;
- default retention is **56 days**.

For detailed candidate rejection reasons, use:

```bash
python comicgrabr.py --log-level DEBUG
```

Candidate validation decisions are also logged at INFO level where relevant, including issue/year mismatches and selected validated matches.

## Discord Notifications

When `DISCORD_WEBHOOK_URL` is configured, ComicGrabr sends notifications for events such as:

- script start and completion;
- queued downloads;
- already-existing comics;
- API/authentication/search failures;
- retry-related failures;
- upcoming releases for the next 7 days (grouped by release date).

Discord delivery is non-critical to the download workflow. Notification HTTP calls use a finite timeout, so a Discord outage or TLS/network problem should not leave ComicGrabr blocked indefinitely.

If `DISCORD_WEBHOOK_URL` is empty, notifications are skipped.

## Troubleshooting and Notes

### A comic was not found on release day

Check:

```bash
cat retry_list.json
```

If ComicGrabr could not resolve the release, it should appear there and will be retried automatically on subsequent normal runs.

You can also force a retry-only run:

```bash
python comicgrabr.py --retry-missing
```

### `retry_list.json` is empty

An empty file containing:

```json
[]
```

is normal and means there are currently no unresolved comics.

### State files appear to be written somewhere unexpected

Current versions resolve persistent paths relative to the location of `comicgrabr.py`, not the shell's working directory.

For example, if the script is:

```text
/mnt/user/scripts/ComicGrabr/comicgrabr.py
```

then its state files will be:

```text
/mnt/user/scripts/ComicGrabr/pull_list.json
/mnt/user/scripts/ComicGrabr/retry_list.json
/mnt/user/scripts/ComicGrabr/.env
```

This is particularly important for Unraid User Scripts and cron, which may invoke programs from a temporary or unrelated working directory.

### AirDC++ returns many unrelated files

This is expected for broad hub searches. ComicGrabr validates each CBZ/CBR candidate before accepting it.

Review the logs for messages such as:

```text
Issue mismatch
Year mismatch
Title mismatch
Unable to parse candidate filename
```

These indicate that the validator is intentionally rejecting false positives.

### A November/December comic has the following year in its filename

This may be a legitimate publisher cover-date convention. ComicGrabr automatically attempts the following year for October-December releases but only accepts it with an exact normalized title and issue-number match.

### AirDC++ API problems

Verify:

- AirDC++ is running;
- the Web API is enabled;
- `AIRDCPP_API_URL` is reachable from the ComicGrabr host;
- the username/password are correct;
- the API URL contains `/api/v1/`.

### LCG login problems

Verify `LCG_USERNAME` and `LCG_PASSWORD` in `.env`.

LCG website changes may occasionally require updates to login or CSRF-token handling.

### Cloudflare errors

| Discord/log error | Meaning | Fix |
|---|---|---|
| `Error: LCG Blocked by Cloudflare` | LCG served a Cloudflare challenge and no solver is configured. | Set up Byparr/FlareSolverr and `CF_SOLVER_URL` (see [Cloudflare Protection](#cloudflare-protection-byparr--flaresolverr)). |
| `Error: Cloudflare Solver Failed` | The solver could not be reached, timed out, or could not pass the challenge. | Check that the container is running, `CF_SOLVER_URL` is correct, and run the `curl` check above. Try increasing `CF_SOLVER_TIMEOUT`, or switch solvers. |
| `Error: LCG Still Challenged After Solver` | The solver passed the challenge, but Cloudflare rejected its cookies for ComicGrabr's own requests. | Make sure the solver and ComicGrabr share the same public IP (no VPN container), then try `LCG_IMPERSONATE`. |
| `Error: Excel Download Failed` (HTML page) | LCG returned a web page instead of the Excel export. | The login session expired or was blocked; run again with `--log-level DEBUG`. |

Until LCG access works again, you can download the pull-list export from LCG in your browser and run:

```bash
python comicgrabr.py --excel-file /path/to/pulls.xls
```

### Excel parsing problems

ComicGrabr currently expects the League of Comic Geeks `.xls` export and uses `xlrd` to read the `Pulls` sheet.

The expected columns are:

- `Comic`
- `Release`

### Duplicate downloads

If AirDC++ reports that the selected file already exists on disk or in its queue, ComicGrabr treats the comic as resolved. If the comic was in `retry_list.json`, its retry entry is removed.

## Testing

Run the unit test suite (standard library `unittest`, also compatible with `pytest`):

```bash
python3 -m unittest discover -s tests -v
```

## License

See the repository for licensing information.
