import importlib
import json
import os
import sys
import tempfile
import types
import unittest
from datetime import date, datetime
from unittest.mock import MagicMock, patch

# Ensure repository root is importable
REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)


def _install_missing_third_party_stubs():
    """Install minimal stubs only when third-party packages are not installed."""
    if "bs4" not in sys.modules:
        try:
            importlib.import_module("bs4")
        except ImportError:
            bs4_mod = types.ModuleType("bs4")
            bs4_mod.BeautifulSoup = MagicMock()
            sys.modules["bs4"] = bs4_mod

    if "dotenv" not in sys.modules:
        try:
            importlib.import_module("dotenv")
        except ImportError:
            dotenv_mod = types.ModuleType("dotenv")
            dotenv_mod.load_dotenv = lambda *a, **kw: False
            sys.modules["dotenv"] = dotenv_mod

    if "xlrd" not in sys.modules:
        try:
            importlib.import_module("xlrd")
        except ImportError:
            xlrd_mod = types.ModuleType("xlrd")
            xlrd_mod.XL_CELL_EMPTY = 0
            xlrd_mod.XL_CELL_TEXT = 1
            xlrd_mod.XL_CELL_DATE = 3
            xlrd_mod.open_workbook_xls = MagicMock()
            xlrd_mod.xldate_as_datetime = MagicMock()
            sys.modules["xlrd"] = xlrd_mod

    if "requests" not in sys.modules:
        try:
            importlib.import_module("requests")
        except ImportError:
            req_mod = types.ModuleType("requests")
            exc_mod = types.ModuleType("requests.exceptions")

            class RequestException(Exception):
                def __init__(self, *args, response=None):
                    super().__init__(*args)
                    self.response = response

            class HTTPError(RequestException):
                pass

            class ConnectionError(RequestException):
                pass

            class Timeout(RequestException):
                pass

            exc_mod.RequestException = RequestException
            exc_mod.HTTPError = HTTPError
            exc_mod.ConnectionError = ConnectionError
            exc_mod.Timeout = Timeout

            req_mod.exceptions = exc_mod
            req_mod.Session = MagicMock
            req_mod.post = MagicMock()
            req_mod.get = MagicMock()
            sys.modules["requests"] = req_mod
            sys.modules["requests.exceptions"] = exc_mod


_install_missing_third_party_stubs()

import comicgrabr  # noqa: E402


class TestNormalizationAndParsing(unittest.TestCase):
    def test_normalize_title(self):
        self.assertEqual(
            comicgrabr.normalize_title("Dungeons & Dragons - Ravenloft"),
            comicgrabr.normalize_title("Dungeons and Dragons: Ravenloft"),
        )
        self.assertEqual(
            comicgrabr.normalize_title("Spider-Man’s Tangled Web"),
            "spider man s tangled web",
        )

    def test_normalize_issue(self):
        self.assertEqual(comicgrabr.normalize_issue("001"), "1")
        self.assertEqual(comicgrabr.normalize_issue("019"), "19")
        self.assertEqual(comicgrabr.normalize_issue("1A"), "1a")
        self.assertEqual(comicgrabr.normalize_issue("1.1"), "1.1")

    def test_parse_requested_comic_numbered(self):
        self.assertEqual(
            comicgrabr.parse_requested_comic("Absolute Flash 19"),
            {"title": "Absolute Flash", "issue": "19"},
        )
        self.assertEqual(
            comicgrabr.parse_requested_comic("X-Men #037"),
            {"title": "X-Men", "issue": "37"},
        )

    def test_parse_requested_comic_oneshot(self):
        self.assertEqual(
            comicgrabr.parse_requested_comic("Batman The Long Halloween Special"),
            {"title": "Batman The Long Halloween Special", "issue": None},
        )
        self.assertIsNone(comicgrabr.parse_requested_comic("   "))

    def test_parse_result_filename_numbered_and_oneshot(self):
        self.assertEqual(
            comicgrabr.parse_result_filename(
                "/Comics/Absolute Flash 018 (2026) (Digital) (Shan-Empire).cbz"
            ),
            {"title": "Absolute Flash", "issue": "18", "year": 2026},
        )
        self.assertEqual(
            comicgrabr.parse_result_filename(
                "/Comics/Batman The Long Halloween Special (2026) (Digital).cbz"
            ),
            {"title": "Batman The Long Halloween Special", "issue": None, "year": 2026},
        )


class TestValidation(unittest.TestCase):
    def test_valid_same_year_match(self):
        score, reason = comicgrabr.validate_comic_result(
            "Absolute Flash 19",
            "Absolute Flash 019 (2026) (Digital).cbz",
            expected_year=2026,
            release_date=date(2026, 5, 13),
        )
        self.assertIsNotNone(score)
        self.assertEqual(score, 1.0)
        self.assertEqual(reason, "Valid match")

    def test_rejects_wrong_issue(self):
        score, reason = comicgrabr.validate_comic_result(
            "Absolute Flash 19",
            "Absolute Flash 018 (2026) (Digital).cbz",
            expected_year=2026,
            release_date=date(2026, 5, 13),
        )
        self.assertIsNone(score)
        self.assertIn("Issue mismatch", reason)

    def test_late_year_rollover_accepted_for_oct_to_dec_exact_title(self):
        score, reason = comicgrabr.validate_comic_result(
            "X-Men 41",
            "X-Men 041 (2027) (Digital).cbz",
            expected_year=2026,
            release_date=date(2026, 11, 11),
        )
        self.assertEqual(score, 1.0)
        self.assertIn("rollover", reason.lower())

    def test_late_year_rollover_rejected_for_september(self):
        score, reason = comicgrabr.validate_comic_result(
            "X-Men 41",
            "X-Men 041 (2027) (Digital).cbz",
            expected_year=2026,
            release_date=date(2026, 9, 16),
        )
        self.assertIsNone(score)
        self.assertIn("Year mismatch", reason)

    def test_late_year_rollover_rejected_for_non_exact_title(self):
        score, reason = comicgrabr.validate_comic_result(
            "X-Men 41",
            "Uncanny X-Men 041 (2027) (Digital).cbz",
            expected_year=2026,
            release_date=date(2026, 11, 11),
        )
        self.assertIsNone(score)
        self.assertIn("rollover title mismatch", reason.lower())

    def test_oneshot_validation(self):
        score, _ = comicgrabr.validate_comic_result(
            "Batman The Long Halloween Special",
            "Batman - The Long Halloween Special (2026) (Digital).cbz",
            expected_year=2026,
            release_date=date(2026, 10, 28),
        )
        self.assertEqual(score, 1.0)

        # Reject numbered issue when requesting a one-shot
        score_num, reason_num = comicgrabr.validate_comic_result(
            "Batman The Long Halloween Special",
            "Batman The Long Halloween Special 001 (2026).cbz",
            expected_year=2026,
            release_date=date(2026, 10, 28),
        )
        self.assertIsNone(score_num)
        self.assertIn("Issue mismatch", reason_num)


class TestWorkListAndRetryQueue(unittest.TestCase):
    def test_build_comics_to_process_includes_tuesday_and_deduplicates(self):
        tuesday = date(2026, 5, 12)  # Tuesday (DC release day)
        pull_list = [
            {"comic_name": "Batman 150", "release_date": "2026-05-12"},
            {"comic_name": "X-Men 42", "release_date": "2026-05-13"},
            {"comic_name": "Bad Date", "release_date": None},
        ]
        retry_list = [
            {"comic_name": "Batman 150", "release_date": "2026-05-12"},
            {"comic_name": "Absolute Flash 18", "release_date": "2026-05-06"},
        ]

        work = comicgrabr.build_comics_to_process(
            pull_list=pull_list,
            retry_list=retry_list,
            today_date=tuesday,
            include_today_releases=True,
        )
        by_name = {item["series_name"]: item for item in work}
        self.assertEqual(set(by_name.keys()), {"Batman 150", "Absolute Flash 18"})
        self.assertEqual(by_name["Batman 150"]["source"], "release+retry")
        self.assertEqual(by_name["Absolute Flash 18"]["source"], "retry")
        self.assertNotIn("issue_number", by_name["Batman 150"])

    def test_lookback_window_catches_missed_day_and_skips_resolved(self):
        wednesday = date(2026, 5, 13)
        pull_list = [
            # Missed Tuesday release (unresolved, 1 day ago) -> should be picked up
            {"comic_name": "Batman 150", "release_date": "2026-05-12"},
            # Already-resolved Tuesday release -> should be skipped
            {"comic_name": "Superman 25", "release_date": "2026-05-12", "resolved": True},
            # Today's Wednesday release -> should be picked up
            {"comic_name": "X-Men 42", "release_date": "2026-05-13"},
            # Too old (4 days ago, outside 3-day lookback) -> should be skipped
            {"comic_name": "Old Comic 1", "release_date": "2026-05-09"},
            # Future release -> should be skipped
            {"comic_name": "Next Week 1", "release_date": "2026-05-20"},
        ]

        work = comicgrabr.build_comics_to_process(
            pull_list=pull_list,
            retry_list=[],
            today_date=wednesday,
            include_today_releases=True,
            lookback_days=3,
        )
        names = {item["series_name"] for item in work}
        self.assertEqual(names, {"Batman 150", "X-Men 42"})

    def test_mark_pull_list_resolved(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            pull_path = os.path.join(tmpdir, "pull_list.json")
            pull_list = [
                {"comic_name": "Batman 150", "release_date": "2026-05-12"},
                {"comic_name": "X-Men 42", "release_date": "2026-05-13"},
            ]
            comic = {
                "series_name": "Batman 150",
                "release_date": date(2026, 5, 12),
            }
            with patch.object(comicgrabr, "PULL_LIST_DB_FILE", pull_path):
                # Dry run leaves entry unresolved and does not write
                self.assertFalse(
                    comicgrabr.mark_pull_list_resolved(pull_list, comic, is_dry_run=True)
                )
                self.assertNotIn("resolved", pull_list[0])
                self.assertFalse(os.path.exists(pull_path))

                # Real run marks resolved and writes atomically
                self.assertTrue(
                    comicgrabr.mark_pull_list_resolved(pull_list, comic, is_dry_run=False)
                )
                self.assertTrue(pull_list[0]["resolved"])
                loaded = comicgrabr.load_pull_list()
                self.assertTrue(loaded[0]["resolved"])
                self.assertNotIn("resolved", loaded[1])

    def test_retry_persistence_and_retirement(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            retry_path = os.path.join(tmpdir, "retry_list.json")
            comic = {
                "series_name": "Absolute Flash 19",
                "release_date": date(2026, 5, 13),
            }
            with (
                patch.object(comicgrabr, "RETRY_LIST_DB_FILE", retry_path),
                patch.object(comicgrabr, "MAX_RETRY_ATTEMPTS", 2),
                patch.object(comicgrabr, "send_discord_notification") as mock_notify,
            ):
                queue = []
                # Dry run should not create or mutate the file
                comicgrabr.add_or_update_retry(
                    queue, comic, "not found", is_dry_run=True
                )
                self.assertEqual(queue, [])
                self.assertFalse(os.path.exists(retry_path))

                # First real failure adds entry
                comicgrabr.add_or_update_retry(queue, comic, "not found")
                self.assertEqual(len(queue), 1)
                self.assertEqual(queue[0]["retry_count"], 1)
                self.assertTrue(os.path.exists(retry_path))

                # Second failure hits MAX_RETRY_ATTEMPTS=2 and retires entry
                comicgrabr.add_or_update_retry(queue, comic, "still not found")
                self.assertEqual(queue, [])
                self.assertEqual(comicgrabr.load_retry_list(), [])
                mock_notify.assert_called_once()
                self.assertIn("Retired", mock_notify.call_args.kwargs["title"])


class TestAirDCPPAndDiscordHelpers(unittest.TestCase):
    def test_airdcpp_base_url_normalization(self):
        with patch.object(comicgrabr, "AIRDCPP_API_URL", "http://127.0.0.1:5600/api/v1"):
            self.assertEqual(
                comicgrabr._get_airdcpp_base_url(), "http://127.0.0.1:5600/api/v1/"
            )
        with patch.object(comicgrabr, "AIRDCPP_API_URL", "http://127.0.0.1:5600/api/v1///"):
            self.assertEqual(
                comicgrabr._get_airdcpp_base_url(), "http://127.0.0.1:5600/api/v1/"
            )

    def test_select_best_validated_match_prefers_cbz_and_supports_cbr(self):
        results = [
            {
                "id": "1",
                "name": "X-Men 041 (2026).cbr",
                "path": "/Comics/X-Men 041 (2026).cbr",
                "size": 100,
                "tth": "AAA",
            },
            {
                "id": "2",
                "name": "X-Men 041 (2026).cbz",
                "path": "/Comics/X-Men 041 (2026).cbz",
                "size": 100,
                "tth": "BBB",
            },
        ]
        best, status = comicgrabr._select_best_validated_match(
            results, "X-Men 41", 2026, date(2026, 5, 13)
        )
        self.assertEqual(status, "matched")
        self.assertEqual(best["id"], "2")

        # When only CBR is present, it still matches
        best_cbr, status_cbr = comicgrabr._select_best_validated_match(
            [results[0]], "X-Men 41", 2026, date(2026, 5, 13)
        )
        self.assertEqual(status_cbr, "matched")
        self.assertEqual(best_cbr["id"], "1")

    def test_download_airdcpp_status_enum(self):
        file_info = {"id": "1", "name": "Test.cbz", "size": 1024, "tth": "TTH123"}
        self.assertIs(
            comicgrabr.download_airdcpp(file_info, is_dry_run=True),
            comicgrabr.DownloadStatus.QUEUED,
        )

        # Missing fields -> FAILED
        with (
            patch.object(comicgrabr, "AIRDCPP_API_URL", "http://127.0.0.1:5600/api/v1/"),
            patch.object(comicgrabr, "get_airdcpp_auth_headers", return_value={"Authorization": "Bearer x"}),
            patch.object(comicgrabr, "send_discord_notification"),
        ):
            self.assertIs(
                comicgrabr.download_airdcpp({"id": "1"}, is_dry_run=False),
                comicgrabr.DownloadStatus.FAILED,
            )

    def test_airdcpp_request_refreshes_on_401(self):
        resp_401 = MagicMock(status_code=401)
        resp_200 = MagicMock(status_code=200)
        fake_session = MagicMock()
        fake_session.request.side_effect = [resp_401, resp_200]

        with (
            patch.object(comicgrabr, "_get_airdcpp_session", return_value=fake_session),
            patch.object(
                comicgrabr,
                "get_airdcpp_auth_headers",
                side_effect=[
                    {"Authorization": "Bearer old"},
                    {"Authorization": "Bearer new"},
                ],
            ) as mock_headers,
        ):
            resp = comicgrabr._airdcpp_request("GET", "http://example/api/v1/test")
            self.assertIs(resp, resp_200)
            self.assertEqual(mock_headers.call_count, 2)
            self.assertTrue(mock_headers.call_args_list[1].kwargs["force_refresh"])

    def test_discord_truncate_and_multipart_json(self):
        long_text = "A" * 5000
        truncated = comicgrabr._truncate_text(
            long_text, comicgrabr.DISCORD_MAX_DESCRIPTION_LENGTH
        )
        self.assertLessEqual(len(truncated), comicgrabr.DISCORD_MAX_DESCRIPTION_LENGTH)
        self.assertTrue(truncated.endswith("(truncated)"))

        with tempfile.NamedTemporaryFile("w", delete=False) as tmp:
            tmp.write("sample log")
            tmp_path = tmp.name

        try:
            ok_resp = MagicMock(status_code=204)
            ok_resp.raise_for_status.return_value = None
            with patch.object(comicgrabr.requests, "post", return_value=ok_resp) as mock_post:
                comicgrabr.send_discord_notification(
                    webhook_url="https://discord.com/api/webhooks/1/secret",
                    title="Test",
                    description="Body",
                    color=0x00FF00,
                    log_file_path=tmp_path,
                )
                mock_post.assert_called_once()
                sent_payload_json = mock_post.call_args.kwargs["data"]["payload_json"]
                # Must be valid raw JSON (not URL-encoded)
                parsed = json.loads(sent_payload_json)
                self.assertEqual(parsed["embeds"][0]["title"], "Test")
                # Timestamp must include UTC offset
                self.assertIn("+", parsed["embeds"][0]["timestamp"])
        finally:
            os.remove(tmp_path)

    def test_check_upcoming_releases_groups_next_7_days_and_handles_malformed(self):
        monday = date(2026, 5, 11)
        comics = [
            {"comic_name": "Today Comic 1", "release_date": "2026-05-11"},  # today (excluded)
            {"comic_name": "Batman 150", "release_date": "2026-05-12"},  # Tuesday (+1)
            {"comic_name": "X-Men 42", "release_date": "2026-05-13"},  # Wednesday (+2)
            {"comic_name": "Holiday Special 1", "release_date": "2026-05-14"},  # Thursday (+3)
            {"comic_name": "Too Far 1", "release_date": "2026-05-19"},  # +8 (excluded)
            {"comic_name": "Valid", "release_date": None},
            {"release_date": "2026-05-13"},
            "not-a-dict",
        ]
        with patch.object(comicgrabr, "send_discord_notification") as mock_notify:
            comicgrabr._check_upcoming_releases(
                comics, is_dry_run=True, lookahead_days=7, today=monday
            )
            mock_notify.assert_called_once()
            desc = mock_notify.call_args.kwargs["description"]
            self.assertIn("Tuesday, 2026-05-12", desc)
            self.assertIn("Batman 150", desc)
            self.assertIn("Wednesday, 2026-05-13", desc)
            self.assertIn("X-Men 42", desc)
            self.assertIn("Thursday, 2026-05-14", desc)
            self.assertIn("Holiday Special 1", desc)
            self.assertNotIn("Today Comic 1", desc)
            self.assertNotIn("Too Far 1", desc)


HAS_REAL_BS4 = not isinstance(comicgrabr.BeautifulSoup, MagicMock)

CHALLENGE_HTML = (
    "<!DOCTYPE html><html><head><title>Just a moment...</title></head>"
    "<body><script>window._cf_chl_opt={cType: 'managed'};</script></body></html>"
)
LOGIN_HTML = (
    '<html><body><form method="post">'
    '<input type="hidden" name="ci_csrf_token" value="tok123">'
    '<input name="username"><input name="password" type="password">'
    "</form></body></html>"
)
XLS_BYTES = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1fake-xls"


def _fake_response(status_code=200, headers=None, text="", content=None, url="", json_data=None):
    resp = MagicMock()
    resp.status_code = status_code
    resp.headers = headers or {}
    resp.text = text
    resp.content = content if content is not None else text.encode()
    resp.url = url
    if json_data is None:
        resp.json.side_effect = ValueError("not json")
    else:
        resp.json.return_value = json_data
    resp.raise_for_status.return_value = None
    return resp


def _solver_ok_response(html=LOGIN_HTML, user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36"):
    return _fake_response(
        json_data={
            "status": "ok",
            "message": "Success",
            "solution": {
                "url": comicgrabr.LOGIN_URL,
                "status": 200,
                "cookies": [
                    {"name": "cf_clearance", "value": "clear", "domain": ".leagueofcomicgeeks.com", "path": "/"},
                    {"name": "ci_session", "value": "sess", "domain": "leagueofcomicgeeks.com", "path": "/"},
                ],
                "userAgent": user_agent,
                "response": html,
            },
        }
    )


def _fake_lcg_session():
    session = MagicMock()
    session.__enter__.return_value = session
    session.__exit__.return_value = False
    session.headers = {}
    return session


class TestLCGCloudflare(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.output_file = os.path.join(self.tmpdir.name, "pulls.xls")
        patches = [
            patch.object(comicgrabr, "LCG_USERNAME", "user"),
            patch.object(comicgrabr, "LCG_PASSWORD", "pass"),
            patch.object(comicgrabr, "OUTPUT_FILENAME", self.output_file),
            patch.object(comicgrabr, "CF_SOLVER_TIMEOUT", 60),
            patch.object(comicgrabr, "LCG_IMPERSONATE", ""),
            patch.object(comicgrabr.time, "sleep"),
        ]
        for p in patches:
            p.start()
            self.addCleanup(p.stop)
        self.addCleanup(self.tmpdir.cleanup)

    def test_solver_endpoint_normalization(self):
        cases = {
            "": None,
            "http://127.0.0.1:8191": "http://127.0.0.1:8191/v1",
            "http://127.0.0.1:8191/": "http://127.0.0.1:8191/v1",
            "http://127.0.0.1:8191/v1": "http://127.0.0.1:8191/v1",
            " http://flaresolverr:8191/v1/ ": "http://flaresolverr:8191/v1",
        }
        for value, expected in cases.items():
            with patch.object(comicgrabr, "CF_SOLVER_URL", value):
                self.assertEqual(comicgrabr._get_cf_solver_endpoint(), expected, value)

    def test_is_cloudflare_challenge(self):
        managed = _fake_response(403, {"cf-mitigated": "challenge"}, CHALLENGE_HTML)
        restricted = _fake_response(403, {"server": "cloudflare"}, "<html><title>Restricted</title></html>")
        csrf_failure = _fake_response(403, {"server": "cloudflare"}, "The action you have requested is not allowed.")
        normal = _fake_response(200, {}, LOGIN_HTML)
        self.assertTrue(comicgrabr._is_cloudflare_challenge(managed))
        self.assertTrue(comicgrabr._is_cloudflare_challenge(restricted))
        self.assertFalse(comicgrabr._is_cloudflare_challenge(csrf_failure))
        self.assertFalse(comicgrabr._is_cloudflare_challenge(normal))

    def test_solve_cloudflare_challenge_parses_solution(self):
        with (
            patch.object(comicgrabr, "CF_SOLVER_URL", "http://127.0.0.1:8191"),
            patch.object(comicgrabr.requests, "post", return_value=_solver_ok_response()) as mock_post,
        ):
            result = comicgrabr.solve_cloudflare_challenge(comicgrabr.LOGIN_URL)

        self.assertEqual(mock_post.call_args.args[0], "http://127.0.0.1:8191/v1")
        sent = mock_post.call_args.kwargs["json"]
        self.assertEqual(sent["cmd"], "request.get")
        self.assertEqual(sent["maxTimeout"], 60000)
        self.assertEqual({c["name"] for c in result["cookies"]}, {"cf_clearance", "ci_session"})
        self.assertIn("Chrome", result["user_agent"])
        self.assertIn("ci_csrf_token", result["html"])

    def test_solved_page_with_background_cloudflare_script_is_accepted(self):
        html = LOGIN_HTML.replace(
            "</body>",
            '<script src="/cdn-cgi/challenge-platform/scripts/jsd/main.js"></script></body>',
        )
        with (
            patch.object(comicgrabr, "CF_SOLVER_URL", "http://127.0.0.1:8191/v1"),
            patch.object(comicgrabr.requests, "post", return_value=_solver_ok_response(html=html)),
        ):
            result = comicgrabr.solve_cloudflare_challenge(comicgrabr.LOGIN_URL)
        self.assertIn("ci_csrf_token", result["html"])

    def test_solve_cloudflare_challenge_errors(self):
        failures = [
            # HTTP error with a `detail` field
            _fake_response(408, json_data={"detail": "Timed out while loading the page or solving the challenge"}),
            # FlareSolverr status error with message
            _fake_response(500, json_data={"status": "error", "message": "Challenge not solved"}),
            # Non-JSON response
            _fake_response(502, text="Bad Gateway"),
            # Solver "succeeded" but returned a challenge page
            _solver_ok_response(html=CHALLENGE_HTML),
        ]
        with patch.object(comicgrabr, "CF_SOLVER_URL", "http://127.0.0.1:8191/v1"):
            for resp in failures:
                with patch.object(comicgrabr.requests, "post", return_value=resp):
                    with self.assertRaises(comicgrabr.CloudflareSolverError):
                        comicgrabr.solve_cloudflare_challenge(comicgrabr.LOGIN_URL)

            with patch.object(
                comicgrabr.requests,
                "post",
                side_effect=comicgrabr.requests.exceptions.ConnectionError("refused"),
            ):
                with self.assertRaises(comicgrabr.CloudflareSolverError):
                    comicgrabr.solve_cloudflare_challenge(comicgrabr.LOGIN_URL)

        with patch.object(comicgrabr, "CF_SOLVER_URL", ""):
            with self.assertRaises(comicgrabr.CloudflareSolverError):
                comicgrabr.solve_cloudflare_challenge(comicgrabr.LOGIN_URL)

    @unittest.skipUnless(HAS_REAL_BS4, "beautifulsoup4 is required to parse the login form")
    def test_login_uses_solver_cookies_user_agent_and_csrf(self):
        session = _fake_lcg_session()
        session.post.return_value = _fake_response(
            200, text="<html>My Comics</html>", url="https://leagueofcomicgeeks.com/member/home"
        )
        session.get.return_value = _fake_response(
            200, {"content-type": "application/vnd.ms-excel"}, content=XLS_BYTES
        )
        user_agent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36"

        with (
            patch.object(comicgrabr, "CF_SOLVER_URL", "http://127.0.0.1:8191/v1"),
            patch.object(comicgrabr, "_create_lcg_session", return_value=session),
            patch.object(comicgrabr.requests, "post", return_value=_solver_ok_response(user_agent=user_agent)),
            patch.object(comicgrabr, "send_discord_notification") as mock_notify,
        ):
            result = comicgrabr.login_and_download_pull_list()

        self.assertEqual(result, self.output_file)
        with open(self.output_file, "rb") as f:
            self.assertEqual(f.read(), XLS_BYTES)
        self.assertEqual(session.headers["User-Agent"], user_agent)
        cookie_names = {c.args[0] for c in session.cookies.set.call_args_list}
        self.assertEqual(cookie_names, {"cf_clearance", "ci_session"})
        self.assertEqual(session.post.call_args.kwargs["data"]["ci_csrf_token"], "tok123")
        # Login page came from the solver, so only the export was fetched directly.
        session.get.assert_called_once()
        self.assertEqual(session.get.call_args.args[0], comicgrabr.EXPORT_URL)
        mock_notify.assert_not_called()

    def test_login_without_solver_reports_cloudflare_block(self):
        session = _fake_lcg_session()
        session.get.return_value = _fake_response(403, {"cf-mitigated": "challenge"}, CHALLENGE_HTML)

        with (
            patch.object(comicgrabr, "CF_SOLVER_URL", ""),
            patch.object(comicgrabr, "_create_lcg_session", return_value=session),
            patch.object(comicgrabr, "send_discord_notification") as mock_notify,
        ):
            self.assertIsNone(comicgrabr.login_and_download_pull_list())

        mock_notify.assert_called_once()
        self.assertEqual(mock_notify.call_args.kwargs["title"], "Error: LCG Blocked by Cloudflare")
        self.assertIn("CF_SOLVER_URL", mock_notify.call_args.kwargs["description"])

    def test_login_reports_solver_failure(self):
        session = _fake_lcg_session()

        with (
            patch.object(comicgrabr, "CF_SOLVER_URL", "http://127.0.0.1:8191/v1"),
            patch.object(comicgrabr, "_create_lcg_session", return_value=session),
            patch.object(
                comicgrabr.requests,
                "post",
                side_effect=comicgrabr.requests.exceptions.ConnectionError("refused"),
            ),
            patch.object(comicgrabr, "send_discord_notification") as mock_notify,
        ):
            self.assertIsNone(comicgrabr.login_and_download_pull_list())

        mock_notify.assert_called_once()
        self.assertEqual(mock_notify.call_args.kwargs["title"], "Error: FlareSolverr Failed")
        session.get.assert_not_called()

    @unittest.skipUnless(HAS_REAL_BS4, "beautifulsoup4 is required to parse the login form")
    def test_login_still_challenged_after_solver(self):
        session = _fake_lcg_session()
        session.post.return_value = _fake_response(403, {"cf-mitigated": "challenge"}, CHALLENGE_HTML)

        with (
            patch.object(comicgrabr, "CF_SOLVER_URL", "http://127.0.0.1:8191/v1"),
            patch.object(comicgrabr, "_create_lcg_session", return_value=session),
            patch.object(comicgrabr.requests, "post", return_value=_solver_ok_response()),
            patch.object(comicgrabr, "send_discord_notification") as mock_notify,
        ):
            self.assertIsNone(comicgrabr.login_and_download_pull_list())

        mock_notify.assert_called_once()
        self.assertEqual(mock_notify.call_args.kwargs["title"], "Error: LCG Still Challenged After FlareSolverr")
        self.assertIn("LCG_IMPERSONATE", mock_notify.call_args.kwargs["description"])

    @unittest.skipUnless(HAS_REAL_BS4, "beautifulsoup4 is required to parse the login form")
    def test_export_html_is_rejected(self):
        session = _fake_lcg_session()
        session.post.return_value = _fake_response(
            200, text="<html>My Comics</html>", url="https://leagueofcomicgeeks.com/member/home"
        )
        session.get.return_value = _fake_response(
            200, {"content-type": "text/html; charset=UTF-8"}, "<!DOCTYPE html><html>Login</html>"
        )

        with (
            patch.object(comicgrabr, "CF_SOLVER_URL", "http://127.0.0.1:8191/v1"),
            patch.object(comicgrabr, "_create_lcg_session", return_value=session),
            patch.object(comicgrabr.requests, "post", return_value=_solver_ok_response()),
            patch.object(comicgrabr, "send_discord_notification") as mock_notify,
        ):
            self.assertIsNone(comicgrabr.login_and_download_pull_list())

        self.assertFalse(os.path.exists(self.output_file))
        self.assertEqual(mock_notify.call_args.kwargs["title"], "Error: Excel Download Failed")

    def test_create_lcg_session_impersonation(self):
        plain_session = MagicMock()
        plain_session.headers = {}
        fake_curl = MagicMock()

        # Default: plain requests session with static headers.
        with patch.object(comicgrabr.requests, "Session", return_value=plain_session):
            self.assertIs(comicgrabr._create_lcg_session(), plain_session)
        self.assertEqual(plain_session.headers["User-Agent"], comicgrabr.HEADERS["User-Agent"])
        fake_curl.Session.assert_not_called()

        # Impersonation enabled and curl_cffi available.
        with (
            patch.object(comicgrabr, "LCG_IMPERSONATE", "chrome"),
            patch.object(comicgrabr, "curl_requests", fake_curl),
        ):
            self.assertIs(comicgrabr._create_lcg_session(), fake_curl.Session.return_value)
        fake_curl.Session.assert_called_once_with(impersonate="chrome")

        # Impersonation requested but curl_cffi missing: fall back to requests.
        fallback_session = MagicMock()
        fallback_session.headers = {}
        with (
            patch.object(comicgrabr, "LCG_IMPERSONATE", "chrome"),
            patch.object(comicgrabr, "curl_requests", None),
            patch.object(comicgrabr.requests, "Session", return_value=fallback_session),
        ):
            self.assertIs(comicgrabr._create_lcg_session(), fallback_session)


if __name__ == "__main__":
    unittest.main()
