import json
import os
import queue
import sys
import tempfile
import threading
import time
import tkinter as tk
import unittest
from unittest import mock

import numpy as np
from PIL import Image, ImageDraw

import cashflow_grabber_gui as g

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

SOP_EXPORTS = [
    "Cash Flow by Business_CompA.xls",
    "Cash Flow - Sub-Business Wise_CompA.xls",
    "Group Cash Flow Statement_Group.xls",
    "Cash Flow by Business_CompB.xls",
    "Cash Flow - Sub-Business Wise_CompC.xls",
    "Cash Flow - Sub-Business Wise_CompD.xls",
    "Cash Flow by Business_CompE.xls",
    "Cash Flow - Sub-Business Wise_CompE.xls",
    "Cash Flow - Sub-Business Wise_CompF.xls",
]


class _DummyVar:
    def __init__(self, val):
        self._val = val

    def get(self):
        return self._val

    def set(self, val):
        self._val = val


class _DummyRoot:
    def winfo_id(self):
        return 999999

    def title(self, _txt=None):
        return ""

    def after(self, _ms, fn, *args):
        if callable(fn):
            fn(*args)


def make_headless_gui(strict_win: bool = True) -> g.GrabberMonitorGUI:
    gui = object.__new__(g.GrabberMonitorGUI)
    gui.root = _DummyRoot()
    gui.stop_event = threading.Event()
    gui.steps = []
    gui.var_out = _DummyVar(r".\exports")
    gui.var_app_path = _DummyVar(g.DEFAULT_APP_PATH)
    gui.var_launch_missing = _DummyVar(False)
    gui.var_period_year = _DummyVar("2026")
    gui.var_period_month = _DummyVar("10")
    gui.var_period_tag = _DummyVar("Oct-2026")
    gui.var_period_preview = _DummyVar("Oct 2026 | [Oct-2026] | 01/10/2026 -> 31/10/2026")
    gui.var_username = _DummyVar(g.DEFAULT_USERNAME)
    gui.var_password = _DummyVar("")
    gui.var_run_batch = _DummyVar(False)
    gui.var_batch_selection = _DummyVar("")
    gui.var_batch_summary = _DummyVar("Batch: 0/0 jobs enabled")
    gui.var_live_check = _DummyVar("")
    gui.section_labels = {}
    gui.source_recording = "example_recording.json"
    gui.window_regex = ".*ERP Desktop App.*"
    gui.app_path = g.DEFAULT_APP_PATH
    gui.launch_if_missing = False
    gui.maximize_erp_window = True
    gui.auto_skip_login_and_period = True
    gui.auto_confirm_overwrite = True
    gui.scale_click_xy = False
    gui.speed_multiplier = 1.0
    gui.max_window_wait = 25.0
    gui.max_image_wait = 30.0
    gui.image_confidence = 0.85
    gui.export_verify_timeout = 15.0
    gui.strict_window_check = strict_win
    gui.verify_save_file = True
    gui.export_filename = g.DEFAULT_EXPORT_FILENAME
    gui.enforce_full_sop_manifest = False
    gui.sop_expected_exports = list(SOP_EXPORTS)
    gui.batch_jobs = []
    gui.report_templates = {}
    gui._gui_period_version = 0
    gui.active_period_ctx = g.compute_period_context(2026, 10)
    gui._gui_company_version = 0
    gui.active_company_ctx = g.compute_company_context("", "")
    gui.logs = []
    gui.statuses = []
    gui.active_config_path = g.DEFAULT_CONFIG
    gui._ui_thread_id = threading.get_ident()
    gui._ui_queue = queue.Queue()
    gui._own_hwnd = 999999
    gui.batch_job_vars = []
    gui.batch_job_checks = []
    gui._syncing_batch_vars = False

    def _log(msg: str):
        gui.logs.append(msg)

    def _set_sec(sec: str, st: str):
        gui.statuses.append((sec, st))

    def _reset():
        pass

    gui.log = _log
    gui.set_section_status = _set_sec
    gui.set_live_check = lambda txt: gui.var_live_check.set(txt)
    gui._reset_controls = _reset
    return gui


class TestConfigValidation(unittest.TestCase):
    def _base_cfg(self):
        return {
            "output_folder": r".\exports",
            "speed_multiplier": 1.0,
            "max_window_wait": 25.0,
            "max_image_wait": 30.0,
            "image_confidence": 0.85,
            "export_verify_timeout": 15.0,
            "steps": [
                {"step": 1, "action": "click", "x": 10, "y": 20, "enabled": True},
            ],
        }

    def test_valid_config_returns_no_errors(self):
        self.assertEqual(g.validate_config(self._base_cfg()), [])

    def test_boundary_confidence_values(self):
        cfg_one = self._base_cfg()
        cfg_one["image_confidence"] = 1.0
        self.assertEqual(g.validate_config(cfg_one), [])

        cfg_zero = self._base_cfg()
        cfg_zero["image_confidence"] = 0.0
        self.assertTrue(any("image_confidence" in e for e in g.validate_config(cfg_zero)))

        cfg_over = self._base_cfg()
        cfg_over["image_confidence"] = 1.01
        self.assertTrue(any("image_confidence" in e for e in g.validate_config(cfg_over)))

    def test_error_conditions_detected(self):
        cfg = self._base_cfg()
        cfg["output_folder"] = ""
        cfg["launch_if_missing"] = True
        cfg["app_path"] = ""
        cfg["steps"] = [
            {"step": 10, "action": "bogus", "delay_before": -1, "timeout_seconds": 0, "enabled": True},
            {"step": 11, "action": "click", "enabled": True},
            {"step": 12, "action": "click", "x": 1, "y": 1, "needs_calibration": True, "enabled": True},
        ]
        errs = g.validate_config(cfg)
        joined = "\n".join(errs)
        self.assertIn("output_folder", joined)
        self.assertIn("app_path", joined)
        self.assertIn("invalid action", joined)
        self.assertIn("delay_before", joined)
        self.assertIn("timeout_seconds", joined)
        self.assertIn("click requires", joined)
        self.assertIn("needs_calibration", joined)

    def test_select_dropdown_option_validation(self):
        good_cfg = self._base_cfg()
        good_cfg["steps"] = [
            {
                "step": 17,
                "action": "select_dropdown_option",
                "dropdown_kind": "year",
                "text": "{{period_fy_year_option}}",
                "x": 902,
                "y": 541,
                "max_steps": 30,
                "enabled": True,
            }
        ]
        self.assertEqual(g.validate_config(good_cfg), [])

        bad_cfg = self._base_cfg()
        bad_cfg["steps"] = [
            {"step": 1, "action": "select_dropdown_option", "text": "", "enabled": True},
            {"step": 2, "action": "select_dropdown_option", "text": "Jul 1 2026", "dropdown_kind": "day", "max_steps": 0, "x": 902, "enabled": True},
        ]
        errs = "\n".join(g.validate_config(bad_cfg))
        self.assertIn("target_option", errs)
        self.assertIn("dropdown_kind", errs)
        self.assertIn("max_steps", errs)
        self.assertIn("both 'x' and 'y'", errs)


class TestSecretsAndTokens(unittest.TestCase):
    def test_resolve_step_text_and_secret_redaction(self):
        rv = {"username": "demo_user", "password": "MySecretPassword!", "target_period_tag": "Oct-2026"}
        self.assertEqual(g.resolve_step_text("{{username}}", rv), "demo_user")
        self.assertEqual(g.resolve_step_text("[{{target_period_tag}}]", rv), "[Oct-2026]")
        self.assertTrue(g.is_secret_step({"action": "type_text", "text": "{{password}}"}))
        self.assertTrue(g.is_secret_step({"action": "type_text", "text": "abc", "secret": True}))
        self.assertFalse(g.is_secret_step({"action": "type_text", "text": "{{username}}"}))

    def test_build_config_never_serializes_password(self):
        gui = make_headless_gui()
        gui.var_password.set("SuperSecret123")
        gui.steps = [{"step": 1, "action": "key", "key": "enter", "enabled": True}]
        cfg = gui.build_config()
        dumped = json.dumps(cfg)
        self.assertNotIn("SuperSecret123", dumped)
        self.assertNotIn('"password"', dumped)
        self.assertNotIn("run_cleanup_after", cfg)
        self.assertNotIn("cleanup_bat", cfg)
        self.assertNotIn("cleanup_timeout_seconds", cfg)


class TestERPStateAndSkip(unittest.TestCase):
    def test_detect_erp_state_variants(self):
        with mock.patch.object(g, "list_visible_window_titles", return_value=[]):
            with mock.patch.object(g, "get_window_title", return_value=""):
                with mock.patch.object(g.user32, "GetForegroundWindow", return_value=0):
                    with mock.patch.object(g.user32, "EnumWindows", return_value=True):
                        st = g.detect_erp_state()
                        self.assertFalse(st["running"])

        def _mock_state_for_title(title: str):
            with mock.patch.object(g.user32, "GetForegroundWindow", return_value=12345), \
                 mock.patch.object(g.user32, "IsWindowVisible", return_value=1), \
                 mock.patch.object(g, "get_window_title", return_value=title), \
                 mock.patch.object(g, "is_window_responding", return_value=("(not responding)" not in title.lower())):
                return g.detect_erp_state(".*ERP Desktop App.*", "Oct-2026")

        unlogged = _mock_state_for_title("192.0.2.10 - ExampleCorp - ERP Desktop App [Nov-2026] [Version  - 2.4.9]")
        self.assertTrue(unlogged["running"])
        self.assertFalse(unlogged["logged_in"])
        self.assertFalse(unlogged["period_set"])

        logged_nov = _mock_state_for_title(
            "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - Company A Holdings Ltd]  [Nov-2026] [Version  - 2.4.9]"
        )
        self.assertTrue(logged_nov["logged_in"])
        self.assertFalse(logged_nov["period_set"])

        logged_oct = _mock_state_for_title(
            "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - Company A Holdings Ltd]  [Oct-2026] [Version  - 2.4.9]"
        )
        self.assertTrue(logged_oct["logged_in"])
        self.assertTrue(logged_oct["period_set"])

        hung = _mock_state_for_title(
            "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - Company A Holdings Ltd]  [Oct-2026] (Not Responding)"
        )
        self.assertTrue(hung["not_responding"])

    def test_run_guarded_skips_login_and_period_when_already_set(self):
        gui = make_headless_gui()
        with tempfile.TemporaryDirectory() as tmp:
            cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": True,
                "target_period_tag": "Oct-2026",
                "steps": [
                    {"step": 1, "task_section": "1. Login & Auth", "action": "type_text", "text": "{{username}}", "skip_if_logged_in": True, "enabled": True},
                    {"step": 2, "task_section": "2. Set Period", "action": "click", "x": 10, "y": 10, "skip_if_period_set": True, "enabled": True},
                    {"step": 3, "task_section": "3. Company & Nav", "action": "key", "key": "f5", "enabled": True},
                ],
            }
            fake_state = {
                "running": True,
                "logged_in": True,
                "period_set": True,
                "not_responding": False,
                "title": "ERP Desktop App [01 - ExampleCorp] [Oct-2026]",
                "hwnd": 0,
            }
            with mock.patch.object(g, "detect_erp_state", return_value=fake_state), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "press") as mock_press, \
                 mock.patch.object(g.pyautogui, "hotkey") as mock_hotkey:
                gui.run_guarded(cfg, credentials={"username": "", "password": ""})

            mock_hotkey.assert_not_called()
            mock_press.assert_called_once_with("f5")


class TestNotRespondingHandling(unittest.TestCase):
    def test_is_window_responding_detects_title_and_hung_api(self):
        self.assertFalse(g.is_window_responding(123, "ERP Desktop App (Not Responding)"))
        with mock.patch.object(g.user32, "IsHungAppWindow", return_value=1, create=True):
            self.assertFalse(g.is_window_responding(123, "ERP Desktop App"))
        with mock.patch.object(g.user32, "IsHungAppWindow", return_value=0, create=True):
            self.assertTrue(g.is_window_responding(123, "ERP Desktop App"))

    def test_wait_for_window_waits_for_recovery_then_succeeds(self):
        gui = make_headless_gui(strict_win=True)
        calls = {"n": 0}

        def _fake_responding(_hwnd, _title=""):
            calls["n"] += 1
            return calls["n"] >= 3

        with mock.patch.object(g, "find_matching_window", return_value=(777, "ERP Desktop App")), \
             mock.patch.object(g, "is_window_responding", side_effect=_fake_responding), \
             mock.patch.object(g, "bring_window_to_front", return_value=True):
            hwnd, title = gui.wait_for_window("ERP Desktop App", max_wait=3.0, section="3. Company & Nav", step_no=99)
            self.assertEqual((hwnd, title), (777, "ERP Desktop App"))
            self.assertGreaterEqual(calls["n"], 3)

    def test_wait_for_window_times_out_when_stuck_not_responding(self):
        gui = make_headless_gui(strict_win=True)
        with mock.patch.object(g, "find_matching_window", return_value=(777, "ERP Desktop App (Not Responding)")), \
             mock.patch.object(g, "is_window_responding", return_value=False):
            with self.assertRaises(RuntimeError) as ctx:
                gui.wait_for_window("ERP Desktop App", max_wait=0.35, section="3. Company & Nav", step_no=99)
            self.assertIn("Not Responding", str(ctx.exception))


class TestTemplateMatching(unittest.TestCase):
    def test_wait_for_image_match_mismatch_missing_and_region_fallback(self):
        gui = make_headless_gui()
        with tempfile.TemporaryDirectory() as tmp:
            # Build synthetic 300x200 screen with distinct pattern centered at (170, 90)
            screen = Image.new("RGB", (300, 200), (240, 240, 240))
            draw = ImageDraw.Draw(screen)
            draw.rectangle([150, 75, 190, 105], fill=(20, 90, 200), outline=(255, 220, 0), width=3)
            draw.line([152, 77, 188, 103], fill=(255, 255, 255), width=2)
            tpl = screen.crop((150, 75, 190, 105))  # 40x30
            tpl_path = os.path.join(tmp, "btn.png")
            tpl.save(tpl_path)

            # 1. Exact match via full screen and tiny-region fallback (region 10x10 < tpl 40x30)
            with mock.patch.object(g.ImageGrab, "grab", return_value=screen):
                cx, cy, score = gui.wait_for_image(
                    tpl_path, confidence=0.85, max_wait=1.0, region=(10, 10, 20, 20), section="4. Report & Preview", step_no=25
                )
                self.assertGreaterEqual(score, 0.99)
                self.assertAlmostEqual(cx, 170, delta=2)
                self.assertAlmostEqual(cy, 90, delta=2)

            # 2. Mismatch on blank screen -> RuntimeError timeout
            blank = Image.new("RGB", (300, 200), (240, 240, 240))
            with mock.patch.object(g.ImageGrab, "grab", return_value=blank):
                with self.assertRaises(RuntimeError):
                    gui.wait_for_image(tpl_path, confidence=0.85, max_wait=0.35, section="4. Report & Preview", step_no=25)

            # 3. Missing image -> FileNotFoundError
            with self.assertRaises(FileNotFoundError):
                gui.wait_for_image(os.path.join(tmp, "missing.png"), max_wait=0.2, step_no=25)


class TestExportVerificationAndOverwrite(unittest.TestCase):
    def test_is_file_ready_rejects_empty_accepts_nonzero(self):
        with tempfile.TemporaryDirectory() as tmp:
            zero = os.path.join(tmp, "empty.xls")
            open(zero, "wb").close()
            self.assertFalse(g.is_file_ready(zero, settle_sec=0.05))

            ok = os.path.join(tmp, "valid.xls")
            with open(ok, "wb") as f:
                f.write(b"ExcelData")
            self.assertTrue(g.is_file_ready(ok, settle_sec=0.05))

    def test_wait_for_export_file_exact_match_ignores_unrelated_and_confirms_overwrite(self):
        gui = make_headless_gui()
        with tempfile.TemporaryDirectory() as tmp:
            before = g.snapshot_folder_files(tmp)
            # Create unrelated file + temp lock file
            with open(os.path.join(tmp, "Other Report.xls"), "wb") as f:
                f.write(b"unrelated")
            with open(os.path.join(tmp, "~$CompF - Sub-Business Wise.xls"), "wb") as f:
                f.write(b"lock")

            # Should time out if only unrelated or ~$ files exist
            with mock.patch.object(g, "confirm_overwrite_dialog_if_present", return_value=False):
                with self.assertRaises(RuntimeError):
                    gui.wait_for_export_file(
                        tmp, before, timeout=0.4, step_no=27, expected_ext=".xls", expected_filename="CompF - Sub-Business Wise.xls"
                    )

            # Spawn writer after brief delay + simulate Confirm Save As dialog once
            def _delayed_write():
                time.sleep(0.2)
                with open(os.path.join(tmp, "CompF - Sub-Business Wise.xls"), "wb") as f:
                    f.write(b"real xls payload")

            t = threading.Thread(target=_delayed_write, daemon=True)
            t.start()
            with mock.patch.object(g, "find_matching_window", side_effect=[(888, "Confirm Save As"), None, None, None]), \
                 mock.patch.object(g, "is_window_responding", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(g.pyautogui, "hotkey") as mock_hotkey:
                found = gui.wait_for_export_file(
                    tmp,
                    before,
                    timeout=3.0,
                    step_no=27,
                    expected_ext=".xls",
                    expected_filename="CompF - Sub-Business Wise.xls",
                    auto_confirm_overwrite=True,
                )
            t.join(timeout=2.0)
            self.assertEqual(found, ["CompF - Sub-Business Wise.xls"])
            mock_hotkey.assert_called_with("alt", "y")


class TestExportCompleteness(unittest.TestCase):
    def test_verify_export_completeness_9_of_9_vs_8_of_9(self):
        with tempfile.TemporaryDirectory() as tmp:
            start_snap = g.snapshot_folder_files(tmp)
            for name in SOP_EXPORTS:
                with open(os.path.join(tmp, name), "wb") as f:
                    f.write(b"data")

            ok_all, missing_all = g.verify_export_completeness(tmp, SOP_EXPORTS, start_snap, set(SOP_EXPORTS))
            self.assertTrue(ok_all)
            self.assertEqual(missing_all, [])

            removed_name = SOP_EXPORTS[1]
            os.remove(os.path.join(tmp, removed_name))
            ok_partial, missing_partial = g.verify_export_completeness(tmp, SOP_EXPORTS, start_snap, set(SOP_EXPORTS))
            self.assertFalse(ok_partial)
            self.assertEqual(len(missing_partial), 1)
            self.assertIn(removed_name, missing_partial[0])

    def test_run_guarded_halts_with_error_on_export_failure(self):
        gui = make_headless_gui()
        with tempfile.TemporaryDirectory() as tmp:
            cfg = {
                "output_folder": tmp,
                "export_verify_timeout": 1.0,
                "steps": [
                    {
                        "step": 27,
                        "task_section": "5. Export & Save File",
                        "action": "key",
                        "key": "enter",
                        "window": "",
                        "verify_export": True,
                        "expected_filename": "Cash Flow - Sub-Business Wise_CompF.xls",
                        "timeout_seconds": 1.0,
                        "enabled": True,
                    }
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g.pyautogui, "press"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui.run_guarded(cfg)

            mock_info.assert_not_called()
            mock_err.assert_called_once()
            self.assertTrue(any(st == "ERROR" for _, st in gui.statuses))


class TestPeriodAndMonthEndDates(unittest.TestCase):
    def test_month_end_calculation_28_29_30_31(self):
        oct_ctx = g.compute_period_context(2026, 10)
        self.assertEqual(oct_ctx["date_from"], "01/10/2026")
        self.assertEqual(oct_ctx["date_to"], "31/10/2026")
        self.assertEqual(oct_ctx["period_label"], "Oct 2026")
        self.assertEqual(oct_ctx["period_tag"], "Oct-2026")

        apr_ctx = g.compute_period_context(2026, 4)
        self.assertEqual(apr_ctx["date_from"], "01/04/2026")
        self.assertEqual(apr_ctx["date_to"], "30/04/2026")
        self.assertEqual(apr_ctx["period_label"], "Apr 2026")

        feb_non_leap = g.compute_period_context(2026, 2)
        self.assertEqual(feb_non_leap["date_from"], "01/02/2026")
        self.assertEqual(feb_non_leap["date_to"], "28/02/2026")
        self.assertEqual(feb_non_leap["period_tag"], "Feb-2026")

        feb_leap = g.compute_period_context(2024, 2)
        self.assertEqual(feb_leap["date_from"], "01/02/2024")
        self.assertEqual(feb_leap["date_to"], "29/02/2024")
        self.assertEqual(feb_leap["period_label"], "Feb 2024")

    def test_invalid_period_raises_and_fails_validation(self):
        for bad_y, bad_m in ((2026, 0), (2026, 13), (1800, 10), (True, 10), (2026, False)):
            with self.assertRaises(ValueError):
                g.compute_period_context(bad_y, bad_m)

        errs = g.validate_config({
            "output_folder": r".\exports",
            "period_year": 1800,
            "period_month": 13,
            "steps": [{"step": 1, "action": "key", "key": "enter", "enabled": True}],
        })
        joined = "\n".join(errs)
        self.assertIn("period_year", joined)
        self.assertIn("period_month", joined)

    def test_constant_period_tokens_in_run_guarded(self):
        gui = make_headless_gui()
        copied: list[str] = []
        with tempfile.TemporaryDirectory() as tmp:
            cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "period_year": 2024,
                "period_month": 2,
                "steps": [
                    {
                        "step": 1,
                        "task_section": "4. Report & Preview",
                        "action": "type_text",
                        "text": "{{period_year}}|{{period_month}}|{{period_label}}|{{period_tag}}|{{date_from}}|{{date_to}}",
                        "window": "",
                        "enabled": True,
                    }
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: copied.append(s)), \
                 mock.patch.object(g.pyautogui, "hotkey"):
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

        self.assertEqual(copied, ["2024|02|Feb 2024|Feb-2024|01/02/2024|29/02/2024"])

    def test_dynamic_period_options_and_title_tags(self):
        jul_2025 = g.compute_period_context(2025, 7)
        self.assertEqual(jul_2025["period_tag"], "Jul-2025")
        self.assertEqual(jul_2025["period_title_tag"], "[Jul-2025]")
        self.assertEqual(jul_2025["target_period_tag"], "Jul-2025")
        self.assertEqual(jul_2025["period_fy_year_option"], "Jul 1 2025")
        self.assertEqual(jul_2025["period_month_option"], "Jul 1 2025")
        self.assertEqual(jul_2025["date_from"], "01/07/2025")
        self.assertEqual(jul_2025["date_to"], "31/07/2025")

        oct_2026 = g.compute_period_context(2026, 10)
        self.assertEqual(oct_2026["period_title_tag"], "[Oct-2026]")
        self.assertEqual(oct_2026["period_fy_year_option"], "Jul 1 2026")
        self.assertEqual(oct_2026["period_month_option"], "Oct 1 2026")

        nov_2026 = g.compute_period_context(2026, 11)
        self.assertEqual(nov_2026["period_title_tag"], "[Nov-2026]")
        self.assertEqual(nov_2026["period_fy_year_option"], "Jul 1 2026")
        self.assertEqual(nov_2026["period_month_option"], "Nov 1 2026")
        self.assertEqual(nov_2026["date_to"], "30/11/2026")

        jan_2026 = g.compute_period_context(2026, 1)
        self.assertEqual(jan_2026["period_title_tag"], "[Jan-2026]")
        self.assertEqual(jan_2026["period_fy_year_option"], "Jul 1 2025")
        self.assertEqual(jan_2026["period_month_option"], "Jan 1 2026")

        feb_2024 = g.compute_period_context(2024, 2)
        self.assertEqual(feb_2024["period_title_tag"], "[Feb-2024]")
        self.assertEqual(feb_2024["period_fy_year_option"], "Jul 1 2023")
        self.assertEqual(feb_2024["period_month_option"], "Feb 1 2024")
        self.assertEqual(feb_2024["date_to"], "29/02/2024")

    def test_parse_period_from_config_variants(self):
        self.assertEqual(g.parse_period_from_config({"period_tag": "Jul 1 2025"}), (2025, 7))
        self.assertEqual(g.parse_period_from_config({"period_tag": "[Jul-2025]"}), (2025, 7))
        self.assertEqual(g.parse_period_from_config({"target_period_tag": "Jul-2025"}), (2025, 7))
        self.assertEqual(g.parse_period_from_config({"period_month_option": "Oct 1 2026"}), (2026, 10))
        self.assertEqual(g.parse_period_from_config({"period_label": "Nov 2026"}), (2026, 11))

    def test_gui_period_change_syncs_preview_and_build_config(self):
        gui = make_headless_gui()
        gui.steps = [{"step": 1, "action": "key", "key": "enter", "enabled": True}]

        for year, month, exp_tag, exp_fy, exp_mon, exp_from, exp_to in (
            ("2025", "07", "Jul-2025", "Jul 1 2025", "Jul 1 2025", "01/07/2025", "31/07/2025"),
            ("2026", "11", "Nov-2026", "Jul 1 2026", "Nov 1 2026", "01/11/2026", "30/11/2026"),
            ("2024", "02", "Feb-2024", "Jul 1 2023", "Feb 1 2024", "01/02/2024", "29/02/2024"),
        ):
            gui.var_period_year.set(year)
            gui.var_period_month.set(month)
            gui._update_period_preview()
            self.assertEqual(gui.var_period_tag.get(), exp_tag)
            self.assertIn(f"[{exp_tag}]", gui.var_period_preview.get())
            self.assertIn(f"{exp_from} -> {exp_to}", gui.var_period_preview.get())

            cfg = gui.build_config()
            self.assertEqual(cfg["period_tag"], exp_tag)
            self.assertEqual(cfg["target_period_tag"], exp_tag)
            self.assertEqual(cfg["period_fy_year_option"], exp_fy)
            self.assertEqual(cfg["period_month_option"], exp_mon)
            self.assertEqual(cfg["date_from"], exp_from)
            self.assertEqual(cfg["date_to"], exp_to)

    def test_dynamic_set_period_title_check_and_auto_skip(self):
        # 1. If ERP currently shows [Nov-2026] while user configured Jul-2025, detect_erp_state must NOT mark period_set=True.
        nov_title = "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - Company A Holdings Ltd]  [Nov-2026] [Version  - 2.4.9]"
        jul_title = "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - Company A Holdings Ltd]  [Jul-2025] [Version  - 2.4.9]"
        with mock.patch.object(g.user32, "GetForegroundWindow", return_value=12345), \
             mock.patch.object(g.user32, "IsWindowVisible", return_value=1), \
             mock.patch.object(g, "get_window_title", return_value=nov_title), \
             mock.patch.object(g, "is_window_responding", return_value=True):
            st_mismatch = g.detect_erp_state(".*ERP Desktop App.*", "Jul-2025")
            self.assertTrue(st_mismatch["logged_in"])
            self.assertFalse(st_mismatch["period_set"])

        with mock.patch.object(g.user32, "GetForegroundWindow", return_value=12345), \
             mock.patch.object(g.user32, "IsWindowVisible", return_value=1), \
             mock.patch.object(g, "get_window_title", return_value=jul_title), \
             mock.patch.object(g, "is_window_responding", return_value=True):
            st_match = g.detect_erp_state(".*ERP Desktop App.*", "[Jul-2025]")
            self.assertTrue(st_match["logged_in"])
            self.assertTrue(st_match["period_set"])

        # 2. run_guarded must run Set Period (keyboard Jul 1 2025 / Jul 1 2025) and wait for [Jul-2025] on mismatch.
        gui = make_headless_gui()
        waited_windows: list[str] = []

        def _fake_wait(exp, max_wait, section="", step_no="?"):
            waited_windows.append(exp)
            return (111, jul_title)

        with tempfile.TemporaryDirectory() as tmp:
            cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": True,
                "period_year": 2025,
                "period_month": 7,
                "steps": [
                    {
                        "step": 18,
                        "task_section": "2. Set Period",
                        "action": "type_text",
                        "text": "{{period_fy_year_option}}",
                        "input_mode": "keyboard",
                        "type_interval": 0.03,
                        "window": "ERP Desktop App",
                        "skip_if_period_set": True,
                        "enabled": True,
                    },
                    {
                        "step": 21,
                        "task_section": "2. Set Period",
                        "action": "type_text",
                        "text": "{{period_month_option}}",
                        "input_mode": "keyboard",
                        "type_interval": 0.03,
                        "window": "ERP Desktop App",
                        "skip_if_period_set": True,
                        "enabled": True,
                    },
                    {
                        "step": 24,
                        "task_section": "2. Set Period",
                        "action": "key",
                        "key": "enter",
                        "window": "ERP Desktop App",
                        "expect_title_contains": "[{{period_tag}}]",
                        "skip_if_period_set": True,
                        "enabled": True,
                    },
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value=st_mismatch), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(gui, "wait_for_window", side_effect=_fake_wait), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "write") as mock_write, \
                 mock.patch.object(g.pyautogui, "press") as mock_press:
                gui.run_guarded(cfg)

            self.assertEqual(
                mock_write.call_args_list,
                [
                    mock.call("Jul 1 2025", interval=0.03),
                    mock.call("Jul 1 2025", interval=0.03),
                ],
            )
            mock_press.assert_called_once_with("enter")
            self.assertIn("[Jul-2025]", waited_windows)

            # 3. When ERP title already shows [Jul-2025], Set Period is auto-skipped.
            waited_windows.clear()
            with mock.patch.object(g, "detect_erp_state", return_value=st_match), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(gui, "wait_for_window", side_effect=_fake_wait), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "write") as mock_write_skip:
                gui.run_guarded(cfg)

            mock_write_skip.assert_not_called()
            self.assertEqual(waited_windows, [])

    def test_expect_title_contains_tracks_dynamic_period_changes_during_execution(self):
        def _set_period_steps():
            return [
                {
                    "step": 17,
                    "task_section": "2. Set Period",
                    "action": "click",
                    "button": "left",
                    "x": 902,
                    "y": 541,
                    "window": "ERP Desktop App",
                    "skip_if_period_set": True,
                    "enabled": True,
                },
                {
                    "step": 18,
                    "task_section": "2. Set Period",
                    "action": "type_text",
                    "text": "{{period_fy_year_option}}",
                    "input_mode": "keyboard",
                    "type_interval": 0.03,
                    "window": "ERP Desktop App",
                    "skip_if_period_set": True,
                    "enabled": True,
                },
                {
                    "step": 21,
                    "task_section": "2. Set Period",
                    "action": "type_text",
                    "text": "{{period_month_option}}",
                    "input_mode": "keyboard",
                    "type_interval": 0.03,
                    "window": "ERP Desktop App",
                    "skip_if_period_set": True,
                    "enabled": True,
                },
                {
                    "step": 24,
                    "task_section": "2. Set Period",
                    "action": "click",
                    "button": "left",
                    "x": 1106,
                    "y": 571,
                    "window": "ERP Desktop App",
                    "expect_title_contains": "[{{period_tag}}]",
                    "skip_if_period_set": True,
                    "enabled": True,
                },
            ]

        base_erp = {
            "running": True,
            "logged_in": True,
            "period_set": False,
            "not_responding": False,
            "title": "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - Company A Holdings Ltd]  [Dec-2026]",
            "hwnd": 111,
        }

        with tempfile.TemporaryDirectory() as tmp:
            # Case A: stale period_tag='Nov-2026' healed from period_year=2026 / period_month=10 -> checks [Oct-2026]
            gui_a = make_headless_gui()
            waits_a: list[str] = []
            cfg_a = {
                "output_folder": tmp,
                "auto_skip_login_and_period": True,
                "scale_click_xy": False,
                "period_year": 2026,
                "period_month": 10,
                "period_tag": "Nov-2026",
                "target_period_tag": "Nov-2026",
                "steps": _set_period_steps(),
            }
            with mock.patch.object(g, "detect_erp_state", return_value=base_erp), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(gui_a, "wait_for_window", side_effect=lambda exp, *_a, **_k: waits_a.append(exp) or (111, base_erp["title"])), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "click"), \
                 mock.patch.object(g.pyautogui, "write") as mock_write_a:
                gui_a.run_guarded(cfg_a)

            self.assertEqual(
                mock_write_a.call_args_list,
                [mock.call("Jul 1 2026", interval=0.03), mock.call("Oct 1 2026", interval=0.03)],
            )
            self.assertIn("[Oct-2026]", waits_a)
            self.assertNotIn("[Nov-2026]", waits_a)
            self.assertEqual(gui_a.active_period_ctx["period_tag"], "Oct-2026")

            # Case B: live GUI period change mid-run from Nov-2026 to Oct-2026 during Step 17
            gui_b = make_headless_gui()
            waits_b: list[str] = []
            cfg_b = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "scale_click_xy": False,
                "period_year": 2026,
                "period_month": 11,
                "period_tag": "Nov-2026",
                "steps": _set_period_steps(),
            }

            def _click_b(x, y, **_k):
                if (x, y) == (902, 541):
                    gui_b.var_period_year.set("2026")
                    gui_b.var_period_month.set("10")
                    gui_b._update_period_preview()

            with mock.patch.object(g, "detect_erp_state", return_value=base_erp), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(gui_b, "wait_for_window", side_effect=lambda exp, *_a, **_k: waits_b.append(exp) or (111, base_erp["title"])), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "click", side_effect=_click_b), \
                 mock.patch.object(g.pyautogui, "write") as mock_write_b:
                gui_b.run_guarded(cfg_b)

            self.assertEqual(
                mock_write_b.call_args_list,
                [mock.call("Jul 1 2026", interval=0.03), mock.call("Oct 1 2026", interval=0.03)],
            )
            self.assertIn("[Oct-2026]", waits_b)
            self.assertNotIn("[Nov-2026]", waits_b)

            # Case C: config period_tag changes mid-run right before Step 24 expect_title_contains check
            gui_c = make_headless_gui()
            waits_c: list[str] = []
            cfg_c = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "scale_click_xy": False,
                "period_year": 2026,
                "period_month": 11,
                "period_tag": "Nov-2026",
                "steps": _set_period_steps(),
            }

            def _click_c(x, y, **_k):
                if (x, y) == (1106, 571):
                    cfg_c["period_tag"] = "Jul-2025"

            with mock.patch.object(g, "detect_erp_state", return_value=base_erp), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(gui_c, "wait_for_window", side_effect=lambda exp, *_a, **_k: waits_c.append(exp) or (111, base_erp["title"])), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "click", side_effect=_click_c), \
                 mock.patch.object(g.pyautogui, "write"):
                gui_c.run_guarded(cfg_c)

            self.assertIn("[Jul-2025]", waits_c)
            self.assertNotIn("[Nov-2026]", waits_c)
            self.assertEqual(gui_c.active_period_ctx["period_tag"], "Jul-2025")

    def test_load_and_save_config_sync_active_period_context(self):
        gui = make_headless_gui()

        with tempfile.TemporaryDirectory() as tmp:
            cfg_path = os.path.join(tmp, "test_cfg.json")
            with open(cfg_path, "w", encoding="utf-8") as f:
                json.dump(
                    {
                        "output_folder": tmp,
                        "period_year": 2026,
                        "period_month": 10,
                        "steps": [{"step": 1, "action": "key", "key": "enter", "enabled": True}],
                    },
                    f,
                )

            gui.load_config_file(cfg_path)
            self.assertEqual(gui.active_period_ctx["period_tag"], "Oct-2026")
            self.assertEqual(gui.var_period_tag.get(), "Oct-2026")
            self.assertIn("[Oct-2026]", gui.var_period_preview.get())

            gui.var_period_year.set("2025")
            gui.var_period_month.set("07")
            gui._update_period_preview()
            built = gui.build_config()
            self.assertEqual(built["period_tag"], "Jul-2025")
            self.assertEqual(built["period_title_tag"], "[Jul-2025]")
            self.assertEqual(built["target_period_tag"], "Jul-2025")
            self.assertEqual(built["period_fy_year_option"], "Jul 1 2025")
            self.assertEqual(built["period_month_option"], "Jul 1 2025")
            self.assertEqual(built["date_from"], "01/07/2025")
            self.assertEqual(built["date_to"], "31/07/2025")

    def test_post_login_auto_skip_rechecks_dynamic_period_tag(self):
        steps = [
            {
                "step": 9,
                "task_section": "1. Login & Auth",
                "action": "key",
                "key": "enter",
                "window": "",
                "skip_if_logged_in": True,
                "enabled": True,
            },
            {
                "step": 24,
                "task_section": "2. Set Period",
                "action": "click",
                "x": 1106,
                "y": 571,
                "window": "ERP Desktop App",
                "expect_title_contains": "[{{period_tag}}]",
                "skip_if_period_set": True,
                "enabled": True,
            },
        ]

        unlogged = {
            "running": True,
            "logged_in": False,
            "period_set": False,
            "not_responding": False,
            "title": "192.0.2.10 - ExampleCorp - ERP Desktop App [Version  - 2.4.9]",
            "hwnd": 111,
        }
        post_login_oct = {
            "running": True,
            "logged_in": True,
            "period_set": True,
            "not_responding": False,
            "title": "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - ExampleCorp] [Oct-2026]",
            "hwnd": 111,
        }
        post_login_nov = {
            "running": True,
            "logged_in": True,
            "period_set": False,
            "not_responding": False,
            "title": "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - ExampleCorp] [Nov-2026]",
            "hwnd": 111,
        }

        with tempfile.TemporaryDirectory() as tmp:
            # 1. After login, ERP already matches configured Oct-2026 -> Set Period is skipped
            gui1 = make_headless_gui()
            waits1: list[str] = []
            cfg1 = {
                "output_folder": tmp,
                "auto_skip_login_and_period": True,
                "scale_click_xy": False,
                "period_year": 2026,
                "period_month": 10,
                "steps": steps,
            }
            with mock.patch.object(g, "detect_erp_state", side_effect=[unlogged, post_login_oct]), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(gui1, "wait_for_window", side_effect=lambda exp, *_a, **_k: waits1.append(exp) or (111, post_login_oct["title"])), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "press"), \
                 mock.patch.object(g.pyautogui, "click") as mock_click1:
                gui1.run_guarded(cfg1)

            mock_click1.assert_not_called()
            self.assertNotIn("[Oct-2026]", waits1)

            # 2. After login, ERP shows [Nov-2026] while configured is Oct-2026 -> Set Period runs and verifies [Oct-2026]
            gui2 = make_headless_gui()
            waits2: list[str] = []
            cfg2 = {
                "output_folder": tmp,
                "auto_skip_login_and_period": True,
                "scale_click_xy": False,
                "period_year": 2026,
                "period_month": 10,
                "steps": steps,
            }
            with mock.patch.object(g, "detect_erp_state", side_effect=[unlogged, post_login_nov]), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(gui2, "wait_for_window", side_effect=lambda exp, *_a, **_k: waits2.append(exp) or (111, post_login_oct["title"])), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "press"), \
                 mock.patch.object(g.pyautogui, "click") as mock_click2:
                gui2.run_guarded(cfg2)

            mock_click2.assert_called_once()
            self.assertIn("[Oct-2026]", waits2)


class TestAppPathAndCredentials(unittest.TestCase):
    def test_default_app_path_and_username(self):
        self.assertEqual(g.DEFAULT_APP_PATH, r"C:\Program Files\ExampleERP\ERPDesktopApp.exe")
        self.assertEqual(g.DEFAULT_USERNAME, "")

    def test_optional_launch_if_missing_uses_app_path(self):
        gui = make_headless_gui()
        with tempfile.TemporaryDirectory() as tmp:
            cfg = {
                "output_folder": tmp,
                "app_path": g.DEFAULT_APP_PATH,
                "launch_if_missing": True,
                "steps": [
                    {"step": 1, "task_section": "3. Company & Nav", "action": "key", "key": "f5", "window": "", "enabled": True}
                ],
            }
            not_running = {"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}
            running = {"running": True, "logged_in": False, "period_set": False, "not_responding": False, "title": "ERP Desktop App [Nov-2026]", "hwnd": 0}
            with mock.patch.object(g, "detect_erp_state", side_effect=[not_running, running]), \
                 mock.patch.object(g.os.path, "exists", return_value=True), \
                 mock.patch.object(g.os, "startfile", create=True) as mock_start, \
                 mock.patch.object(gui, "wait_for_window", return_value=(None, "")), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "press"):
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_start.assert_called_once_with(g.DEFAULT_APP_PATH)

    def test_env_credential_fallback_and_non_persistence(self):
        gui = make_headless_gui()
        gui.var_password.set("RuntimeOnlySecret!")
        gui.steps = [{"step": 1, "action": "key", "key": "enter", "enabled": True}]
        cfg = gui.build_config()
        self.assertEqual(cfg["app_path"], g.DEFAULT_APP_PATH)
        self.assertEqual(cfg["period_year"], 2026)
        self.assertEqual(cfg["period_month"], 10)
        self.assertEqual(cfg["date_from"], "01/10/2026")
        self.assertEqual(cfg["date_to"], "31/10/2026")
        self.assertNotIn("RuntimeOnlySecret!", json.dumps(cfg))

        copied: list[str] = []
        with tempfile.TemporaryDirectory() as tmp:
            cfg_env = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "steps": [
                    {"step": 1, "task_section": "1. Login & Auth", "action": "type_text", "text": "{{username}}", "window": "", "enabled": True},
                    {"step": 2, "task_section": "1. Login & Auth", "action": "type_text", "text": "{{password}}", "secret": True, "window": "", "enabled": True},
                ],
            }
            with mock.patch.dict(os.environ, {"ERP_USERNAME": "demo_user", "ERP_PASSWORD": "EnvSecretValue"}), \
                 mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: copied.append(s)), \
                 mock.patch.object(g.pyautogui, "hotkey"):
                gui.run_guarded(cfg_env, credentials=None)

        self.assertEqual(copied, ["demo_user", "EnvSecretValue"])
        self.assertFalse(any("EnvSecretValue" in line for line in gui.logs))


class TestCompanyTitleMatching(unittest.TestCase):
    def test_matches_company_window_title(self):
        erp_title = "192.0.2.10 - ExampleCorp - ERP Desktop App [26 - Company F Packaging Ltd]  [Oct-2026] [Version  - 2.4.9]"
        with mock.patch.object(g.user32, "GetForegroundWindow", return_value=5555), \
             mock.patch.object(g.user32, "IsWindowVisible", return_value=1), \
             mock.patch.object(g, "get_window_title", return_value=erp_title):
            self.assertEqual(g.find_matching_window("26 - Company F Packaging Ltd"), (5555, erp_title))
            self.assertEqual(g.find_matching_window("26 - Company F Pack"), (5555, erp_title))


class TestLoginEntryAndSingleConfig(unittest.TestCase):
    def test_grabber_config_login_entry_and_no_non_erp_steps(self):
        cfg_path = os.path.join(BASE_DIR, "config.example.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            raw_txt = f.read()
        cfg = json.loads(raw_txt)

        self.assertNotIn("source_recording", cfg)
        steps = cfg["steps"]
        self.assertEqual([s.get("step") for s in steps], list(range(1, len(steps) + 1)))
        steps_by_no = {s.get("step"): s for s in steps}
        enabled_steps = [s for s in steps if s.get("enabled", True)]
        self.assertGreaterEqual(len(enabled_steps), 7)

        # Stray PowerShell click (#1) and trailing menu noise (#54-#60) must be disabled; #53 cleanly closes dialog
        self.assertFalse(steps_by_no[1].get("enabled", True))
        self.assertTrue(steps_by_no[53].get("enabled", False))
        for trailing_no in range(54, 61):
            self.assertFalse(steps_by_no[trailing_no].get("enabled", True))

        # First 3 enabled steps open Files -> LogIn on initial ERP Desktop App window
        s_files, s_down, s_enter = enabled_steps[0], enabled_steps[1], enabled_steps[2]
        self.assertEqual(s_files["window"], "ERP Desktop App")
        self.assertEqual(s_down["window"], "ERP Desktop App")
        self.assertEqual(s_enter["window"], "ERP Desktop App")
        for s in (s_files, s_down, s_enter):
            self.assertTrue(s.get("skip_if_logged_in"))
            self.assertEqual(s.get("skip_if_window_exists"), "Logon Information")
        self.assertEqual(s_enter.get("expect_title_contains"), "Logon Information")
        self.assertEqual(s_enter.get("fallback_hotkey"), ["ctrl", "l"])

        # Credentials come from GUI/env tokens, never raw keycodes or plaintext passwords
        self.assertEqual(steps_by_no[6]["text"], "{{username}}")
        self.assertTrue(steps_by_no[6].get("clear_first"))
        self.assertEqual(steps_by_no[8]["text"], "{{password}}")
        self.assertTrue(steps_by_no[8].get("secret"))
        self.assertTrue(steps_by_no[8].get("clear_first"))
        self.assertNotIn("SampleForbiddenPassword!", raw_txt)

        # Zero enabled non-ERP windows, zero raw <...> numpad keys, target_image stays empty, local screenshots omitted
        for s in enabled_steps:
            self.assertFalse(
                g.is_non_erp_window(str(s.get("window") or "")),
                f"Enabled step {s.get('step')} targets non-ERP window: {s.get('window')}",
            )
            if s.get("action") == "key":
                self.assertFalse(str(s.get("key") or "").startswith("<"))
            self.assertEqual(str(s.get("target_image") or ""), "")

        self.assertFalse(any(s.get("screen_capture") for s in steps))

        # Active save_export_file step uses dynamic {{export_filename}} resolving to CompF example file
        active_exports = [
            s.get("expected_filename")
            for s in enabled_steps
            if s.get("action") == "save_export_file"
        ]
        self.assertEqual(active_exports, ["{{export_filename}}"])
        self.assertEqual(
            g.resolve_step_text(active_exports[0], g.compute_export_context(cfg.get("export_filename", ""))),
            "Cash Flow - Sub-Business Wise_CompF.xls",
        )

    def test_set_company_uses_keyboard_selection_and_verifies_title(self):
        cfg_path = os.path.join(BASE_DIR, "config.example.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        steps_by_no = {s.get("step"): s for s in cfg["steps"]}

        # Old brittle list-item coordinate click (990, 683) must not exist anywhere in config
        self.assertFalse(any(s.get("x") == 990 and s.get("y") == 683 for s in cfg["steps"]))

        # Steps 29-32: open dropdown -> keyboard type {{company_name}} -> enter -> click Set Company + verify {{company_title}}
        s_open, s_type, s_enter, s_apply = steps_by_no[29], steps_by_no[30], steps_by_no[31], steps_by_no[32]
        self.assertEqual((s_open["action"], s_open["x"], s_open["y"]), ("click", 922, 537))
        self.assertEqual(s_type["action"], "type_text")
        self.assertEqual(s_type["text"], "{{company_name}}")
        self.assertEqual(s_type.get("input_mode"), "keyboard")
        self.assertEqual(s_enter["action"], "key")
        self.assertEqual(s_enter["key"], "enter")
        self.assertEqual((s_apply["action"], s_apply["x"], s_apply["y"]), ("click", 950, 602))
        self.assertEqual(s_apply.get("expect_title_contains"), "{{company_title}}")
        for s in (s_open, s_type, s_enter, s_apply):
            self.assertEqual(str(s.get("target_image") or ""), "")

        # validate_config rejects invalid input_mode
        bad_errs = g.validate_config({
            "output_folder": r".\exports",
            "steps": [{"step": 1, "action": "type_text", "text": "x", "input_mode": "voice", "enabled": True}],
        })
        self.assertTrue(any("input_mode" in e for e in bad_errs))

        # run_guarded uses pyautogui.write (not pyperclip) for input_mode='keyboard'
        gui = make_headless_gui()
        with tempfile.TemporaryDirectory() as tmp:
            run_cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "steps": [
                    {
                        "step": 32,
                        "task_section": "3. Company & Nav",
                        "action": "type_text",
                        "text": "Company F Packaging Ltd",
                        "input_mode": "keyboard",
                        "type_interval": 0.04,
                        "window": "",
                        "enabled": True,
                    }
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "write") as mock_write, \
                 mock.patch.object(g.pyperclip, "copy") as mock_copy:
                gui.run_guarded(run_cfg)

        mock_write.assert_called_once_with("Company F Packaging Ltd", interval=0.04)
        mock_copy.assert_not_called()

    def test_set_period_config_uses_dynamic_dropdown_selection_and_tag(self):
        cfg_path = os.path.join(BASE_DIR, "config.example.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        steps_by_no = {s.get("step"): s for s in cfg["steps"]}

        # Old brittle Year/Month dropdown row clicks must not exist anywhere in config
        self.assertFalse(any(s.get("x") == 902 and s.get("y") == 713 for s in cfg["steps"]))
        self.assertFalse(any(s.get("x") == 894 and s.get("y") == 691 for s in cfg["steps"]))

        # Steps 17-20: select_dropdown_option for Year & Month -> Set Period -> Close & verify [{{period_tag}}]
        s_year, s_month, s_apply, s_close = steps_by_no[17], steps_by_no[18], steps_by_no[19], steps_by_no[20]
        self.assertEqual(s_year["action"], "select_dropdown_option")
        self.assertEqual(s_year.get("dropdown_kind"), "year")
        self.assertEqual(s_year["text"], "{{period_fy_year_option}}")
        self.assertEqual((s_year["x"], s_year["y"]), (902, 541))

        self.assertEqual(s_month["action"], "select_dropdown_option")
        self.assertEqual(s_month.get("dropdown_kind"), "month")
        self.assertEqual(s_month["text"], "{{period_month_option}}")
        self.assertEqual((s_month["x"], s_month["y"]), (996, 577))

        self.assertEqual((s_apply["action"], s_apply["x"], s_apply["y"]), ("click", 1085, 525))
        self.assertEqual((s_close["action"], s_close["x"], s_close["y"]), ("click", 1106, 571))
        self.assertEqual(s_close.get("expect_title_contains"), "[{{period_tag}}]")

        set_period_steps = [s for s in cfg["steps"] if s.get("task_section") == "2. Set Period"]
        self.assertFalse(any(s.get("action") == "type_text" for s in set_period_steps))

        for s_no in range(17, 21):
            self.assertEqual(str(steps_by_no[s_no].get("target_image") or ""), "")

        # No step may hardcode a static [Oct-2026] or [Nov-2026] expectation
        for s in cfg["steps"]:
            exp = str(s.get("expect_title_contains") or "")
            self.assertNotIn("[Oct-2026]", exp)
            self.assertNotIn("[Nov-2026]", exp)

    def test_dropdown_option_matching_distinguishes_jul_2026_vs_jul_2016(self):
        self.assertFalse(g.dropdown_option_matches("Jul 1 2016", "Jul 1 2026"))
        self.assertFalse(g.dropdown_option_matches("Jul 1 2016", "Jul-2026"))
        self.assertFalse(g.dropdown_option_matches("Jul 1 2026", "Jul-2016"))
        self.assertFalse(g.dropdown_option_matches("Set Period", "Jul 1 2026"))

        self.assertTrue(g.dropdown_option_matches("Jul 1 2026", "Jul 1 2026"))
        self.assertTrue(g.dropdown_option_matches("Jul 1 2026", "Jul-2026"))
        self.assertTrue(g.dropdown_option_matches("Jul 1 2016", "Jul-2016"))
        self.assertTrue(g.dropdown_option_matches("Oct 1 2026", "[Oct-2026]"))

        self.assertEqual(g.compute_dropdown_period_delta("Jul 1 2026", "Jul 1 2016", "year"), -10)
        self.assertEqual(g.compute_dropdown_period_delta("Jul 1 2016", "Jul 1 2026", "year"), 10)
        self.assertEqual(g.compute_dropdown_period_delta("Jul 1 2026", "Nov 1 2026", "month"), 4)

    def test_select_dropdown_option_live_arrow_navigation_jul_2026_vs_jul_2016(self):
        gui = make_headless_gui()
        options = [f"Jul 1 {yr}" for yr in range(2016, 2027)]

        def _run_nav(start_idx: int, target_opt: str, avail: list[str]) -> tuple[str, list[str], int]:
            state = {"idx": start_idx}
            pressed: list[str] = []

            def _fake_press(k):
                pressed.append(k)
                if k == "down":
                    state["idx"] = min(len(avail) - 1, state["idx"] + 1)
                elif k == "up":
                    state["idx"] = max(0, state["idx"] - 1)

            with mock.patch.object(g, "find_dropdown_control_hwnds", return_value=[]), \
                 mock.patch.object(g, "read_dropdown_control_text", side_effect=lambda *_a, **_k: avail[state["idx"]]), \
                 mock.patch.object(g.pyautogui, "click"), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_fake_press), \
                 mock.patch.object(g.pyautogui, "write") as mock_write:
                chosen = gui.select_dropdown_option(
                    target_opt,
                    hwnd=111,
                    click_xy=(902, 541),
                    dropdown_kind="year",
                    max_steps=30,
                    section="2. Set Period",
                    step_no=17,
                )
            mock_write.assert_not_called()
            return chosen, pressed, state["idx"]

        # Selecting Jul 1 2026 from middle (Jul 1 2021) steps down to index 10 and never hits Jul 1 2016
        chosen_2026, pressed_2026, idx_2026 = _run_nav(5, "Jul 1 2026", options)
        self.assertEqual(chosen_2026, "Jul 1 2026")
        self.assertEqual(idx_2026, 10)
        self.assertIn("down", pressed_2026)
        self.assertEqual(pressed_2026[-1], "enter")

        # Selecting Jul 1 2016 from Jul 1 2026 steps up cleanly to index 0
        chosen_2016, pressed_2016, idx_2016 = _run_nav(10, "Jul 1 2016", options)
        self.assertEqual(chosen_2016, "Jul 1 2016")
        self.assertEqual(idx_2016, 0)
        self.assertEqual(pressed_2016.count("up"), 10)
        self.assertEqual(pressed_2016[-1], "enter")

        # Missing target option raises RuntimeError rather than accepting wrong year
        with self.assertRaises(RuntimeError):
            _run_nav(0, "Jul 1 2026", options[:-1])

    def test_select_dropdown_option_deferred_commit_and_positional_month_year(self):
        gui = make_headless_gui()

        # 1. Deferred-commit SSDBCombo with a missing year gap (2024 skipped) self-corrects post-Enter
        gap_options = ["Jul 1 2020", "Jul 1 2021", "Jul 1 2022", "Jul 1 2023", "Jul 1 2025", "Jul 1 2026"]
        st = {"committed": 5, "pending": 5}

        def _gap_press(k):
            if k == "up":
                st["pending"] = max(0, st["pending"] - 1)
            elif k == "down":
                st["pending"] = min(len(gap_options) - 1, st["pending"] + 1)
            elif k == "enter":
                st["committed"] = st["pending"]

        with mock.patch.object(g, "find_dropdown_control_hwnds", return_value=[]), \
             mock.patch.object(g, "read_dropdown_control_text", side_effect=lambda *_a, **_k: gap_options[st["committed"]]), \
             mock.patch.object(g.pyautogui, "click"), \
             mock.patch.object(g.pyautogui, "press", side_effect=_gap_press):
            res = gui.select_dropdown_option(
                "Jul 1 2023", hwnd=111, click_xy=(902, 541), dropdown_kind="year", max_steps=30
            )
        self.assertEqual(res, "Jul 1 2023")
        self.assertEqual(gap_options[st["committed"]], "Jul 1 2023")

        # 2. Tier 3 positional Month fallback when dropdown text is blank while open
        for target_month, exp_downs in (("Oct 1 2026", 3), ("Jul 1 2025", 0), ("Feb 1 2024", 7)):
            keys: list[str] = []
            with mock.patch.object(g, "find_dropdown_control_hwnds", return_value=[]), \
                 mock.patch.object(g, "read_dropdown_control_text", return_value=""), \
                 mock.patch.object(g.pyautogui, "click"), \
                 mock.patch.object(g.pyautogui, "press", side_effect=lambda k, _keys=keys: _keys.append(k)):
                out = gui.select_dropdown_option(
                    target_month, hwnd=111, click_xy=(996, 577), dropdown_kind="month", max_steps=20
                )
            self.assertEqual(out, target_month)
            self.assertEqual(keys.count("up"), 12)
            # 1 probe down + exp_downs positioned downs
            self.assertEqual(keys.count("down"), 1 + exp_downs)
            self.assertEqual(keys[-1], "enter")

        # 3. Tier 3 positional Year fallback (latest_fy_year=2026): Jul 1 2026 stays at bottom (0 ups), Jul 1 2016 steps 10 ups
        for target_fy, exp_ups in (("Jul 1 2026", 0), ("Jul 1 2016", 10)):
            ykeys: list[str] = []
            with mock.patch.object(g, "find_dropdown_control_hwnds", return_value=[]), \
                 mock.patch.object(g, "read_dropdown_control_text", return_value=""), \
                 mock.patch.object(g.pyautogui, "click"), \
                 mock.patch.object(g.pyautogui, "press", side_effect=lambda k, _keys=ykeys: _keys.append(k)):
                out_y = gui.select_dropdown_option(
                    target_fy,
                    hwnd=111,
                    click_xy=(902, 541),
                    dropdown_kind="year",
                    max_steps=30,
                    latest_fy_year=2026,
                )
            self.assertEqual(out_y, target_fy)
            self.assertEqual(ykeys.count("up"), exp_ups)
            self.assertEqual(ykeys[-1], "enter")

    def test_run_guarded_set_period_select_dropdown_option_and_dynamic_title_tag(self):
        erp_running = {
            "running": True,
            "logged_in": True,
            "period_set": False,
            "not_responding": False,
            "title": "192.0.2.10 - ExampleCorp - ERP Desktop App [01 - ExampleCorp]  [Nov-2026]",
            "hwnd": 111,
        }
        for yr, mo, exp_fy, exp_mo, exp_title_tag in (
            (2026, 7, "Jul 1 2026", "Jul 1 2026", "[Jul-2026]"),
            (2016, 7, "Jul 1 2016", "Jul 1 2016", "[Jul-2016]"),
        ):
            gui = make_headless_gui()
            selected_calls: list[tuple[str, str]] = []
            waited_titles: list[str] = []

            def _fake_select(target_text, dropdown_kind="", **_kw):
                selected_calls.append((dropdown_kind, target_text))
                return target_text

            with tempfile.TemporaryDirectory() as tmp:
                cfg = {
                    "output_folder": tmp,
                    "auto_skip_login_and_period": True,
                    "scale_click_xy": False,
                    "period_year": yr,
                    "period_month": mo,
                    "steps": [
                        {
                            "step": 17,
                            "task_section": "2. Set Period",
                            "action": "select_dropdown_option",
                            "dropdown_kind": "year",
                            "text": "{{period_fy_year_option}}",
                            "x": 902,
                            "y": 541,
                            "window": "ERP Desktop App",
                            "skip_if_period_set": True,
                            "enabled": True,
                        },
                        {
                            "step": 18,
                            "task_section": "2. Set Period",
                            "action": "select_dropdown_option",
                            "dropdown_kind": "month",
                            "text": "{{period_month_option}}",
                            "x": 996,
                            "y": 577,
                            "window": "ERP Desktop App",
                            "skip_if_period_set": True,
                            "enabled": True,
                        },
                        {
                            "step": 20,
                            "task_section": "2. Set Period",
                            "action": "click",
                            "button": "left",
                            "x": 1106,
                            "y": 571,
                            "window": "ERP Desktop App",
                            "expect_title_contains": "[{{period_tag}}]",
                            "skip_if_period_set": True,
                            "enabled": True,
                        },
                    ],
                }
                with mock.patch.object(g, "detect_erp_state", return_value=erp_running), \
                     mock.patch.object(g, "maximize_window", return_value=True), \
                     mock.patch.object(g, "bring_window_to_front", return_value=True), \
                     mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: waited_titles.append(exp) or (111, erp_running["title"])), \
                     mock.patch.object(gui, "select_dropdown_option", side_effect=_fake_select), \
                     mock.patch.object(g.messagebox, "showinfo"), \
                     mock.patch.object(g.pyautogui, "click"), \
                     mock.patch.object(g.pyautogui, "write") as mock_write:
                    gui.run_guarded(cfg)

            mock_write.assert_not_called()
            self.assertEqual(selected_calls, [("year", exp_fy), ("month", exp_mo)])
            self.assertIn(exp_title_tag, waited_titles)

    def test_resolve_click_coords_ignores_clamped_edge_ratios(self):
        with mock.patch.object(g, "get_window_rect", return_value=(100, 100, 1300, 900)):
            # Clamped 1.0 edge ratio must fall back to recorded physical (x, y)
            self.assertEqual(
                g.resolve_click_coords({"x": 963, "y": 485, "rel_x": 1.0, "rel_y": 0.7316}, 123, scale_click_xy=True),
                (963, 485),
            )
            # Valid interior ratio scales when scale_click_xy=True
            self.assertEqual(
                g.resolve_click_coords({"x": 963, "y": 485, "rel_x": 0.5, "rel_y": 0.5}, 123, scale_click_xy=True),
                (700, 500),
            )
            # scale_click_xy=False always returns recorded (x, y)
            self.assertEqual(
                g.resolve_click_coords({"x": 963, "y": 485, "rel_x": 0.5, "rel_y": 0.5}, 123, scale_click_xy=False),
                (963, 485),
            )

    def test_run_guarded_triggers_login_and_uses_ctrl_l_fallback(self):
        gui = make_headless_gui()
        hotkeys: list[tuple[str, ...]] = []
        copied: list[str] = []

        with tempfile.TemporaryDirectory() as tmp:
            cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": True,
                "steps": [
                    {
                        "step": 2,
                        "task_section": "1. Login & Auth",
                        "action": "click",
                        "x": 76,
                        "y": 73,
                        "window": "ERP Desktop App",
                        "expect_title_contains": "Logon Information",
                        "fallback_hotkey": ["ctrl", "l"],
                        "timeout_seconds": 0.25,
                        "skip_if_logged_in": True,
                        "skip_if_window_exists": "Logon Information",
                        "enabled": True,
                    },
                    {
                        "step": 4,
                        "task_section": "1. Login & Auth",
                        "action": "type_text",
                        "text": "{{username}}",
                        "clear_first": True,
                        "window": "Logon Information",
                        "timeout_seconds": 1.0,
                        "skip_if_logged_in": True,
                        "enabled": True,
                    },
                    {
                        "step": 7,
                        "task_section": "1. Login & Auth",
                        "action": "type_text",
                        "text": "{{password}}",
                        "secret": True,
                        "clear_first": True,
                        "window": "Logon Information",
                        "timeout_seconds": 1.0,
                        "skip_if_logged_in": True,
                        "enabled": True,
                    },
                ],
            }

            unlogged_state = {
                "running": True,
                "logged_in": False,
                "period_set": False,
                "not_responding": False,
                "title": "192.0.2.10 - ExampleCorp - ERP Desktop App [Nov-2026] [Version  - 2.4.9]",
                "hwnd": 111,
            }

            def _fake_find(exp, ignore_hwnd=None):
                # Before Ctrl+L fallback, Logon Information does not exist; after Ctrl+L, it does.
                if "logon information" in exp.lower():
                    return (222, "Logon Information") if ("ctrl", "l") in hotkeys else None
                return (111, unlogged_state["title"])

            with mock.patch.object(g, "detect_erp_state", return_value=unlogged_state), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(g, "is_window_responding", return_value=True), \
                 mock.patch.object(g, "find_matching_window", side_effect=_fake_find), \
                 mock.patch.object(g, "resolve_click_coords", return_value=(76, 73)), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "click"), \
                 mock.patch.object(g.pyautogui, "hotkey", side_effect=lambda *args: hotkeys.append(tuple(args))), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: copied.append(s)):
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "SecretPass"})

        self.assertIn(("ctrl", "l"), hotkeys)
        self.assertGreaterEqual(hotkeys.count(("ctrl", "a")), 2)
        self.assertEqual(copied, ["demo_user", "SecretPass"])
        self.assertFalse(any("SecretPass" in line for line in gui.logs))

    def test_skip_if_window_exists_and_hotkey_action(self):
        gui = make_headless_gui()
        hotkeys: list[tuple[str, ...]] = []

        self.assertEqual(
            g.validate_config({
                "output_folder": r".\exports",
                "steps": [{"step": 1, "action": "hotkey", "keys": ["ctrl", "l"], "enabled": True}],
            }),
            [],
        )
        self.assertTrue(
            any(
                "hotkey" in e
                for e in g.validate_config({
                    "output_folder": r".\exports",
                    "steps": [{"step": 1, "action": "hotkey", "keys": [], "enabled": True}],
                })
            )
        )

        with tempfile.TemporaryDirectory() as tmp:
            cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "steps": [
                    {
                        "step": 1,
                        "task_section": "1. Login & Auth",
                        "action": "click",
                        "x": 61,
                        "y": 52,
                        "window": "ERP Desktop App",
                        "skip_if_window_exists": "Logon Information",
                        "enabled": True,
                    },
                    {
                        "step": 2,
                        "task_section": "1. Login & Auth",
                        "action": "hotkey",
                        "keys": ["ctrl", "l"],
                        "window": "",
                        "enabled": True,
                    },
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=(222, "Logon Information")), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "click") as mock_click, \
                 mock.patch.object(g.pyautogui, "hotkey", side_effect=lambda *args: hotkeys.append(tuple(args))):
                gui.run_guarded(cfg)

        mock_click.assert_not_called()
        self.assertEqual(hotkeys, [("ctrl", "l")])

    def test_is_non_erp_window(self):
        self.assertTrue(g.is_non_erp_window("Windows PowerShell 5.1"))
        self.assertTrue(g.is_non_erp_window("Program Manager"))
        self.assertTrue(g.is_non_erp_window("Windows Default Lock Screen"))
        self.assertTrue(g.is_non_erp_window("Company, Business, Sub-Business List.xlsx - Excel"))
        self.assertFalse(g.is_non_erp_window("192.0.2.10 - ExampleCorp - ERP Desktop App [Nov-2026]"))
        self.assertFalse(g.is_non_erp_window("Logon Information"))

    def test_default_config_resolves_example_and_prefers_local_config(self):
        example_cfg = os.path.normpath(os.path.join(BASE_DIR, "config.example.json"))
        self.assertTrue(os.path.isfile(example_cfg))
        with tempfile.TemporaryDirectory() as tmp:
            with open(os.path.join(tmp, "config.example.json"), "w", encoding="utf-8") as f:
                json.dump({"output_folder": "./exports"}, f)
            self.assertEqual(
                os.path.normpath(g.resolve_config_path(base_dir=tmp)),
                os.path.normpath(os.path.join(tmp, "config.example.json")),
            )
            with open(os.path.join(tmp, "grabber_config.json"), "w", encoding="utf-8") as f:
                json.dump({"output_folder": "./local_exports"}, f)
            self.assertEqual(
                os.path.normpath(g.resolve_config_path(base_dir=tmp)),
                os.path.normpath(os.path.join(tmp, "grabber_config.json")),
            )


class TestGrabberConfigFile(unittest.TestCase):
    def test_grabber_config_is_valid_and_matches_sop_manifest(self):
        cfg_path = os.path.join(BASE_DIR, "config.example.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            raw_txt = f.read()
        cfg = json.loads(raw_txt)

        self.assertEqual(g.validate_config(cfg), [])
        self.assertNotIn("source_recording", cfg)
        self.assertNotIn("run_cleanup_after", cfg)
        self.assertNotIn("cleanup_bat", cfg)
        self.assertNotIn("cleanup_timeout_seconds", cfg)
        self.assertNotIn("CleanDuplicates", raw_txt)
        self.assertEqual(cfg.get("app_path"), g.DEFAULT_APP_PATH)
        self.assertIsInstance(cfg.get("launch_if_missing"), bool)
        self.assertIsInstance(cfg.get("run_batch_mode"), bool)
        self.assertEqual(cfg.get("export_filename"), "Cash Flow - Sub-Business Wise_CompF.xls")
        self.assertTrue(cfg.get("auto_confirm_overwrite"))
        self.assertFalse(cfg.get("scale_click_xy"))
        self.assertTrue(str(cfg.get("company_name") or "").strip())
        self.assertTrue(str(cfg.get("company_code") or "").strip())
        expected_co_title = g.compute_company_context(cfg["company_name"], cfg["company_code"])["company_title"]
        self.assertEqual(cfg.get("company_title"), expected_co_title)
        self.assertEqual(cfg.get("period_year"), 2026)
        self.assertEqual(cfg.get("period_month"), 11)
        self.assertEqual(cfg.get("period_label"), "Nov 2026")
        self.assertEqual(cfg.get("period_tag"), "Nov-2026")
        self.assertEqual(cfg.get("period_title_tag"), "[Nov-2026]")
        self.assertEqual(cfg.get("period_fy_year_option"), "Jul 1 2026")
        self.assertEqual(cfg.get("period_month_option"), "Nov 1 2026")
        self.assertEqual(cfg.get("date_from"), "01/11/2026")
        self.assertEqual(cfg.get("date_to"), "30/11/2026")
        self.assertEqual(cfg.get("sop_expected_exports"), SOP_EXPORTS)
        self.assertEqual(len(cfg["sop_expected_exports"]), 9)
        self.assertNotIn("SampleForbiddenPassword!", raw_txt)

        # Config is equally valid when run_batch_mode=True and batch_jobs covers all 9 SOP files
        batch_cfg_copy = dict(cfg)
        batch_cfg_copy["run_batch_mode"] = True
        batch_cfg_copy["batch_jobs"] = [dict(j, enabled=True) for j in (cfg.get("batch_jobs") or [])]
        self.assertEqual(g.validate_config(batch_cfg_copy), [])

        templates = cfg.get("report_templates") or {}
        self.assertTrue({"set_company", "sub_business_wise", "by_business", "group_cash_flow"}.issubset(templates.keys()))
        for tpl_steps in templates.values():
            for ts in tpl_steps:
                self.assertEqual(str(ts.get("target_image") or ""), "")
                for fld in ("window", "text", "expect_title_contains"):
                    val = str(ts.get(fld) or "")
                    self.assertNotIn("Company F Packaging Ltd", val)
                    self.assertNotIn("Company A Holdings Ltd", val)

        jobs = cfg.get("batch_jobs") or []
        self.assertEqual([j.get("target_filename") or j.get("export_filename") for j in jobs], SOP_EXPORTS)
        self.assertTrue(all(isinstance(j.get("enabled", True), bool) for j in jobs))
        self.assertTrue(any(j.get("enabled", True) for j in jobs))

        windows = [str(s.get("window") or "") for s in cfg["steps"]]
        self.assertNotIn("Windows Default Lock Screen", windows)
        for s in cfg["steps"]:
            for fld in ("window", "text", "expect_title_contains"):
                val = str(s.get(fld) or "")
                self.assertNotIn("Company F Packaging Ltd", val)
                self.assertNotIn("Company A Holdings Ltd", val)
                self.assertNotIn("August-2026 To August-2026", val)

    def test_step_50_preview_window_matching_and_config(self):
        cfg_path = os.path.join(BASE_DIR, "config.example.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        steps_by_no = {s.get("step"): s for s in cfg["steps"]}

        s50 = steps_by_no[50]
        s52 = steps_by_no[52]
        self.assertEqual(s50["window"], "[Preview ]|[Preview]|Profit & Loss Accounts")
        self.assertEqual(s52["window"], "[Preview ]|[Preview]|Profit & Loss Accounts")
        self.assertEqual(str(s50.get("target_image") or ""), "")
        self.assertEqual(str(s52.get("target_image") or ""), "")

        preview_sp = "192.0.2.10 - ExampleCorp - ERP Desktop App [26 - Company F Packaging Ltd]  [Nov-2026] [Version  - 2.4.9] - [Preview ]"
        preview_compact = "192.0.2.10 - ExampleCorp - ERP Desktop App [05 - Company E Mobility Ltd]  [Oct-2026] [Version  - 2.4.9] - [Preview]"
        preview_pnl = "Profit & Loss Accounts"
        main_no_preview = "192.0.2.10 - ExampleCorp - ERP Desktop App [26 - Company F Packaging Ltd]  [Nov-2026] [Version  - 2.4.9]"

        pat = s50["window"]
        self.assertTrue(g.window_title_matches(preview_sp, pat))
        self.assertTrue(g.window_title_matches(preview_compact, pat))
        self.assertTrue(g.window_title_matches(preview_pnl, pat))
        self.assertFalse(g.window_title_matches(main_no_preview, pat))

        # find_matching_window resolves [Preview ] without waiting/timing out on 'Profit & Loss Accounts'
        with mock.patch.object(g.user32, "GetForegroundWindow", return_value=7777), \
             mock.patch.object(g.user32, "IsWindowVisible", return_value=1), \
             mock.patch.object(g, "get_window_title", return_value=preview_sp):
            self.assertEqual(g.find_matching_window(pat), (7777, preview_sp))

        # End-to-end Step 50 execution in run_guarded against live '- [Preview ]' window
        gui = make_headless_gui(strict_win=True)
        clicks: list[tuple[int, int]] = []
        with tempfile.TemporaryDirectory() as tmp:
            run_cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "scale_click_xy": False,
                "steps": [
                    {
                        "step": 50,
                        "task_section": "4. Report & Preview",
                        "action": "click",
                        "button": "left",
                        "x": 174,
                        "y": 76,
                        "window": s50["window"],
                        "timeout_seconds": 2.0,
                        "enabled": True,
                    }
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value={"running": True, "logged_in": True, "period_set": True, "not_responding": False, "title": preview_sp, "hwnd": 7777}), \
                 mock.patch.object(g, "maximize_window", return_value=True), \
                 mock.patch.object(g, "bring_window_to_front", return_value=True), \
                 mock.patch.object(g, "is_window_responding", return_value=True), \
                 mock.patch.object(g.user32, "GetForegroundWindow", return_value=7777), \
                 mock.patch.object(g.user32, "IsWindowVisible", return_value=1), \
                 mock.patch.object(g, "get_window_title", return_value=preview_sp), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "click", side_effect=lambda x, y, **_k: clicks.append((x, y))):
                gui.run_guarded(run_cfg)

        self.assertEqual(clicks, [(174, 76)])

    def test_dynamic_company_and_period_range_tokens(self):
        self.assertEqual(
            g.compute_company_context("Company E Mobility Ltd", "30"),
            {"company_name": "Company E Mobility Ltd", "company_code": "30", "company_title": "30 - Company E Mobility Ltd"},
        )
        self.assertEqual(
            g.compute_company_context("Company B Chemicals Ltd", ""),
            {"company_name": "Company B Chemicals Ltd", "company_code": "", "company_title": "Company B Chemicals Ltd"},
        )
        self.assertEqual(
            g.compute_company_context("", ""),
            {"company_name": "", "company_code": "", "company_title": "ERP Desktop App"},
        )
        self.assertEqual(g.compute_period_context(2026, 8)["period_range_label"], "August-2026 To August-2026")
        self.assertEqual(g.compute_period_context(2026, 10)["period_range_label"], "October-2026 To October-2026")

        # Regex Step 9 pattern matches any company code & name dynamically
        login_pat = r"regex:ERP Desktop App.*\[\s*\d+\s*-\s*[^\]]+\]"
        self.assertTrue(g.window_title_matches("192.0.2.10 - ExampleCorp - ERP Desktop App [01 - Company A Holdings Ltd]", login_pat))
        self.assertTrue(g.window_title_matches("192.0.2.10 - ExampleCorp - ERP Desktop App [30 - Company E Mobility Ltd]", login_pat))
        self.assertFalse(g.window_title_matches("192.0.2.10 - ExampleCorp - ERP Desktop App [Nov-2026]", login_pat))

        # Dynamic company + period tokens resolve at runtime across distinct companies and periods
        for comp_name, comp_code, yr, mo, exp_vals in (
            (
                "Company E Mobility Ltd",
                "30",
                2026,
                8,
                ["Company E Mobility Ltd", "30 - Company E Mobility Ltd", "Aug-2026", "August-2026 To August-2026", "01/08/2026", "31/08/2026"],
            ),
            (
                "Company B Chemicals Ltd",
                "05",
                2025,
                7,
                ["Company B Chemicals Ltd", "05 - Company B Chemicals Ltd", "Jul-2025", "July-2025 To July-2025", "01/07/2025", "31/07/2025"],
            ),
        ):
            gui = make_headless_gui()
            typed: list[str] = []
            waits: list[str] = []
            with tempfile.TemporaryDirectory() as tmp:
                run_cfg = {
                    "output_folder": tmp,
                    "auto_skip_login_and_period": False,
                    "company_name": comp_name,
                    "company_code": comp_code,
                    "period_year": yr,
                    "period_month": mo,
                    "steps": [
                        {
                            "step": 30,
                            "task_section": "3. Company & Nav",
                            "action": "type_text",
                            "text": "{{company_name}}",
                            "input_mode": "keyboard",
                            "type_interval": 0.01,
                            "window": "",
                            "expect_title_contains": "{{company_title}}",
                            "enabled": True,
                        },
                        {
                            "step": 47,
                            "task_section": "4. Report & Preview",
                            "action": "type_text",
                            "text": "{{period_tag}}|{{period_range_label}}|{{date_from}}|{{date_to}}",
                            "window": "",
                            "enabled": True,
                        },
                    ],
                }
                with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                     mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                     mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: waits.append(exp) or (111, exp)), \
                     mock.patch.object(g.messagebox, "showinfo"), \
                     mock.patch.object(g.pyautogui, "write", side_effect=lambda s, **_k: typed.append(s)), \
                     mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: typed.append(s)), \
                     mock.patch.object(g.pyautogui, "hotkey"):
                    gui.run_guarded(run_cfg)

            self.assertEqual(typed[0], exp_vals[0])
            self.assertIn(exp_vals[1], waits)
            self.assertEqual(typed[1], "|".join(exp_vals[2:]))


class TestBatchExecution(unittest.TestCase):
    def _make_batch_cfg(self, tmp_dir: str) -> dict:
        return {
            "output_folder": tmp_dir,
            "run_batch_mode": True,
            "auto_skip_login_and_period": False,
            "scale_click_xy": False,
            "period_year": 2026,
            "period_month": 8,
            "steps": [
                {
                    "step": 8,
                    "task_section": "1. Login & Auth",
                    "action": "type_text",
                    "text": "{{username}}",
                    "window": "",
                    "enabled": True,
                },
                {
                    "step": 20,
                    "task_section": "2. Set Period",
                    "action": "key",
                    "key": "enter",
                    "window": "",
                    "expect_title_contains": "[{{period_tag}}]",
                    "enabled": True,
                },
            ],
            "report_templates": {
                "set_company": [
                    {
                        "task_section": "3. Company & Nav",
                        "action": "type_text",
                        "text": "{{company_name}}",
                        "input_mode": "keyboard",
                        "type_interval": 0.01,
                        "window": "",
                        "expect_title_contains": "{{company_title}}",
                        "enabled": True,
                    }
                ],
                "by_business": [
                    {
                        "task_section": "4. Report & Preview",
                        "action": "type_text",
                        "text": "BY_BIZ|{{company_code}}|{{period_tag}}|{{date_from}}|{{date_to}}",
                        "window": "",
                        "enabled": True,
                    },
                    {
                        "task_section": "5. Export & Save File",
                        "action": "save_export_file",
                        "text": "{{export_stem}}",
                        "expected_filename": "{{export_filename}}",
                        "expected_ext": ".xls",
                        "verify_export": True,
                        "window": "",
                        "timeout_seconds": 2.0,
                        "enabled": True,
                    },
                ],
                "sub_business_wise": [
                    {
                        "task_section": "4. Report & Preview",
                        "action": "type_text",
                        "text": "SUB_BIZ|{{company_code}}|{{period_tag}}|{{date_from}}|{{date_to}}",
                        "window": "",
                        "enabled": True,
                    },
                    {
                        "task_section": "5. Export & Save File",
                        "action": "save_export_file",
                        "text": "{{export_stem}}",
                        "expected_filename": "{{export_filename}}",
                        "expected_ext": ".xls",
                        "verify_export": True,
                        "window": "",
                        "timeout_seconds": 2.0,
                        "enabled": True,
                    },
                ],
            },
            "batch_jobs": [
                {
                    "id": "job_comp_b",
                    "company_code": "05",
                    "company_name": "Company B Chemicals Ltd",
                    "report_type": "by_business",
                    "export_filename": "CompB by Business.xls",
                    "enabled": True,
                },
                {
                    "id": "job_comp_a_1",
                    "company_code": "01",
                    "company_name": "Company A Holdings Ltd",
                    "report_type": "by_business",
                    "export_filename": "CompA by Business.xls",
                    "enabled": True,
                },
                {
                    "id": "job_comp_a_2",
                    "company_code": "01",
                    "company_name": "Company A Holdings Ltd",
                    "report_type": "sub_business_wise",
                    "export_filename": "CompA - Sub-Business Wise.xls",
                    "enabled": True,
                },
            ],
        }

    def test_batch_config_validation(self):
        with tempfile.TemporaryDirectory() as tmp:
            valid = self._make_batch_cfg(tmp)
            self.assertEqual(g.validate_config(valid), [])

            no_jobs = self._make_batch_cfg(tmp)
            for j in no_jobs["batch_jobs"]:
                j["enabled"] = False
            self.assertTrue(any("at least one enabled job" in e for e in g.validate_config(no_jobs)))

            bad_job = self._make_batch_cfg(tmp)
            bad_job["batch_jobs"] = [{"id": "bad", "company_name": "", "report_type": "unknown_tpl", "export_filename": ""}]
            errs = "\n".join(g.validate_config(bad_job))
            self.assertIn("company_name", errs)
            self.assertIn("export_filename", errs)
            self.assertIn("unknown 'report_type'", errs)

    def test_batch_run_executes_login_and_period_once_and_iterates_all_jobs(self):
        with tempfile.TemporaryDirectory() as tmp:
            gui = make_headless_gui()
            cfg = self._make_batch_cfg(tmp)

            kb_typed: list[str] = []
            clip_copied: list[str] = []
            waited_titles: list[str] = []

            def _fake_press(k):
                if k == "enter" and clip_copied:
                    last = clip_copied[-1]
                    if last in ("CompB by Business", "CompA by Business", "CompA - Sub-Business Wise"):
                        with open(os.path.join(tmp, f"{last}.xls"), "wb") as xf:
                            xf.write(b"XLS-PAYLOAD")

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: waited_titles.append(exp) or (111, exp)), \
                 mock.patch.object(g.pyautogui, "write", side_effect=lambda s, **_k: kb_typed.append(s)), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: clip_copied.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_fake_press), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info:
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_info.assert_called_once()

            # Login username typed once; Set Period checked [Aug-2026] once
            self.assertEqual(clip_copied.count("demo_user"), 1)
            self.assertEqual(waited_titles.count("[Aug-2026]"), 1)

            # Set Company switched to Company B Chemicals Ltd and Company A Holdings Ltd ONCE (skipped on 2nd consecutive Ltd job!)
            self.assertEqual(kb_typed, ["Company B Chemicals Ltd", "Company A Holdings Ltd"])
            self.assertIn("05 - Company B Chemicals Ltd", waited_titles)
            self.assertIn("01 - Company A Holdings Ltd", waited_titles)

            # All 3 jobs received their dynamic company/period/date tokens
            self.assertIn("BY_BIZ|05|Aug-2026|01/08/2026|31/08/2026", clip_copied)
            self.assertIn("BY_BIZ|01|Aug-2026|01/08/2026|31/08/2026", clip_copied)
            self.assertIn("SUB_BIZ|01|Aug-2026|01/08/2026|31/08/2026", clip_copied)

            # All 3 exports exist with non-zero size
            for fn in ("CompB by Business.xls", "CompA by Business.xls", "CompA - Sub-Business Wise.xls"):
                fpath = os.path.join(tmp, fn)
                self.assertTrue(os.path.isfile(fpath) and os.path.getsize(fpath) > 0)
            self.assertFalse(any(st == "ERROR" for _, st in gui.statuses))

    def test_batch_run_halts_if_any_export_fails(self):
        with tempfile.TemporaryDirectory() as tmp:
            gui = make_headless_gui()
            cfg = self._make_batch_cfg(tmp)
            clip_copied: list[str] = []

            def _only_first_succeeds(k):
                if k == "enter" and clip_copied and clip_copied[-1] == "CompB by Business":
                    with open(os.path.join(tmp, "CompB by Business.xls"), "wb") as xf:
                        xf.write(b"XLS-OK")

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: (111, exp)), \
                 mock.patch.object(g.pyautogui, "write"), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: clip_copied.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_only_first_succeeds), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_info.assert_not_called()
            mock_err.assert_called_once()
            self.assertNotIn("CompA - Sub-Business Wise", clip_copied)
            self.assertTrue(any(st == "ERROR" for _, st in gui.statuses))

    def test_gui_batch_mode_toggle_roundtrips_config(self):
        gui = make_headless_gui()

        with tempfile.TemporaryDirectory() as tmp:
            cfg_path = os.path.join(tmp, "batch_cfg.json")
            sample = self._make_batch_cfg(tmp)
            sample["run_batch_mode"] = False
            sample["export_filename"] = "CompE by Business.xls"
            with open(cfg_path, "w", encoding="utf-8") as f:
                json.dump(sample, f)

            gui.load_config_file(cfg_path)
            self.assertFalse(gui.var_run_batch.get())
            self.assertEqual(gui.export_filename, "CompE by Business.xls")
            self.assertEqual(gui.var_batch_summary.get(), "Batch: 3/3 jobs enabled")

            gui.var_run_batch.set(True)
            gui.export_filename = "Custom Report"
            gui.var_password.set("DoNotPersistSecret!")
            built = gui.build_config()
            self.assertTrue(built["run_batch_mode"])
            self.assertEqual(built["export_filename"], "Custom Report.xls")
            self.assertEqual(len(built["batch_jobs"]), 3)
            self.assertEqual(g.validate_config(built), [])
            self.assertNotIn("DoNotPersistSecret!", json.dumps(built))
            self.assertNotIn("cleanup_bat", built)
            self.assertNotIn("run_cleanup_after", built)

    def test_set_date_picker_steps_validation_live_and_blind_execution(self):
        self.assertEqual(g.compute_month_year_picker_steps(2026, 12, 2026, 11), ("down", 1, "up", 0))
        self.assertEqual(g.compute_month_year_picker_steps(2026, 12, 2026, 10), ("down", 2, "up", 0))
        self.assertEqual(g.compute_month_year_picker_steps(2026, 12, 2026, 1), ("up", 1, "up", 0))
        self.assertEqual(g.compute_month_year_picker_steps(2026, 12, 2025, 7), ("down", 5, "down", 1))
        self.assertEqual(g.compute_month_year_picker_steps(2026, 11, 2026, 11), ("down", 0, "up", 0))

        # Validation rejects missing text/target_date, invalid max_steps, and incomplete coordinates
        bad_cfg = {
            "output_folder": r".\exports",
            "steps": [
                {"step": 1, "action": "set_date_picker", "text": "", "max_steps": 0, "x": 791, "enabled": True},
            ],
        }
        errs = "\n".join(g.validate_config(bad_cfg))
        self.assertIn("set_date_picker requires a non-empty", errs)
        self.assertIn("max_steps", errs)
        self.assertIn("both 'x' and 'y'", errs)

        # Live WM_GETTEXT readback execution: Dec-2026 -> Jul-2025
        gui = make_headless_gui()
        live_state = {"month": 12, "year": 2026, "segment": "month"}
        pressed_live: list[str] = []

        def _live_read(*_a, **_k):
            return f"{['', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][live_state['month']]}-{live_state['year']}"

        def _live_press(k):
            pressed_live.append(k)
            if k == "right":
                live_state["segment"] = "year"
            elif k in ("up", "down"):
                delta = 1 if k == "up" else -1
                if live_state["segment"] == "month":
                    live_state["month"] = ((live_state["month"] - 1 + delta) % 12) + 1
                else:
                    live_state["year"] += delta

        with tempfile.TemporaryDirectory() as tmp:
            live_cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "scale_click_xy": False,
                "period_year": 2025,
                "period_month": 7,
                "steps": [
                    {
                        "step": 1,
                        "task_section": "4. Report & Preview",
                        "action": "set_date_picker",
                        "x": 791,
                        "y": 550,
                        "text": "{{period_tag}}",
                        "window": "",
                        "enabled": True,
                    }
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "read_dropdown_control_text", side_effect=_live_read), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "click"), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_live_press):
                gui.run_guarded(live_cfg)

        self.assertEqual((live_state["year"], live_state["month"]), (2025, 7))
        self.assertEqual(pressed_live, ["down", "down", "down", "down", "down", "right", "down"])

        # Blind fallback execution when WM_GETTEXT returns "": uses mocked time.localtime() (Dec-2026) -> Oct-2026
        pressed_blind: list[str] = []
        clicks_blind: list[tuple[int, int]] = []
        fake_now = time.struct_time((2026, 12, 3, 15, 45, 0, 3, 337, 0))
        with tempfile.TemporaryDirectory() as tmp:
            blind_cfg = {
                "output_folder": tmp,
                "auto_skip_login_and_period": False,
                "scale_click_xy": False,
                "period_year": 2026,
                "period_month": 10,
                "steps": [
                    {
                        "step": 1,
                        "task_section": "4. Report & Preview",
                        "action": "set_date_picker",
                        "x": 960,
                        "y": 550,
                        "text": "{{period_tag}}",
                        "window": "",
                        "enabled": True,
                    }
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "read_dropdown_control_text", return_value=""), \
                 mock.patch.object(g.time, "localtime", return_value=fake_now), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.pyautogui, "click", side_effect=lambda x, y, **_k: clicks_blind.append((x, y))), \
                 mock.patch.object(g.pyautogui, "press", side_effect=lambda k: pressed_blind.append(k)):
                gui.run_guarded(blind_cfg)

        self.assertEqual(clicks_blind, [(960, 550)])
        self.assertEqual(pressed_blind, ["down", "down"])

    def test_grabber_config_calibrated_templates_and_batch_codes(self):
        cfg_path = os.path.join(BASE_DIR, "config.example.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            raw_txt = f.read()
        cfg = json.loads(raw_txt)

        jobs = cfg.get("batch_jobs") or []
        expected_mapped = [
            ("01", "Company A Holdings Ltd", "by_business", "Cash Flow by Business_CompA.xls", "_CompA"),
            ("01", "Company A Holdings Ltd", "sub_business_wise", "Cash Flow - Sub-Business Wise_CompA.xls", "_CompA"),
            ("01", "Company A Holdings Ltd", "group_cash_flow", "Group Cash Flow Statement_Group.xls", "_Group"),
            ("02", "Company B Chemicals Ltd", "by_business", "Cash Flow by Business_CompB.xls", "_CompB"),
            ("04", "Company C Consumer Ltd", "sub_business_wise", "Cash Flow - Sub-Business Wise_CompC.xls", "_CompC"),
            ("05", "Company D Mills Ltd", "sub_business_wise", "Cash Flow - Sub-Business Wise_CompD.xls", "_CompD"),
            ("06", "Company E Mobility Ltd", "by_business", "Cash Flow by Business_CompE.xls", "_CompE"),
            ("06", "Company E Mobility Ltd", "sub_business_wise", "Cash Flow - Sub-Business Wise_CompE.xls", "_CompE"),
            ("26", "Company F Packaging Ltd", "sub_business_wise", "Cash Flow - Sub-Business Wise_CompF.xls", "_CompF"),
        ]
        self.assertEqual(
            [
                (
                    j.get("company_code"),
                    j.get("company_name"),
                    j.get("report_type"),
                    j.get("target_filename"),
                    j.get("filename_suffix"),
                )
                for j in jobs
            ],
            expected_mapped,
        )

        # Explicitly verify Company 08 / Company H Excluded and Company 02 sub_business_wise are excluded
        self.assertNotIn("company h excluded", raw_txt.lower())
        self.assertNotIn(".xlsx", raw_txt.lower())
        self.assertNotIn("alt_l", raw_txt.lower())
        for s in cfg["steps"]:
            self.assertNotIn("excel", str(s.get("window") or "").lower())
        for j in jobs:
            self.assertNotIn(str(j.get("company_code") or "").strip(), ("8", "08"))
            self.assertNotIn("company h excluded", str(j.get("company_name") or "").lower())
            self.assertNotIn("company h excluded", str(j.get("target_filename") or "").lower())
        co02_jobs = [j for j in jobs if str(j.get("company_code") or "").strip() in ("2", "02") or "company b" in str(j.get("company_name") or "").lower()]
        self.assertEqual([j.get("report_type") for j in co02_jobs], ["by_business"])
        self.assertEqual(
            g.compute_company_context("Company A Holdings Ltd", "1")["company_title"],
            "01 - Company A Holdings Ltd",
        )

        self.assertEqual(g.resolve_report_template_key("Accounts > Cash Flow > Cash Flow by Business"), "by_business")
        self.assertEqual(g.resolve_report_template_key("Accounts > Cash Flow > Cash Flow - Sub-Business Wise"), "sub_business_wise")
        self.assertEqual(g.resolve_report_template_key("Group Report > Group Cash Flow Statement"), "group_cash_flow")

        templates = cfg.get("report_templates") or {}
        set_co = templates["set_company"]
        type_co = [s for s in set_co if s.get("action") == "type_text"][0]
        self.assertTrue(type_co.get("clear_first"))
        self.assertEqual(type_co.get("text"), "{{company_name}}")
        for ts in set_co:
            self.assertNotIn("Company F Packaging Ltd", str(ts.get("window") or ""))
            self.assertNotIn("Company A Holdings Ltd", str(ts.get("window") or ""))

        sub_save = [s for s in templates["sub_business_wise"] if s.get("action") == "save_export_file"][0]
        self.assertEqual(sub_save.get("expected_filename"), "{{target_filename}}")
        self.assertEqual(sub_save.get("save_mode"), "replace")

        for tpl_name in ("by_business", "group_cash_flow"):
            tpl = templates[tpl_name]
            pickers = [s for s in tpl if s.get("action") == "set_date_picker"]
            self.assertEqual(len(pickers), 2)
            self.assertEqual([(p.get("x"), p.get("y"), p.get("text")) for p in pickers], [
                (791, 550, "{{period_tag}}"),
                (960, 550, "{{period_tag}}"),
            ])
            coords = [(s.get("x"), s.get("y")) for s in tpl if s.get("action") == "click"]
            for expected_xy in ((775, 609), (770, 635), (1123, 488), (174, 80), (1908, 46), (1208, 440)):
                self.assertIn(expected_xy, coords)
            xls_step = [s for s in tpl if (s.get("x"), s.get("y")) == (174, 80)][0]
            self.assertEqual(xls_step.get("window"), "[Preview ]|[Preview]|Profit & Loss Accounts")
            save_step = [s for s in tpl if s.get("action") == "save_export_file"][0]
            self.assertEqual(save_step.get("expected_filename"), "{{target_filename}}")
            self.assertEqual(save_step.get("save_mode"), "replace")

        step51 = [s for s in cfg["steps"] if s.get("step") == 51][0]
        self.assertEqual(step51.get("save_mode"), "replace")

    def _make_9_job_routing_cfg(self, tmp_dir: str, selection: str = "") -> dict:
        cfg_path = os.path.join(BASE_DIR, "config.example.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            real_cfg = json.load(f)
        return {
            "output_folder": tmp_dir,
            "run_batch_mode": True,
            "batch_job_selection": selection,
            "auto_skip_login_and_period": False,
            "scale_click_xy": False,
            "verify_save_file": True,
            "period_year": 2026,
            "period_month": 11,
            "sop_expected_exports": list(SOP_EXPORTS),
            "steps": [
                {
                    "step": 6,
                    "task_section": "1. Login & Auth",
                    "action": "type_text",
                    "text": "{{username}}",
                    "window": "",
                    "enabled": True,
                },
                {
                    "step": 20,
                    "task_section": "2. Set Period",
                    "action": "key",
                    "key": "enter",
                    "window": "",
                    "expect_title_contains": "[{{period_tag}}]",
                    "enabled": True,
                },
            ],
            "report_templates": {
                "set_company": [
                    {
                        "task_section": "3. Company & Nav",
                        "action": "type_text",
                        "text": "{{company_name}}",
                        "input_mode": "keyboard",
                        "type_interval": 0.01,
                        "window": "",
                        "expect_title_contains": "{{company_title}}",
                        "enabled": True,
                    }
                ],
                "by_business": [
                    {
                        "task_section": "4. Report & Preview",
                        "action": "type_text",
                        "text": "ROUTE:BY_BIZ|{{company_code}}|{{company_name}}|{{company_title}}|{{report_type}}|{{target_filename}}|{{period_tag}}",
                        "window": "",
                        "enabled": True,
                    },
                    {
                        "task_section": "5. Export & Save File",
                        "action": "save_export_file",
                        "text": "{{export_stem}}",
                        "expected_filename": "{{target_filename}}",
                        "expected_ext": ".xls",
                        "verify_export": True,
                        "window": "",
                        "timeout_seconds": 1.0,
                        "enabled": True,
                    },
                ],
                "sub_business_wise": [
                    {
                        "task_section": "4. Report & Preview",
                        "action": "type_text",
                        "text": "ROUTE:SUB_BIZ|{{company_code}}|{{company_name}}|{{company_title}}|{{report_type}}|{{target_filename}}|{{date_from}}->{{date_to}}",
                        "window": "",
                        "enabled": True,
                    },
                    {
                        "task_section": "5. Export & Save File",
                        "action": "save_export_file",
                        "text": "{{export_stem}}",
                        "expected_filename": "{{target_filename}}",
                        "expected_ext": ".xls",
                        "verify_export": True,
                        "window": "",
                        "timeout_seconds": 1.0,
                        "enabled": True,
                    },
                ],
                "group_cash_flow": [
                    {
                        "task_section": "4. Report & Preview",
                        "action": "type_text",
                        "text": "ROUTE:GROUP_CF|{{company_code}}|{{company_name}}|{{company_title}}|{{report_type}}|{{target_filename}}|{{period_tag}}",
                        "window": "",
                        "enabled": True,
                    },
                    {
                        "task_section": "5. Export & Save File",
                        "action": "save_export_file",
                        "text": "{{export_stem}}",
                        "expected_filename": "{{target_filename}}",
                        "expected_ext": ".xls",
                        "verify_export": True,
                        "window": "",
                        "timeout_seconds": 1.0,
                        "enabled": True,
                    },
                ],
            },
            "batch_jobs": [dict(j, enabled=True) for j in real_cfg["batch_jobs"]],
        }

    def test_batch_all_9_mapped_jobs_repeat_company_dedup_and_report_routing(self):
        with tempfile.TemporaryDirectory() as tmp:
            gui = make_headless_gui()
            cfg = self._make_9_job_routing_cfg(tmp)
            self.assertEqual(g.validate_config(cfg), [])

            kb_typed: list[str] = []
            clip_copied: list[str] = []
            waited_titles: list[str] = []
            valid_stems = {os.path.splitext(fn)[0] for fn in SOP_EXPORTS}

            def _write_xls_on_enter(k):
                if k == "enter" and clip_copied:
                    last = clip_copied[-1]
                    if last in valid_stems:
                        with open(os.path.join(tmp, f"{last}.xls"), "wb") as xf:
                            xf.write(b"VALID-XLS")

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: waited_titles.append(exp) or (111, exp)), \
                 mock.patch.object(g.pyautogui, "write", side_effect=lambda s, **_k: kb_typed.append(s)), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: clip_copied.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_write_xls_on_enter), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info:
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_info.assert_called_once()

            # Login & Set Period run ONCE
            self.assertEqual(clip_copied.count("demo_user"), 1)
            self.assertEqual(waited_titles.count("[Nov-2026]"), 1)

            # Repeat companies 1 (jobs 1-3) and 6 (jobs 7-8) only invoke Set Company ONCE per distinct company
            self.assertEqual(
                kb_typed,
                [
                    "Company A Holdings Ltd",
                    "Company B Chemicals Ltd",
                    "Company C Consumer Ltd",
                    "Company D Mills Ltd",
                    "Company E Mobility Ltd",
                    "Company F Packaging Ltd",
                ],
            )
            for padded_title in (
                "01 - Company A Holdings Ltd",
                "02 - Company B Chemicals Ltd",
                "04 - Company C Consumer Ltd",
                "05 - Company D Mills Ltd",
                "06 - Company E Mobility Ltd",
                "26 - Company F Packaging Ltd",
            ):
                self.assertIn(padded_title, waited_titles)

            # Verify exact routing + tokens across all 9 jobs
            route_lines = [s for s in clip_copied if s.startswith("ROUTE:")]
            self.assertEqual(
                route_lines,
                [
                    "ROUTE:BY_BIZ|01|Company A Holdings Ltd|01 - Company A Holdings Ltd|by_business|Cash Flow by Business_CompA.xls|Nov-2026",
                    "ROUTE:SUB_BIZ|01|Company A Holdings Ltd|01 - Company A Holdings Ltd|sub_business_wise|Cash Flow - Sub-Business Wise_CompA.xls|01/11/2026->30/11/2026",
                    "ROUTE:GROUP_CF|01|Company A Holdings Ltd|01 - Company A Holdings Ltd|group_cash_flow|Group Cash Flow Statement_Group.xls|Nov-2026",
                    "ROUTE:BY_BIZ|02|Company B Chemicals Ltd|02 - Company B Chemicals Ltd|by_business|Cash Flow by Business_CompB.xls|Nov-2026",
                    "ROUTE:SUB_BIZ|04|Company C Consumer Ltd|04 - Company C Consumer Ltd|sub_business_wise|Cash Flow - Sub-Business Wise_CompC.xls|01/11/2026->30/11/2026",
                    "ROUTE:SUB_BIZ|05|Company D Mills Ltd|05 - Company D Mills Ltd|sub_business_wise|Cash Flow - Sub-Business Wise_CompD.xls|01/11/2026->30/11/2026",
                    "ROUTE:BY_BIZ|06|Company E Mobility Ltd|06 - Company E Mobility Ltd|by_business|Cash Flow by Business_CompE.xls|Nov-2026",
                    "ROUTE:SUB_BIZ|06|Company E Mobility Ltd|06 - Company E Mobility Ltd|sub_business_wise|Cash Flow - Sub-Business Wise_CompE.xls|01/11/2026->30/11/2026",
                    "ROUTE:SUB_BIZ|26|Company F Packaging Ltd|26 - Company F Packaging Ltd|sub_business_wise|Cash Flow - Sub-Business Wise_CompF.xls|01/11/2026->30/11/2026",
                ],
            )
            for fn in SOP_EXPORTS:
                fpath = os.path.join(tmp, fn)
                self.assertTrue(os.path.isfile(fpath) and os.path.getsize(fpath) > 0)
            self.assertFalse(any(st == "ERROR" for _, st in gui.statuses))

    def test_batch_job_selection_subset_validation_and_execution(self):
        self.assertEqual(g.parse_batch_job_selection("", 9), [1, 2, 3, 4, 5, 6, 7, 8, 9])
        self.assertEqual(g.parse_batch_job_selection("all", 9), [1, 2, 3, 4, 5, 6, 7, 8, 9])
        self.assertEqual(g.parse_batch_job_selection("1-3, 7-8, 2", 9), [1, 2, 3, 7, 8])
        for bad_spec in ("0", "10", "5-2", "abc", "1,,2"):
            with self.assertRaises(ValueError):
                g.parse_batch_job_selection(bad_spec, 9)

        with tempfile.TemporaryDirectory() as tmp:
            bad_sel = self._make_9_job_routing_cfg(tmp, selection="0")
            self.assertTrue(any("out of bounds" in e for e in g.validate_config(bad_sel)))

            disabled_sel = self._make_9_job_routing_cfg(tmp, selection="3")
            disabled_sel["batch_jobs"][2]["enabled"] = False
            self.assertTrue(any("at least one enabled job" in e for e in g.validate_config(disabled_sel)))

            # Execute safe partial subset "1-2,7-8" -> 4 exports across 2 companies (01 and 06)
            gui = make_headless_gui()
            sub_cfg = self._make_9_job_routing_cfg(tmp, selection="1-2,7-8")
            kb_typed: list[str] = []
            clip_copied: list[str] = []
            subset_stems = {
                "Cash Flow by Business_CompA",
                "Cash Flow - Sub-Business Wise_CompA",
                "Cash Flow by Business_CompE",
                "Cash Flow - Sub-Business Wise_CompE",
            }

            def _write_subset_xls(k):
                if k == "enter" and clip_copied:
                    last = clip_copied[-1]
                    if last in subset_stems:
                        with open(os.path.join(tmp, f"{last}.xls"), "wb") as xf:
                            xf.write(b"SUBSET-XLS")

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: (111, exp)), \
                 mock.patch.object(g.pyautogui, "write", side_effect=lambda s, **_k: kb_typed.append(s)), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: clip_copied.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_write_subset_xls), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info_sub:
                gui.run_guarded(sub_cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_info_sub.assert_called_once()

            self.assertEqual(kb_typed, ["Company A Holdings Ltd", "Company E Mobility Ltd"])
            route_lines = [s for s in clip_copied if s.startswith("ROUTE:")]
            self.assertEqual(len(route_lines), 4)
            for fn in (
                "Cash Flow by Business_CompA.xls",
                "Cash Flow - Sub-Business Wise_CompA.xls",
                "Cash Flow by Business_CompE.xls",
                "Cash Flow - Sub-Business Wise_CompE.xls",
            ):
                fpath = os.path.join(tmp, fn)
                self.assertTrue(os.path.isfile(fpath) and os.path.getsize(fpath) > 0)
            self.assertFalse(any(st == "ERROR" for _, st in gui.statuses))

            # 0-byte export on job #7 halts batch before job #8
            gui_fail = make_headless_gui()
            fail_cfg = self._make_9_job_routing_cfg(tmp, selection="1,7-8")
            clip_fail: list[str] = []

            def _zero_byte_on_comp_e(k):
                if k == "enter" and clip_fail:
                    last = clip_fail[-1]
                    if last == "Cash Flow by Business_CompA":
                        with open(os.path.join(tmp, f"{last}.xls"), "wb") as xf:
                            xf.write(b"OK")
                    elif last == "Cash Flow by Business_CompE":
                        with open(os.path.join(tmp, f"{last}.xls"), "wb") as xf:
                            xf.write(b"")  # 0-byte invalid export

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui_fail, "wait_for_window", side_effect=lambda exp, *_a, **_k: (111, exp)), \
                 mock.patch.object(g.pyautogui, "write"), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: clip_fail.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_zero_byte_on_comp_e), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info_fail, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui_fail.run_guarded(fail_cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_info_fail.assert_not_called()
            mock_err.assert_called_once()
            self.assertNotIn("Cash Flow - Sub-Business Wise_CompE", clip_fail)
            self.assertTrue(any(st == "ERROR" for _, st in gui_fail.statuses))

            # GUI var_batch_selection round-trip and live summary label
            gui_rt = make_headless_gui()
            rt_path = os.path.join(tmp, "rt_9.json")
            with open(rt_path, "w", encoding="utf-8") as f:
                json.dump(sub_cfg, f)
            gui_rt.load_config_file(rt_path)
            self.assertEqual(gui_rt.var_batch_selection.get(), "1-2,7-8")
            self.assertEqual(gui_rt.var_batch_summary.get(), "Batch: 4/9 selected [1-2,7-8]")
            gui_rt.var_batch_selection.set("")
            gui_rt._update_batch_summary()
            self.assertEqual(gui_rt.var_batch_summary.get(), "Batch: 9/9 jobs enabled")
            built = gui_rt.build_config()
            self.assertEqual(built["batch_job_selection"], "")

    def test_save_export_file_suffix_mode_and_validation(self):
        bad = {
            "output_folder": r".\exports",
            "steps": [{"step": 1, "action": "save_export_file", "expected_filename": "x.xls", "save_mode": "append", "enabled": True}],
        }
        self.assertTrue(any("save_mode" in e for e in g.validate_config(bad)))
        for mode in ("replace", "suffix"):
            ok_cfg = {
                "output_folder": r".\exports",
                "steps": [{"step": 1, "action": "save_export_file", "expected_filename": "x.xls", "save_mode": mode, "enabled": True}],
            }
            self.assertEqual(g.validate_config(ok_cfg), [])

        gui = make_headless_gui()
        copied: list[str] = []
        pressed: list[str] = []
        hotkeys: list[tuple[str, ...]] = []
        with tempfile.TemporaryDirectory() as tmp:
            def _on_press(k):
                pressed.append(k)
                if k == "enter" and copied and copied[-1] == "_CompB":
                    with open(os.path.join(tmp, "Cash Flow by Business_CompB.xls"), "wb") as xf:
                        xf.write(b"XLS-FL")

            cfg = {
                "output_folder": tmp,
                "run_batch_mode": True,
                "auto_skip_login_and_period": False,
                "scale_click_xy": False,
                "verify_save_file": True,
                "steps": [
                    {
                        "step": 6,
                        "task_section": "1. Login & Auth",
                        "action": "key",
                        "key": "enter",
                        "window": "",
                        "enabled": True,
                    }
                ],
                "report_templates": {
                    "set_company": [{"task_section": "3. Company & Nav", "action": "key", "key": "enter", "window": "", "enabled": True}],
                    "by_business": [
                        {
                            "task_section": "5. Export & Save File",
                            "action": "save_export_file",
                            "text": "{{export_stem}}",
                            "expected_filename": "{{target_filename}}",
                            "filename_suffix": "{{filename_suffix}}",
                            "save_mode": "suffix",
                            "expected_ext": ".xls",
                            "verify_export": True,
                            "window": "",
                            "timeout_seconds": 1.0,
                            "enabled": True,
                        }
                    ],
                },
                "batch_jobs": [
                    {
                        "id": "company_b_by_business",
                        "company_code": "02",
                        "company_name": "Company B Chemicals Ltd",
                        "report_type": "by_business",
                        "filename_suffix": "_CompB",
                        "target_filename": "Cash Flow by Business_CompB.xls",
                        "enabled": True,
                    }
                ],
            }
            self.assertEqual(g.validate_config(cfg), [])
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: (111, exp)), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: copied.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_on_press), \
                 mock.patch.object(g.pyautogui, "hotkey", side_effect=lambda *args: hotkeys.append(args)), \
                 mock.patch.object(g.messagebox, "showinfo"), \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

        mock_err.assert_not_called()
        self.assertIn("right", pressed)
        self.assertNotIn(("ctrl", "a"), hotkeys)
        self.assertIn("_CompB", copied)

    def test_save_export_file_direct_entry_in_empty_new_folder_and_save_click(self):
        # Pure filename and folder quote sanitization
        self.assertEqual(
            g.sanitize_save_filename('  "Cash Flow by Business_CompA.xls"  '),
            "Cash Flow by Business_CompA.xls",
        )
        self.assertEqual(
            g.sanitize_save_filename("'dir/sub/Cash Flow by Business_CompA'"),
            "Cash Flow by Business_CompA.xls",
        )
        self.assertEqual(
            g.sanitize_save_folder('  "C:\\ExampleExports\\New Folder"  '),
            os.path.normpath(r"C:\ExampleExports\New Folder"),
        )

        # Scenario A: Brand-new non-existent/empty target folder (dialog starts in another folder)
        with tempfile.TemporaryDirectory() as tmp:
            new_dir = os.path.join(tmp, "NewEmptyMonth")
            self.assertFalse(os.path.exists(new_dir))
            gui = make_headless_gui()
            state = {"folder": r"C:\ExampleInitialDir", "last_text": "Cash Flow by Business"}
            copied: list[str] = []
            written: list[str] = []
            hotkeys: list[tuple[str, ...]] = []
            clicks: list[tuple[int, int]] = []

            def _find_controls(_hwnd):
                return {
                    "edit_hwnd": 555,
                    "edit_rect": (200, 820, 600, 850),
                    "save_btn_hwnd": 666,
                    "save_btn_rect": (1660, 950, 1760, 984),
                    "current_folder": state["folder"],
                }

            def _on_copy(val):
                copied.append(val)
                state["last_text"] = val

            def _on_press(k):
                if k == "enter" and state["last_text"].rstrip("\\/").lower() == new_dir.lower():
                    state["folder"] = new_dir

            def _on_click(x, y, **_k):
                clicks.append((x, y))
                if (x, y) == (1710, 967):
                    out_file = os.path.join(new_dir, f"{state['last_text']}.xls")
                    with open(out_file, "wb") as xf:
                        xf.write(b"VALID-DIRECT-XLS")

            run_cfg = {
                "output_folder": f'"{new_dir}"',
                "run_batch_mode": False,
                "auto_skip_login_and_period": False,
                "scale_click_xy": False,
                "verify_save_file": True,
                "export_filename": '"Cash Flow by Business_CompA.xls"',
                "steps": [
                    {
                        "step": 51,
                        "task_section": "5. Export & Save File",
                        "action": "save_export_file",
                        "text": "{{export_stem}}",
                        "expected_filename": "{{export_filename}}",
                        "save_mode": "replace",
                        "expected_ext": ".xls",
                        "verify_export": True,
                        "window": "Save File As",
                        "timeout_seconds": 1.0,
                        "enabled": True,
                    }
                ],
            }

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: (9001, exp)), \
                 mock.patch.object(g, "find_save_dialog_controls", side_effect=_find_controls), \
                 mock.patch.object(g, "read_control_text_win32", side_effect=lambda _h: state["last_text"]), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=_on_copy), \
                 mock.patch.object(g.pyautogui, "write", side_effect=lambda s, **_k: written.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_on_press), \
                 mock.patch.object(g.pyautogui, "hotkey", side_effect=lambda *args: hotkeys.append(args)), \
                 mock.patch.object(g.pyautogui, "click", side_effect=_on_click), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui.run_guarded(run_cfg)

            mock_info.assert_called_once()
            mock_err.assert_not_called()
            self.assertTrue(os.path.isdir(new_dir))
            self.assertNotIn(("alt", "d"), hotkeys)
            self.assertNotIn(("alt", "y"), hotkeys)
            self.assertEqual(clicks, [(400, 835), (400, 835), (1710, 967)])
            self.assertEqual(copied, [new_dir + os.sep, "Cash Flow by Business_CompA"])
            self.assertEqual(written, [])
            self.assertFalse(any('"' in c for c in copied))
            saved_path = os.path.join(new_dir, "Cash Flow by Business_CompA.xls")
            self.assertTrue(os.path.isfile(saved_path) and os.path.getsize(saved_path) > 0)

        # Scenario B: Dialog already open in output_folder + stale clipboard readback triggers keyboard retry
        with tempfile.TemporaryDirectory() as tmp:
            same_dir = os.path.join(tmp, "AlreadyHere")
            os.makedirs(same_dir, exist_ok=True)
            gui_b = make_headless_gui()
            copied_b: list[str] = []
            written_b: list[str] = []
            clicks_b: list[tuple[int, int]] = []
            hotkeys_b: list[tuple[str, ...]] = []

            def _controls_same(_hwnd):
                return {
                    "edit_hwnd": 556,
                    "edit_rect": (200, 820, 600, 850),
                    "save_btn_hwnd": 667,
                    "save_btn_rect": (1660, 950, 1760, 984),
                    "current_folder": same_dir,
                }

            def _click_same(x, y, **_k):
                clicks_b.append((x, y))
                if (x, y) == (1710, 967):
                    with open(os.path.join(same_dir, "Cash Flow - Sub-Business Wise_CompA.xls"), "wb") as xf:
                        xf.write(b"RETRY-OK")

            cfg_b = {
                "output_folder": same_dir,
                "run_batch_mode": False,
                "auto_skip_login_and_period": False,
                "scale_click_xy": False,
                "verify_save_file": True,
                "export_filename": "Cash Flow - Sub-Business Wise_CompA.xls",
                "steps": [
                    {
                        "step": 51,
                        "task_section": "5. Export & Save File",
                        "action": "save_export_file",
                        "text": "{{export_stem}}",
                        "expected_filename": "{{export_filename}}",
                        "save_mode": "replace",
                        "expected_ext": ".xls",
                        "verify_export": True,
                        "window": "Save File As",
                        "timeout_seconds": 1.0,
                        "enabled": True,
                    }
                ],
            }
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui_b, "wait_for_window", side_effect=lambda exp, *_a, **_k: (9002, exp)), \
                 mock.patch.object(g, "find_save_dialog_controls", side_effect=_controls_same), \
                 mock.patch.object(g, "read_control_text_win32", return_value="Cash Flow by Business"), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: copied_b.append(s)), \
                 mock.patch.object(g.pyautogui, "write", side_effect=lambda s, **_k: written_b.append(s)), \
                 mock.patch.object(g.pyautogui, "press"), \
                 mock.patch.object(g.pyautogui, "hotkey", side_effect=lambda *args: hotkeys_b.append(args)), \
                 mock.patch.object(g.pyautogui, "click", side_effect=_click_same), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info_b, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err_b:
                gui_b.run_guarded(cfg_b)

            mock_info_b.assert_called_once()
            mock_err_b.assert_not_called()
            self.assertNotIn(("alt", "d"), hotkeys_b)
            self.assertEqual(copied_b, ["Cash Flow - Sub-Business Wise_CompA"])
            self.assertEqual(written_b, ["Cash Flow - Sub-Business Wise_CompA"])
            self.assertEqual(clicks_b, [(400, 835), (400, 835), (1710, 967)])
            self.assertTrue(os.path.getsize(os.path.join(same_dir, "Cash Flow - Sub-Business Wise_CompA.xls")) > 0)


class TestStreamlinedProductionGUI(unittest.TestCase):
    def test_sections_and_removed_cleanup_debug_symbols(self):
        self.assertEqual(
            g.GrabberMonitorGUI.SECTIONS,
            [
                "1. Login & Auth",
                "2. Set Period",
                "3. Company & Nav",
                "4. Report & Preview",
                "5. Export & Save File",
                "6. Close Preview",
            ],
        )
        self.assertNotIn("7. Cleanup", g.GrabberMonitorGUI.SECTIONS)
        self.assertFalse(hasattr(g, "run_cleanup_batch"))
        for removed_method in ("capture_button_crop", "browse_bat", "toggle_pause", "release_next_step"):
            self.assertFalse(hasattr(g.GrabberMonitorGUI, removed_method))

    def test_live_tk_gui_has_only_operator_controls_and_roundtrips_config(self):
        root = tk.Tk()
        root.withdraw()
        try:
            app = g.GrabberMonitorGUI(root)
            root.update_idletasks()

            for expected_attr in (
                "var_out",
                "var_app_path",
                "var_launch_missing",
                "var_period_year",
                "var_period_month",
                "var_period_preview",
                "var_username",
                "var_password",
                "var_run_batch",
                "var_batch_selection",
                "var_batch_summary",
                "var_batch_all",
                "chk_batch_all",
                "canvas_batch_jobs",
                "scroll_batch_jobs",
                "frm_batch_jobs_list",
                "batch_job_vars",
                "batch_job_checks",
                "btn_run",
                "btn_stop",
                "section_labels",
                "var_live_check",
                "txt_log",
            ):
                self.assertTrue(hasattr(app, expected_attr), f"Missing operator attribute: {expected_attr}")

            self.assertEqual(len(app.batch_job_vars), 9)
            self.assertEqual(len(app.batch_job_checks), 9)
            self.assertEqual(list(app.section_labels.keys()), g.GrabberMonitorGUI.SECTIONS)

            for removed_attr in (
                "var_bat",
                "var_run_bat",
                "step_by_step_var",
                "txt_steps",
                "btn_pause",
                "btn_next",
                "var_max_wait",
                "var_max_img_wait",
                "var_speed",
                "var_confidence",
                "var_export_timeout",
                "var_strict_win",
                "var_verify_save",
                "var_auto_skip",
                "var_auto_overwrite",
                "var_company_name",
                "var_company_code",
                "var_export_filename",
            ):
                self.assertFalse(hasattr(app, removed_attr), f"Unexpected removed UI attribute: {removed_attr}")

            app.var_password.set("LiveSecretShouldNotSave!")
            cfg = app.build_config()
            self.assertEqual(g.validate_config(cfg), [])
            self.assertEqual(len(cfg.get("batch_jobs") or []), 9)
            self.assertEqual(len(cfg.get("steps") or []), 60)
            for deleted_key in ("cleanup_bat", "run_cleanup_after", "cleanup_timeout_seconds"):
                self.assertNotIn(deleted_key, cfg)
            self.assertNotIn("LiveSecretShouldNotSave!", json.dumps(cfg))
        finally:
            root.destroy()


class TestBatchCheckboxesAndPopups(unittest.TestCase):
    def test_live_checkboxes_sync_enabled_count_and_subset_summary(self):
        root = tk.Tk()
        root.withdraw()
        try:
            app = g.GrabberMonitorGUI(root)
            root.update_idletasks()

            self.assertEqual(app.chk_batch_all.cget("text"), "ALL")
            self.assertTrue(app.var_batch_all.get())
            self.assertTrue(bool(app.canvas_batch_jobs.cget("scrollregion")))
            self.assertEqual(len(app.batch_job_vars), 9)
            self.assertEqual(len(app.batch_job_checks), 9)
            self.assertTrue(all(v.get() for v in app.batch_job_vars))
            self.assertEqual(app.var_batch_summary.get(), "Batch: 9/9 jobs enabled")

            # Unticking one job automatically unchecks ALL; unticking two updates count to 7/9
            app.batch_job_vars[2].set(False)
            self.assertFalse(app.var_batch_all.get())
            self.assertEqual(app.var_batch_summary.get(), "Batch: 8/9 jobs enabled")
            app.batch_job_vars[7].set(False)
            self.assertFalse(app.var_batch_all.get())
            self.assertEqual(app.var_batch_summary.get(), "Batch: 7/9 jobs enabled")
            self.assertFalse(app.batch_jobs[2]["enabled"])
            self.assertFalse(app.batch_jobs[7]["enabled"])

            # Subset filter reflects enabled count within that subset dynamically
            app.var_batch_selection.set("1-3,7")
            self.assertEqual(app.var_batch_summary.get(), "Batch: 3/9 selected [1-3,7]")
            app.batch_job_vars[2].set(True)
            self.assertEqual(app.var_batch_summary.get(), "Batch: 4/9 selected [1-3,7]")
            self.assertFalse(app.var_batch_all.get())

            # Re-ticking the remaining unticked job automatically re-ticks ALL
            app.batch_job_vars[7].set(True)
            self.assertTrue(app.var_batch_all.get())

            # Toggling the ALL checkbox directly unchecks / re-checks every job
            app.var_batch_selection.set("")
            app.var_batch_all.set(False)
            self.assertEqual(app.var_batch_summary.get(), "Batch: 0/9 jobs enabled")
            self.assertTrue(all(not v.get() for v in app.batch_job_vars))
            self.assertTrue(all(not j["enabled"] for j in app.batch_jobs))

            app.var_batch_all.set(True)
            self.assertEqual(app.var_batch_summary.get(), "Batch: 9/9 jobs enabled")
            self.assertTrue(all(v.get() for v in app.batch_job_vars))
            self.assertTrue(all(j["enabled"] for j in app.batch_jobs))

            # Clear All and Select All helpers stay synced with ALL checkbox
            app.clear_all_batch_jobs()
            self.assertFalse(app.var_batch_all.get())
            self.assertEqual(app.var_batch_summary.get(), "Batch: 0/9 jobs enabled")
            app.select_all_batch_jobs()
            self.assertTrue(app.var_batch_all.get())
            self.assertEqual(app.var_batch_summary.get(), "Batch: 9/9 jobs enabled")
        finally:
            root.destroy()

    def test_fresh_startup_defaults_all_batch_jobs_checked_even_if_config_has_disabled_jobs(self):
        with open(os.path.join(BASE_DIR, "config.example.json"), "r", encoding="utf-8") as f:
            orig_cfg = json.load(f)

        with tempfile.TemporaryDirectory() as tmp:
            temp_cfg = os.path.join(tmp, "grabber_config.json")
            orig_cfg["output_folder"] = tmp
            orig_cfg["run_batch_mode"] = True
            orig_cfg["batch_jobs"][1]["enabled"] = False
            orig_cfg["batch_jobs"][4]["enabled"] = False
            orig_cfg["batch_jobs"][8]["enabled"] = False
            with open(temp_cfg, "w", encoding="utf-8") as f:
                json.dump(orig_cfg, f, indent=2)

            root = tk.Tk()
            root.withdraw()
            try:
                with mock.patch.object(g, "DEFAULT_CONFIG", temp_cfg):
                    app = g.GrabberMonitorGUI(root)
                    root.update_idletasks()

                    self.assertTrue(app.var_batch_all.get())
                    self.assertEqual(len(app.batch_job_vars), 9)
                    self.assertTrue(all(v.get() for v in app.batch_job_vars))
                    self.assertTrue(all(j["enabled"] for j in app.batch_jobs))
                    self.assertEqual(app.var_batch_summary.get(), "Batch: 9/9 jobs enabled")

                    # Explicit UI toggle + Save Config persists user's new selection cleanly
                    app.batch_job_vars[4].set(False)
                    self.assertFalse(app.var_batch_all.get())
                    self.assertEqual(app.var_batch_summary.get(), "Batch: 8/9 jobs enabled")
                    app.var_password.set("StartupSecretPW!")
                    app.save_config_file()
            finally:
                root.destroy()

            with open(temp_cfg, "r", encoding="utf-8") as f:
                raw_saved = f.read()
            saved_cfg = json.loads(raw_saved)
            self.assertNotIn("StartupSecretPW!", raw_saved)
            self.assertEqual(
                [j["enabled"] for j in saved_cfg["batch_jobs"]],
                [True, True, True, True, False, True, True, True, True],
            )

    def test_checkbox_enabled_flags_persist_on_save_and_run_without_secrets(self):
        with open(os.path.join(BASE_DIR, "config.example.json"), "r", encoding="utf-8") as f:
            orig_cfg = json.load(f)

        with tempfile.TemporaryDirectory() as tmp:
            temp_cfg_path = os.path.join(tmp, "grabber_config.json")
            orig_cfg["output_folder"] = tmp
            orig_cfg["run_batch_mode"] = True
            for j in orig_cfg["batch_jobs"]:
                j["enabled"] = True
            with open(temp_cfg_path, "w", encoding="utf-8") as f:
                json.dump(orig_cfg, f, indent=2)

            root = tk.Tk()
            root.withdraw()
            try:
                app = g.GrabberMonitorGUI(root)
                app.load_config_file(temp_cfg_path)
                app.batch_job_vars[2].set(False)
                app.batch_job_vars[7].set(False)
                app.var_password.set("DoNotPersistPW!")
                app.save_config_file()
            finally:
                root.destroy()

            with open(temp_cfg_path, "r", encoding="utf-8") as f:
                raw_saved = f.read()
            saved_cfg = json.loads(raw_saved)
            self.assertNotIn("DoNotPersistPW!", raw_saved)
            self.assertEqual(
                [j["enabled"] for j in saved_cfg["batch_jobs"]],
                [True, True, False, True, True, True, True, False, True],
            )
            self.assertTrue(all((st.get("target_image") or "") == "" for st in saved_cfg["steps"]))

            root2 = tk.Tk()
            root2.withdraw()
            try:
                app2 = g.GrabberMonitorGUI(root2)
                app2.load_config_file(temp_cfg_path)
                self.assertFalse(app2.var_batch_all.get())
                self.assertEqual(
                    [v.get() for v in app2.batch_job_vars],
                    [True, True, False, True, True, True, True, False, True],
                )
                self.assertEqual(app2.var_batch_summary.get(), "Batch: 7/9 jobs enabled")

                # Verify start_run persists updated checkbox toggles too (and never persists runtime password)
                app2.batch_job_vars[7].set(True)
                app2.batch_job_vars[0].set(False)
                app2.var_username.set("demo_user")
                app2.var_password.set("RuntimePassForStart!")
                fake_thread = mock.MagicMock()
                with mock.patch.object(g, "detect_erp_state", return_value={"running": True, "logged_in": False, "period_set": False, "not_responding": False, "title": "ERP Desktop App", "hwnd": None}), \
                     mock.patch.object(g.threading, "Thread", return_value=fake_thread):
                    app2.start_run()
                fake_thread.start.assert_called_once()
            finally:
                root2.destroy()

            with open(temp_cfg_path, "r", encoding="utf-8") as f:
                run_saved_raw = f.read()
            run_saved_cfg = json.loads(run_saved_raw)
            self.assertNotIn("RuntimePassForStart!", run_saved_raw)
            self.assertEqual(
                [j["enabled"] for j in run_saved_cfg["batch_jobs"]],
                [False, True, False, True, True, True, True, True, True],
            )

    def test_batch_execution_skips_unticked_jobs_and_emits_completion_popup(self):
        with tempfile.TemporaryDirectory() as tmp:
            helper = TestBatchExecution()
            cfg = helper._make_9_job_routing_cfg(tmp)
            cfg["batch_jobs"][2]["enabled"] = False
            cfg["batch_jobs"][7]["enabled"] = False

            gui = make_headless_gui()
            clip_copied: list[str] = []
            valid_stems = {os.path.splitext(fn)[0] for fn in SOP_EXPORTS}

            def _write_xls_on_enter(k):
                if k == "enter" and clip_copied:
                    last = clip_copied[-1]
                    if last in valid_stems:
                        with open(os.path.join(tmp, f"{last}.xls"), "wb") as xf:
                            xf.write(b"VALID-XLS")

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: (111, exp)), \
                 mock.patch.object(g.pyautogui, "write"), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: clip_copied.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_write_xls_on_enter), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_err.assert_not_called()
            mock_info.assert_called_once()
            popup_title, popup_body = mock_info.call_args[0]
            self.assertEqual(popup_title, "Cash Flow Grabber — Run Completed")
            self.assertIn("Nov 2026 [Nov-2026]", popup_body)
            self.assertIn(tmp, popup_body)
            self.assertIn("Exported Files (7):", popup_body)
            self.assertNotIn("Group Cash Flow Statement_Group.xls", popup_body)
            self.assertNotIn("Cash Flow - Sub-Business Wise_CompE.xls", popup_body)

    def test_completion_popup_lists_all_9_exports_and_stop_suppresses_popups(self):
        with tempfile.TemporaryDirectory() as tmp:
            helper = TestBatchExecution()
            cfg = helper._make_9_job_routing_cfg(tmp)
            gui = make_headless_gui()
            clip_copied: list[str] = []
            valid_stems = {os.path.splitext(fn)[0] for fn in SOP_EXPORTS}

            def _write_xls_on_enter(k):
                if k == "enter" and clip_copied:
                    last = clip_copied[-1]
                    if last in valid_stems:
                        with open(os.path.join(tmp, f"{last}.xls"), "wb") as xf:
                            xf.write(b"VALID-XLS")

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: (111, exp)), \
                 mock.patch.object(g.pyautogui, "write"), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: clip_copied.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_write_xls_on_enter), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_err.assert_not_called()
            mock_info.assert_called_once()
            title, body = mock_info.call_args[0]
            self.assertEqual(title, "Cash Flow Grabber — Run Completed")
            self.assertIn("Nov 2026 [Nov-2026]", body)
            self.assertIn("Exported Files (9):", body)
            for fn in SOP_EXPORTS:
                self.assertIn(fn, body)

            # Stop request (InterruptedError) suppresses both completion and error pop-ups
            gui_stop = make_headless_gui()
            gui_stop.stop_event.set()
            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_stop_info, \
                 mock.patch.object(g.messagebox, "showerror") as mock_stop_err:
                gui_stop.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})
            mock_stop_info.assert_not_called()
            mock_stop_err.assert_not_called()

    def test_error_popup_includes_section_step_job_and_reason(self):
        with tempfile.TemporaryDirectory() as tmp:
            helper = TestBatchExecution()
            cfg = helper._make_9_job_routing_cfg(tmp, selection="7")
            cfg["report_templates"]["by_business"][1]["step"] = 51
            gui = make_headless_gui()

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: (111, exp)), \
                 mock.patch.object(g.pyautogui, "write"), \
                 mock.patch.object(g.pyperclip, "copy"), \
                 mock.patch.object(g.pyautogui, "press"), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_info.assert_not_called()
            mock_err.assert_called_once()
            err_title, err_body = mock_err.call_args[0]
            self.assertEqual(err_title, "Cash Flow Grabber — Run Failed")
            self.assertIn("Section: 5. Export & Save File", err_body)
            self.assertIn("Step: Step 51", err_body)
            self.assertIn("Job #7", err_body)
            self.assertIn("Reason:", err_body)
            self.assertIn("Export verification failed", err_body)

    def test_worker_thread_marshals_popups_to_main_ui_thread(self):
        root = tk.Tk()
        root.withdraw()
        try:
            app = g.GrabberMonitorGUI(root)
            root.update_idletasks()
            main_thread = threading.main_thread()

            info_calls: list[tuple[threading.Thread, str, str, dict]] = []
            err_calls: list[tuple[threading.Thread, str, str, dict]] = []

            def _rec_info(title, msg, **kw):
                info_calls.append((threading.current_thread(), title, msg, kw))

            def _rec_err(title, msg, **kw):
                err_calls.append((threading.current_thread(), title, msg, kw))

            with mock.patch.object(g.messagebox, "showinfo", side_effect=_rec_info), \
                 mock.patch.object(g.messagebox, "showerror", side_effect=_rec_err):
                def _worker():
                    app.log("from worker")
                    app.set_section_status("1. Login & Auth", "PASSED")
                    app.set_live_check("worker check")
                    app._show_popup("info", "T1", "Done msg")
                    app._show_popup("error", "T2", "Err msg")

                t = threading.Thread(target=_worker)
                t.start()
                t.join(timeout=5.0)

                # Must NOT execute directly on worker thread
                self.assertEqual(info_calls, [])
                self.assertEqual(err_calls, [])

                # Draining the UI queue on the main thread delivers both pop-ups cleanly
                app._drain_ui_queue()
                root.update_idletasks()

                self.assertEqual(len(info_calls), 1)
                self.assertEqual(info_calls[0][0], main_thread)
                self.assertEqual(info_calls[0][1], "T1")
                self.assertEqual(info_calls[0][2], "Done msg")
                self.assertEqual(info_calls[0][3].get("parent"), root)

                self.assertEqual(len(err_calls), 1)
                self.assertEqual(err_calls[0][0], main_thread)
                self.assertEqual(err_calls[0][1], "T2")
                self.assertEqual(err_calls[0][2], "Err msg")
                self.assertEqual(err_calls[0][3].get("parent"), root)
        finally:
            root.destroy()


class TestPortabilityAndPreflightChecks(unittest.TestCase):
    def test_portable_config_and_output_folder_resolution_across_cwd_and_frozen_exe(self):
        with tempfile.TemporaryDirectory() as tmp:
            app_root = os.path.join(tmp, "PortableApp")
            dist_dir = os.path.join(app_root, "dist")
            other_cwd = os.path.join(tmp, "SomeOtherCwd")
            meipass_dir = os.path.join(tmp, "_MEI9999")
            os.makedirs(dist_dir, exist_ok=True)
            os.makedirs(other_cwd, exist_ok=True)
            os.makedirs(meipass_dir, exist_ok=True)

            root_cfg = os.path.join(app_root, "grabber_config.json")
            with open(root_cfg, "w", encoding="utf-8") as f:
                json.dump({"output_folder": "exports/Nov-2026"}, f)

            # 1. Script/base resolution remains anchored regardless of current working directory
            old_cwd = os.getcwd()
            try:
                os.chdir(other_cwd)
                self.assertEqual(os.path.normpath(g.resolve_config_path()), os.path.normpath(g.DEFAULT_CONFIG))
                self.assertEqual(
                    os.path.normpath(g.resolve_config_path("custom/cfg.json", base_dir=app_root)),
                    os.path.normpath(os.path.join(app_root, "custom", "cfg.json")),
                )
                rel_out = g.resolve_output_folder("exports/Nov-2026", base_dir=app_root)
                self.assertEqual(os.path.normpath(rel_out), os.path.normpath(os.path.join(app_root, "exports", "Nov-2026")))
                self.assertEqual(
                    os.path.normpath(g.default_portable_output_folder(app_root)),
                    os.path.normpath(os.path.join(app_root, "Exports")),
                )
            finally:
                os.chdir(old_cwd)

            # 2. Frozen EXE inside dist/ falls back to parent grabber_config.json, or prefers exe_dir if config sits next to .exe
            fake_exe = os.path.join(dist_dir, "CashflowGrabber.exe")
            with mock.patch.object(sys, "frozen", True, create=True), \
                 mock.patch.object(sys, "executable", fake_exe), \
                 mock.patch.object(sys, "_MEIPASS", meipass_dir, create=True):
                self.assertEqual(os.path.normpath(g.resolve_base_dir()), os.path.normpath(app_root))
                self.assertEqual(os.path.normpath(g.resolve_config_path()), os.path.normpath(root_cfg))

                # If config also exists right alongside CashflowGrabber.exe, exe_dir takes priority
                dist_cfg = os.path.join(dist_dir, "grabber_config.json")
                with open(dist_cfg, "w", encoding="utf-8") as f:
                    json.dump({"output_folder": "exports"}, f)
                self.assertEqual(os.path.normpath(g.resolve_base_dir()), os.path.normpath(dist_dir))
                self.assertEqual(os.path.normpath(g.resolve_config_path()), os.path.normpath(dist_cfg))
                os.remove(dist_cfg)

                # _persist_config_to_disk never writes into PyInstaller _MEIPASS temp directory
                gui = make_headless_gui()
                meipass_target = os.path.join(meipass_dir, "grabber_config.json")
                written = gui._persist_config_to_disk({"output_folder": tmp}, target_path=meipass_target)
                self.assertEqual(os.path.normpath(written), os.path.normpath(root_cfg))
                self.assertFalse(os.path.exists(meipass_target))

            # 3. resolve_existing_browse_dir walks up missing segments cleanly without hardcoding E:\
            nested_missing = os.path.join(app_root, "MissingA", "MissingB", "Nov-2026")
            self.assertEqual(
                os.path.normpath(g.resolve_existing_browse_dir(nested_missing, base_dir=app_root)),
                os.path.normpath(app_root),
            )

    def test_ensure_output_folder_writable_autocreates_and_rejects_bad_paths(self):
        with tempfile.TemporaryDirectory() as tmp:
            # 1. Auto-creates nested missing folder cleanly with zero leftover probe files
            nested = os.path.join(tmp, "PC2_Exports", "2026", "Nov")
            self.assertFalse(os.path.exists(nested))
            ok, resolved, err = g.ensure_output_folder_writable(nested, base_dir=tmp)
            self.assertTrue(ok)
            self.assertEqual(err, "")
            self.assertTrue(os.path.isdir(resolved))
            self.assertEqual(os.listdir(resolved), [])

            # 2. Rejects empty path
            ok_empty, _, err_empty = g.ensure_output_folder_writable("", base_dir=tmp)
            self.assertFalse(ok_empty)
            self.assertIn("non-empty", err_empty)

            # 3. Rejects path pointing to an existing file
            file_path = os.path.join(tmp, "already_a_file.txt")
            with open(file_path, "w", encoding="utf-8") as f:
                f.write("data")
            ok_file, _, err_file = g.ensure_output_folder_writable(file_path, base_dir=tmp)
            self.assertFalse(ok_file)
            self.assertIn("existing file", err_file)

            # 4. Rejects unavailable drive letter on another PC
            real_exists = os.path.exists
            with mock.patch.object(
                g.os.path,
                "exists",
                side_effect=lambda p: False if str(p).upper().startswith("Q:\\") else real_exists(p),
            ):
                ok_drive, _, err_drive = g.ensure_output_folder_writable(r"Q:\MissingShare\GL Data", base_dir=tmp)
            self.assertFalse(ok_drive)
            self.assertIn("Q:", err_drive)

            # 5. Rejects unwritable directory (PermissionError on probe file)
            with mock.patch("builtins.open", side_effect=PermissionError("Access denied")):
                ok_perm, _, err_perm = g.ensure_output_folder_writable(tmp, base_dir=tmp)
            self.assertFalse(ok_perm)
            self.assertIn("not creatable or writable", err_perm)

    def test_preflight_validation_checks_and_start_run_guards(self):
        with open(os.path.join(BASE_DIR, "config.example.json"), "r", encoding="utf-8") as f:
            base_cfg = json.load(f)

        unlogged_closed = {
            "running": False,
            "logged_in": False,
            "period_set": False,
            "not_responding": False,
            "title": "",
            "hwnd": None,
        }
        already_logged_in = {
            "running": True,
            "logged_in": True,
            "period_set": True,
            "not_responding": False,
            "title": "ERP Desktop App [01 - ExampleCorp] [Nov-2026]",
            "hwnd": 777,
        }

        with tempfile.TemporaryDirectory() as tmp:
            temp_cfg_path = os.path.join(tmp, "grabber_config.json")
            missing_out = os.path.join(tmp, "FreshPCExports")
            cfg = copy.deepcopy(base_cfg) if "copy" in globals() else json.loads(json.dumps(base_cfg))
            cfg["output_folder"] = missing_out
            cfg["run_batch_mode"] = True
            cfg["launch_if_missing"] = False
            with open(temp_cfg_path, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2)

            # 1. Pure preflight checks:
            # - Missing password when login steps are active fails
            errs_pw, _ = g.run_preflight_checks(
                cfg,
                credentials={"username": "demo_user", "password": ""},
                erp_state=unlogged_closed,
                require_username=True,
                base_dir=tmp,
            )
            self.assertTrue(any("Password is required" in e for e in errs_pw))

            # - Same config with blank password passes when ERP is already logged in
            errs_logged, resolved_out = g.run_preflight_checks(
                cfg,
                credentials={"username": "demo_user", "password": ""},
                erp_state=already_logged_in,
                require_username=True,
                base_dir=tmp,
            )
            self.assertEqual(errs_logged, [])
            self.assertTrue(os.path.isdir(resolved_out))

            # - Zero enabled batch jobs fails
            no_jobs_cfg = json.loads(json.dumps(cfg))
            for j in no_jobs_cfg["batch_jobs"]:
                j["enabled"] = False
            errs_jobs, _ = g.run_preflight_checks(
                no_jobs_cfg,
                credentials={"username": "demo_user", "password": "pw"},
                erp_state=already_logged_in,
                require_username=True,
                base_dir=tmp,
            )
            self.assertTrue(any("at least one enabled job" in e for e in errs_jobs))

            # - Inaccessible app_path when launch_if_missing=True and ERP is closed fails; passes when ERP is running
            missing_app_cfg = json.loads(json.dumps(cfg))
            missing_app_cfg["launch_if_missing"] = True
            missing_app_cfg["app_path"] = os.path.join(tmp, "NoSuchApp", "AccountingMirror.exe")
            errs_app, _ = g.run_preflight_checks(
                missing_app_cfg,
                credentials={"username": "demo_user", "password": "pw"},
                erp_state=unlogged_closed,
                require_username=True,
                base_dir=tmp,
            )
            self.assertTrue(any("app_path" in e and "not accessible" in e for e in errs_app))

            errs_app_running, _ = g.run_preflight_checks(
                missing_app_cfg,
                credentials={"username": "demo_user", "password": "pw"},
                erp_state=already_logged_in,
                require_username=True,
                base_dir=tmp,
            )
            self.assertEqual(errs_app_running, [])

            # 2. Live Tk start_run preflight integration:
            fresh_dir = os.path.join(tmp, "BrandNewOnStartRun")
            self.assertFalse(os.path.exists(fresh_dir))
            root = tk.Tk()
            root.withdraw()
            try:
                app = g.GrabberMonitorGUI(root)
                app.load_config_file(temp_cfg_path, default_all_batch_enabled=True)
                app.var_out.set(fresh_dir)

                # Fail case A: missing username + missing password blocks start_run and shows error pop-up
                app.var_username.set("")
                app.var_password.set("")
                with mock.patch.dict(os.environ, {"ERP_USERNAME": "", "ERP_PASSWORD": ""}), \
                     mock.patch.object(g, "detect_erp_state", return_value=unlogged_closed), \
                     mock.patch.object(g.messagebox, "showerror") as mock_err, \
                     mock.patch.object(g.threading, "Thread") as mock_thread:
                    app.start_run()
                    app._drain_ui_queue()
                    root.update_idletasks()
                mock_thread.assert_not_called()
                mock_err.assert_called_once()
                err_title, err_body = mock_err.call_args[0]
                self.assertEqual(err_title, "Pre-Flight Check Failed")
                self.assertIn("Username is required", err_body)
                self.assertIn("Password is required", err_body)
                log_txt = app.txt_log.get("1.0", "end")
                self.assertIn("Pre-flight ERROR:", log_txt)

                # Fail case B: all batch jobs unticked blocks start_run
                app.var_username.set("demo_user")
                app.var_password.set("SecretPass!")
                app.clear_all_batch_jobs()
                with mock.patch.object(g, "detect_erp_state", return_value=unlogged_closed), \
                     mock.patch.object(g.messagebox, "showerror") as mock_err_jobs, \
                     mock.patch.object(g.threading, "Thread") as mock_thread_jobs:
                    app.start_run()
                    app._drain_ui_queue()
                    root.update_idletasks()
                mock_thread_jobs.assert_not_called()
                mock_err_jobs.assert_called_once()
                self.assertIn("at least one enabled job", mock_err_jobs.call_args[0][1])

                # Pass case: re-tick all jobs -> preflight auto-creates fresh_dir, saves config without secret, and launches worker
                app.select_all_batch_jobs()
                fake_worker = mock.MagicMock()
                with mock.patch.object(g, "detect_erp_state", return_value=unlogged_closed), \
                     mock.patch.object(g.messagebox, "showerror") as mock_err_ok, \
                     mock.patch.object(g.threading, "Thread", return_value=fake_worker):
                    app.start_run()
                    app._drain_ui_queue()
                    root.update_idletasks()
                mock_err_ok.assert_not_called()
                fake_worker.start.assert_called_once()
                self.assertTrue(os.path.isdir(fresh_dir))
            finally:
                root.destroy()

            with open(temp_cfg_path, "r", encoding="utf-8") as f:
                saved_raw = f.read()
            self.assertNotIn("SecretPass!", saved_raw)
            self.assertEqual([j["enabled"] for j in json.loads(saved_raw)["batch_jobs"]], [True] * 9)


class TestDpiAwarenessAndPostRunSummary(unittest.TestCase):
    def test_enable_dpi_awareness_fallback_chain_and_non_windows_safety(self):
        self.assertIn(
            g.DPI_AWARENESS_MODE,
            ("per_monitor_v2", "per_monitor", "system", "already_set", "unsupported"),
        )
        if os.name == "nt":
            self.assertNotEqual(g.DPI_AWARENESS_MODE, "unsupported")

        from types import SimpleNamespace

        # 1. Non-Windows host returns 'unsupported' cleanly without invoking Win32 APIs
        untouched_u32 = mock.MagicMock()
        self.assertEqual(
            g.enable_dpi_awareness(force=True, _os_name="posix", _user32=untouched_u32, _shcore=None),
            "unsupported",
        )
        untouched_u32.SetProcessDpiAwarenessContext.assert_not_called()

        # 2. Tier 1: SetProcessDpiAwarenessContext(-4) succeeds -> per_monitor_v2
        seen_ctx: list[int | None] = []

        def _ctx_ok(ctx_ptr):
            seen_ctx.append(ctx_ptr.value)
            return True

        u32_tier1 = SimpleNamespace(SetProcessDpiAwarenessContext=_ctx_ok)
        self.assertEqual(
            g.enable_dpi_awareness(force=True, _os_name="nt", _user32=u32_tier1, _shcore=None),
            "per_monitor_v2",
        )
        self.assertEqual(seen_ctx, [g.ctypes.c_void_p(g._DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2).value])

        # 3. Tier 2: Context API fails -> shcore.SetProcessDpiAwareness(2) returns 0 -> per_monitor
        u32_fail_ctx = SimpleNamespace(
            SetProcessDpiAwarenessContext=lambda _c: False,
            SetProcessDPIAware=lambda: True,
        )
        sh_calls: list[int] = []

        def _sh_pm(lvl):
            sh_calls.append(lvl)
            return 0

        sh_tier2 = SimpleNamespace(SetProcessDpiAwareness=_sh_pm)
        self.assertEqual(
            g.enable_dpi_awareness(force=True, _os_name="nt", _user32=u32_fail_ctx, _shcore=sh_tier2),
            "per_monitor",
        )
        self.assertEqual(sh_calls, [2])

        # 4. Tier 2 E_ACCESSDENIED (both signed and unsigned HRESULT) -> already_set
        for access_denied in (-2147024891, 0x80070005):
            sh_denied = SimpleNamespace(SetProcessDpiAwareness=lambda _lvl, code=access_denied: code)
            self.assertEqual(
                g.enable_dpi_awareness(force=True, _os_name="nt", _user32=u32_fail_ctx, _shcore=sh_denied),
                "already_set",
            )

        # 5. Tier 2 falls back from PER_MONITOR(2) error to SYSTEM(1) == 0 -> system
        sh_sys = SimpleNamespace(SetProcessDpiAwareness=lambda lvl: 1 if lvl == 2 else 0)
        self.assertEqual(
            g.enable_dpi_awareness(force=True, _os_name="nt", _user32=u32_fail_ctx, _shcore=sh_sys),
            "system",
        )

        # 6. Tier 3: shcore unavailable -> user32.SetProcessDPIAware() -> system
        u32_legacy = SimpleNamespace(SetProcessDPIAware=lambda: 1)
        self.assertEqual(
            g.enable_dpi_awareness(force=True, _os_name="nt", _user32=u32_legacy, _shcore=None),
            "system",
        )

        # 7. All APIs raising OSError / missing -> safe 'unsupported' without raising
        u32_boom = SimpleNamespace(
            SetProcessDpiAwarenessContext=mock.MagicMock(side_effect=OSError("bad context")),
            SetProcessDPIAware=mock.MagicMock(side_effect=OSError("bad legacy")),
        )
        sh_boom = SimpleNamespace(
            SetProcessDpiAwareness=mock.MagicMock(side_effect=OSError("bad shcore")),
        )
        self.assertEqual(
            g.enable_dpi_awareness(force=True, _os_name="nt", _user32=u32_boom, _shcore=sh_boom),
            "unsupported",
        )
        self.assertEqual(
            g.enable_dpi_awareness(force=True, _os_name="nt", _user32=None, _shcore=None),
            "unsupported",
        )

        # 8. get_display_dpi_info scale calculation & safe fallback
        info_125 = g.get_display_dpi_info(_os_name="nt", _user32=SimpleNamespace(GetDpiForSystem=lambda: 120))
        self.assertEqual((info_125["dpi"], info_125["scale_pct"]), (120, 125))
        info_150 = g.get_display_dpi_info(_os_name="nt", _user32=SimpleNamespace(GetDpiForSystem=lambda: 144))
        self.assertEqual((info_150["dpi"], info_150["scale_pct"]), (144, 150))
        info_posix = g.get_display_dpi_info(_os_name="posix", _user32=SimpleNamespace(GetDpiForSystem=lambda: 144))
        self.assertEqual((info_posix["dpi"], info_posix["scale_pct"]), (96, 100))
        info_err = g.get_display_dpi_info(
            _os_name="nt",
            _user32=SimpleNamespace(GetDpiForSystem=mock.MagicMock(side_effect=OSError("fail"))),
        )
        self.assertEqual((info_err["dpi"], info_err["scale_pct"]), (96, 100))

    def test_format_file_size_and_collect_run_exported_files_reconciliation(self):
        self.assertEqual(g.format_file_size(None), "")
        self.assertEqual(g.format_file_size(0), "0 B")
        self.assertEqual(g.format_file_size(512), "512 B")
        self.assertEqual(g.format_file_size(1023), "1,023 B")
        self.assertEqual(g.format_file_size(1536), "1.5 KB")
        self.assertEqual(g.format_file_size(2 * 1024 * 1024), "2.00 MB")

        with tempfile.TemporaryDirectory() as tmp:
            legacy_path = os.path.join(tmp, "Legacy_Old.xls")
            overwritten_path = os.path.join(tmp, SOP_EXPORTS[0])
            with open(legacy_path, "wb") as f:
                f.write(b"LEGACY-12345")
            with open(overwritten_path, "wb") as f:
                f.write(b"OLD")
            old_ts = time.time() - 120.0
            os.utime(legacy_path, (old_ts, old_ts))
            os.utime(overwritten_path, (old_ts, old_ts))

            run_start_snap = g.snapshot_folder_files(tmp)

            # Overwrite first SOP file with larger payload and write remaining 8 SOP files
            expected_sizes: dict[str, int] = {}
            for idx, fname in enumerate(SOP_EXPORTS):
                size_val = 900 + idx * 400
                with open(os.path.join(tmp, fname), "wb") as f:
                    f.write(b"X" * size_val)
                expected_sizes[fname] = size_val

            # Write noise files that must NEVER be counted as exported reports
            with open(os.path.join(tmp, f"~${SOP_EXPORTS[0]}"), "wb") as f:
                f.write(b"LOCK")
            with open(os.path.join(tmp, "Empty.xls"), "wb") as f:
                f.write(b"")
            with open(os.path.join(tmp, "notes.txt"), "w", encoding="utf-8") as f:
                f.write("ignore me")

            # Partial verified list still reconciles to all 9 SOP files in exact order
            reconciled_partial = g.collect_run_exported_files(
                tmp,
                run_start_snap,
                verified_files_ordered=SOP_EXPORTS[:2],
                expected_files_ordered=SOP_EXPORTS,
            )
            self.assertEqual(
                reconciled_partial,
                [(fname, expected_sizes[fname]) for fname in SOP_EXPORTS],
            )

            # Empty verified list (e.g. verify_save_file=False) also recovers all 9 exports in job order
            reconciled_empty = g.collect_run_exported_files(
                tmp,
                run_start_snap,
                verified_files_ordered=[],
                expected_files_ordered=SOP_EXPORTS,
            )
            self.assertEqual(reconciled_empty, reconciled_partial)

            # Any extra unexpected .xls created during the run is appended cleanly after ordered jobs
            extra_path = os.path.join(tmp, "Extra_Adhoc.xls")
            with open(extra_path, "wb") as f:
                f.write(b"EXTRA123")
            reconciled_plus_extra = g.collect_run_exported_files(
                tmp,
                run_start_snap,
                verified_files_ordered=[],
                expected_files_ordered=SOP_EXPORTS,
            )
            self.assertEqual(len(reconciled_plus_extra), 10)
            self.assertEqual(reconciled_plus_extra[-1], ("Extra_Adhoc.xls", 8))

            # Pop-up formatter renders job count, individual file sizes, and total size
            pctx = g.compute_period_context(2026, 11)
            msg = g.format_completion_popup_message(
                pctx,
                tmp,
                reconciled_empty,
                run_batch_mode=True,
                expected_job_count=9,
            )
            self.assertIn("Batch Jobs Completed: 9/9", msg)
            self.assertIn("Exported Files (9):", msg)
            for idx, (fname, sz) in enumerate(reconciled_empty, 1):
                self.assertIn(f"  {idx}. {fname} ({g.format_file_size(sz)})", msg)
            self.assertIn(f"Total Size: {g.format_file_size(sum(expected_sizes.values()))}", msg)

            # Plain string list remains backward-compatible
            legacy_msg = g.format_completion_popup_message(pctx, tmp, ["A.xls", "B.xls"], run_batch_mode=False)
            self.assertIn("Exported Files (2):", legacy_msg)
            self.assertIn("  1. A.xls", legacy_msg)
            self.assertIn("  2. B.xls", legacy_msg)

    def test_batch_run_with_verify_save_disabled_still_reports_all_9_exported_files_and_sizes(self):
        with tempfile.TemporaryDirectory() as tmp:
            pre_existing = os.path.join(tmp, "PreExistingUntouched.xls")
            with open(pre_existing, "wb") as f:
                f.write(b"UNTOUCHED-OLD")
            old_ts = time.time() - 60.0
            os.utime(pre_existing, (old_ts, old_ts))

            helper = TestBatchExecution()
            cfg = helper._make_9_job_routing_cfg(tmp)
            cfg["verify_save_file"] = False
            for tpl_key in ("by_business", "sub_business_wise", "group_cash_flow"):
                for st in cfg["report_templates"][tpl_key]:
                    st.pop("verify_export", None)

            gui = make_headless_gui()
            clip_copied: list[str] = []
            valid_stems = {os.path.splitext(fn)[0]: idx for idx, fn in enumerate(SOP_EXPORTS, 1)}
            written_sizes: dict[str, int] = {}

            def _write_sized_xls_on_enter(k):
                if k == "enter" and clip_copied:
                    last = clip_copied[-1]
                    if last in valid_stems:
                        payload_size = 750 + valid_stems[last] * 300
                        fname = f"{last}.xls"
                        with open(os.path.join(tmp, fname), "wb") as xf:
                            xf.write(b"Z" * payload_size)
                        written_sizes[fname] = payload_size

            with mock.patch.object(g, "detect_erp_state", return_value={"running": False, "logged_in": False, "period_set": False, "not_responding": False, "title": "", "hwnd": None}), \
                 mock.patch.object(g, "focus_window_by_regex", return_value=None), \
                 mock.patch.object(g, "find_matching_window", return_value=None), \
                 mock.patch.object(gui, "wait_for_window", side_effect=lambda exp, *_a, **_k: (111, exp)), \
                 mock.patch.object(g.pyautogui, "write"), \
                 mock.patch.object(g.pyperclip, "copy", side_effect=lambda s: clip_copied.append(s)), \
                 mock.patch.object(g.pyautogui, "press", side_effect=_write_sized_xls_on_enter), \
                 mock.patch.object(g.pyautogui, "hotkey"), \
                 mock.patch.object(g.messagebox, "showinfo") as mock_info, \
                 mock.patch.object(g.messagebox, "showerror") as mock_err:
                gui.run_guarded(cfg, credentials={"username": "demo_user", "password": "pw"})

            mock_err.assert_not_called()
            mock_info.assert_called_once()
            title, body = mock_info.call_args[0]
            self.assertEqual(title, "Cash Flow Grabber — Run Completed")
            self.assertIn("Batch Jobs Completed: 9/9", body)
            self.assertIn("Exported Files (9):", body)
            self.assertNotIn("PreExistingUntouched.xls", body)
            total_sz = sum(written_sizes.values())
            self.assertIn(f"Total Size: {g.format_file_size(total_sz)}", body)
            for idx, fname in enumerate(SOP_EXPORTS, 1):
                self.assertIn(f"  {idx}. {fname} ({g.format_file_size(written_sizes[fname])})", body)

            log_text = "\n".join(gui.logs)
            self.assertIn("Display DPI:", log_text)
            self.assertIn("Guarded workflow completed successfully.", log_text)
            self.assertIn(
                f"Export Summary: 9 file(s) ({g.format_file_size(total_sz)} total) in {tmp}:",
                log_text,
            )
            for idx, fname in enumerate(SOP_EXPORTS, 1):
                self.assertIn(f"  {idx}. {fname} ({g.format_file_size(written_sizes[fname])})", log_text)


if __name__ == "__main__":
    unittest.main()
