import os
import tempfile
import unittest
from copy import deepcopy
from pathlib import Path
from unittest.mock import patch

import app
import project_storage


class DesktopBillingTests(unittest.TestCase):
    def setUp(self):
        self.workspace = tempfile.TemporaryDirectory()
        self.addCleanup(self.workspace.cleanup)
        environment = patch.dict(os.environ, {"LOCALAPPDATA": self.workspace.name})
        environment.start()
        self.addCleanup(environment.stop)
        self.desktop = app.App()
        self.desktop.withdraw()
        self.addCleanup(self.desktop.destroy)
        self.addCleanup(self.desktop.diagnostics.logger.handlers[0].close)
        self.desktop.base_vars["year"].set("2026")
        self.desktop.apply_base()
        self.path = Path(self.workspace.name) / "Test.vhp"
        self.desktop.write_project_file(self.path, self.desktop.data)
        self.desktop.load_json_path(self.path)

    @staticmethod
    def entry(date, status=app.ENTRY_STATUS_BILLABLE):
        return app.normalize_month_entry({"date": date, "status": status, "budget_hours": 2.0, "budget_cost": 23.0})

    def add_entry(self, date="01.01.2026"):
        months = self.desktop.current_months()
        before = deepcopy(months)
        months["Januar"].append(self.entry(date))
        return before

    def read_rows(self):
        data = self.desktop.read_project_file(self.path)
        return data["customers"][data["current_customer_id"]]["months"]["Januar"]

    def test_save_automatically_reopens_with_new_entry(self):
        before = self.add_entry()
        self.assertTrue(self.desktop.persist_month_changes(before))
        self.assertEqual(self.read_rows(), [self.entry("01.01.2026")])

    def test_replace_failure_rolls_back_without_corrupting_saved_file(self):
        original = self.path.read_bytes()
        before = self.add_entry()
        with patch.object(project_storage.os, "replace", side_effect=PermissionError("sensitive-test-marker")), patch.object(app.messagebox, "askretrycancel", return_value=False):
            self.assertFalse(self.desktop.persist_month_changes(before))
        self.assertEqual(self.path.read_bytes(), original)
        self.assertEqual(self.desktop.current_months(), before)
        self.assertFalse(list(self.path.parent.glob("*.tmp")))
        log = (self.desktop.diagnostics.directory / "programm.log").read_text(encoding="utf-8")
        self.assertIn("PermissionError", log)
        self.assertNotIn("sensitive-test-marker", log)
        self.assertNotIn(str(self.path), log)

    def test_retry_after_write_failure_saves_exactly_once(self):
        before = self.add_entry()
        real_replace = project_storage.os.replace

        def retry_replace(temp_file, project_file):
            if not getattr(retry_replace, "failed", False):
                retry_replace.failed = True
                raise PermissionError("simulated write error")
            return real_replace(temp_file, project_file)

        with patch.object(project_storage.os, "replace", side_effect=retry_replace), patch.object(app.messagebox, "askretrycancel", return_value=True) as retry:
            self.assertTrue(self.desktop.persist_month_changes(before))
        retry.assert_called_once()
        self.assertEqual(self.read_rows(), [self.entry("01.01.2026")])

    def test_stale_window_cannot_overwrite_saved_file(self):
        original = self.path.read_bytes()
        self.path.write_bytes(original + b"\n")
        before = self.add_entry()
        with patch.object(app.messagebox, "showwarning") as warning:
            self.assertFalse(self.desktop.persist_month_changes(before))
        warning.assert_called_once()
        self.assertEqual(self.path.read_bytes(), original + b"\n")
        self.assertEqual(self.desktop.current_months(), before)

    def test_quarter_tab_between_month_and_year_with_matching_entries(self):
        tab_names = [self.desktop.main_tabs.tab(tab, "text") for tab in self.desktop.main_tabs.tabs()]
        index = tab_names.index("Quartalsabrechnungen")
        self.assertEqual(tab_names[index - 1:index + 2], ["Monate", "Quartalsabrechnungen", "Jahresübersicht"])
        months = self.desktop.current_months()
        months["März"] = [self.entry("31.03.2026"), self.entry("30.03.2026", app.ENTRY_STATUS_HOSPITAL)]
        months["April"] = [self.entry("01.04.2026")]
        self.desktop.quarter_var.set(1)
        self.desktop.refresh_quarter()
        shown = self.desktop.quarter_tree.get_children()
        self.assertEqual(len(shown), 1)
        self.assertEqual(self.desktop.quarter_tree.item(shown[0], "values")[0], "31.03.2026")
        self.desktop.quarter_var.set(2)
        self.desktop.refresh_quarter()
        shown = self.desktop.quarter_tree.get_children()
        self.assertEqual(len(shown), 1)
        self.assertEqual(self.desktop.quarter_tree.item(shown[0], "values")[0], "01.04.2026")
