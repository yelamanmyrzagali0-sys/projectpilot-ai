"""AppTest coverage for top-level navigation and the home quick start."""
from __future__ import annotations

import unittest
from pathlib import Path

from streamlit.testing.v1 import AppTest

import app


APP_PATH = Path(__file__).resolve().parents[1] / "app.py"


class NavigationAppTests(unittest.TestCase):
    def test_each_section_opens_without_exception(self) -> None:
        for section in app.SECTION_OPTIONS:
            with self.subTest(section=section):
                at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
                at.segmented_control[0].set_value(section).run()
                self.assertEqual(at.session_state.active_section, section)
                self.assertFalse([item.message for item in at.exception])

    def test_quick_start_opens_documents(self) -> None:
        at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
        quick_buttons = [button for button in at.button if button.label == "Открыть"]
        self.assertEqual(len(quick_buttons), 5)
        quick_buttons[0].click().run()
        self.assertEqual(at.session_state.active_section, app.DOCUMENT_SECTION)
        self.assertFalse([item.message for item in at.exception])

    def test_tasks_board_uses_renamed_status(self) -> None:
        at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
        at.segmented_control[0].set_value(app.TASKS_SECTION).run()
        page_markdown = "\n".join(item.value for item in at.markdown)
        self.assertIn("Задачи ·", page_markdown)
        self.assertNotIn("Бэклог ·", page_markdown)
        self.assertFalse([item.message for item in at.exception])


if __name__ == "__main__":
    unittest.main()
