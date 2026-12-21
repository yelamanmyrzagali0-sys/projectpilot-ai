"""AppTest coverage for sidebar navigation and the compact home page."""
from __future__ import annotations

import unittest
from pathlib import Path

from streamlit.testing.v1 import AppTest

import app


APP_PATH = Path(__file__).resolve().parents[1] / "app.py"


class NavigationAppTests(unittest.TestCase):
    def open_sidebar_section(self, at: AppTest, section: str) -> None:
        buttons = [
            button for button in at.sidebar.button if button.label == section
        ]
        self.assertEqual(len(buttons), 1, section)
        buttons[0].click().run()

    def test_each_section_opens_without_exception(self) -> None:
        for section in app.SECTION_OPTIONS:
            with self.subTest(section=section):
                at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
                self.open_sidebar_section(at, section)
                self.assertEqual(at.session_state.active_section, section)
                self.assertFalse([item.message for item in at.exception])

    def test_home_keeps_only_main_data_and_opens_tasks(self) -> None:
        at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
        page_markdown = "\n".join(item.value for item in at.markdown)
        self.assertNotIn("Быстрый старт", page_markdown)
        self.assertNotIn("Как начать за 3 шага", page_markdown)
        task_buttons = [button for button in at.button if button.label == "Все задачи"]
        self.assertEqual(len(task_buttons), 1)
        task_buttons[0].click().run()
        self.assertEqual(at.session_state.active_section, app.TASKS_SECTION)
        self.assertFalse([item.message for item in at.exception])

    def test_tasks_board_uses_renamed_status(self) -> None:
        at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
        self.open_sidebar_section(at, app.TASKS_SECTION)
        page_markdown = "\n".join(item.value for item in at.markdown)
        self.assertIn("К выполнению ·", page_markdown)
        self.assertNotIn("Бэклог ·", page_markdown)
        self.assertFalse([item.message for item in at.exception])

    def test_assistant_action_buttons_work_without_field_blur(self) -> None:
        at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
        self.open_sidebar_section(at, app.AI_ASSISTANT_SECTION)
        answer_button = next(
            button for button in at.button if button.label == "Найти ответ"
        )
        self.assertFalse(answer_button.disabled)

        at.segmented_control[0].set_value("Smart Commands").run()
        command_button = next(
            button for button in at.button if button.label == "Выполнить команду"
        )
        self.assertFalse(command_button.disabled)
        self.assertFalse([item.message for item in at.exception])


if __name__ == "__main__":
    unittest.main()
