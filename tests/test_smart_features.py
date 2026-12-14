"""Coverage for Smart Commands, material routing, and source locators."""
from __future__ import annotations

import unittest
from datetime import date

import app


class MaterialRoutingTests(unittest.TestCase):
    def test_routes_by_file_type_and_name(self) -> None:
        self.assertEqual(app.infer_material_category("plan_floor.png"), app.DRAWING_SECTION)
        self.assertEqual(
            app.infer_material_category("Регламент_КТ1.pdf"),
            app.KNOWLEDGE_CATEGORY,
        )
        self.assertEqual(
            app.infer_material_category("Техническое_задание.docx"),
            app.DOCUMENT_SECTION,
        )


class DueDateParsingTests(unittest.TestCase):
    def test_relative_and_weekday_dates(self) -> None:
        monday = date(2026, 12, 14)
        self.assertEqual(app.parse_due_date_phrase("срок сегодня", monday), monday)
        self.assertEqual(
            app.parse_due_date_phrase("срок завтра", monday),
            date(2026, 12, 15),
        )
        self.assertEqual(
            app.parse_due_date_phrase("перенеси на пятницу", monday),
            date(2026, 12, 18),
        )


class SmartCommandParsingTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tasks = [
            {
                "id": "T-001",
                "title": "Проверить техническое задание",
                "owner": "Аналитик",
                "module": "Документы",
                "status": "В работе",
                "priority": "Высокий",
                "due_date": "2026-12-15",
            },
            {
                "id": "T-002",
                "title": "Подготовить презентацию",
                "owner": "Дизайнер",
                "module": "Защита",
                "status": "Задачи",
                "priority": "Средний",
                "due_date": "2026-12-18",
            },
        ]

    def test_creates_task_with_priority_and_due_date(self) -> None:
        parsed = app.parse_smart_command(
            "Создай задачу: проверить раздел риски, срок завтра, приоритет высокий",
            self.tasks,
            today=date(2026, 12, 14),
        )
        self.assertEqual(parsed["action"], "create_task")
        self.assertEqual(parsed["priority"], "Высокий")
        self.assertEqual(parsed["due_date"], "2026-12-15")
        self.assertIn("проверить раздел риски", parsed["title"])

    def test_reschedule_requires_confirmation(self) -> None:
        parsed = app.parse_smart_command(
            "Перенеси T-001 на пятницу",
            self.tasks,
            today=date(2026, 12, 14),
        )
        self.assertEqual(parsed["action"], "reschedule_task")
        self.assertTrue(parsed["needs_confirmation"])
        self.assertEqual(parsed["due_date"], "2026-12-18")

    def test_split_extracts_subtasks(self) -> None:
        parsed = app.parse_smart_command(
            "Разбей T-002 на подзадачи: собрать материалы; проверить дизайн",
            self.tasks,
            today=date(2026, 12, 14),
        )
        self.assertEqual(parsed["action"], "split_task")
        self.assertEqual(
            parsed["subtasks"],
            ["собрать материалы", "проверить дизайн"],
        )

    def test_task_edit_commands_require_confirmation(self) -> None:
        cases = {
            "Переименуй T-002 в Финальная презентация": (
                "rename_task",
                "Финальная презентация",
            ),
            "Назначь ответственным T-002: Анна": ("change_owner", "Анна"),
            "Переведи T-001 в Готово": ("change_status", "Готово"),
            "Удали T-002": ("delete_task", None),
        }
        for command, (action, value) in cases.items():
            with self.subTest(command=command):
                parsed = app.parse_smart_command(command, self.tasks)
                self.assertEqual(parsed["action"], action)
                self.assertTrue(parsed["needs_confirmation"])
                if value is not None:
                    key = "owner" if action == "change_owner" else (
                        "status" if action == "change_status" else "title"
                    )
                    self.assertEqual(parsed[key], value)

    def test_read_only_commands(self) -> None:
        self.assertEqual(
            app.parse_smart_command(
                "Что мне нужно сделать сегодня?",
                self.tasks,
                today=date(2026, 12, 14),
            )["action"],
            "plan_today",
        )
        self.assertEqual(
            app.parse_smart_command(
                "Покажи прогресс проекта",
                self.tasks,
                today=date(2026, 12, 14),
            )["action"],
            "progress",
        )
        self.assertEqual(
            app.parse_smart_command(
                "Напомни о просроченных задачах",
                self.tasks,
                today=date(2026, 12, 14),
            )["action"],
            "reminders",
        )
        self.assertEqual(
            app.parse_smart_command(
                "Покажи ошибки проекта",
                self.tasks,
                today=date(2026, 12, 14),
            )["action"],
            "find_errors",
        )
        self.assertEqual(
            app.parse_smart_command(
                "Изучи документ",
                self.tasks,
                today=date(2026, 12, 14),
            )["action"],
            "study_document",
        )
        self.assertEqual(
            app.parse_smart_command(
                "Объясни тему паспорт команды",
                self.tasks,
                today=date(2026, 12, 14),
            )["topic"],
            "тему паспорт команды",
        )


class KnowledgeSourceTests(unittest.TestCase):
    def test_finds_marked_pdf_page(self) -> None:
        content = (
            "[Страница 1]\nОбщие сведения.\n\n"
            "[Страница 2]\nПаспорт команды и состав участников.\n"
        )
        self.assertEqual(
            app.knowledge_source_page(content, "Что входит в паспорт команды?"),
            2,
        )
        self.assertIsNone(app.knowledge_source_page(content, "Неизвестный термин"))


if __name__ == "__main__":
    unittest.main()
