from __future__ import annotations

import unittest
from datetime import date, timedelta

import app
from offline import block_network, unblock_network


def setUpModule() -> None:
    block_network()


def tearDownModule() -> None:
    unblock_network()


class CredentialValidationTests(unittest.TestCase):
    @staticmethod
    def cloud_config(api_key: str) -> app.LLMConfig:
        return app.LLMConfig(
            mode="cloud",
            provider="OpenAI",
            model="test-model",
            api_key=api_key,
            endpoint="",
            temperature=0.2,
            max_tokens=800,
        )

    def test_valid_cloud_key(self) -> None:
        config = self.cloud_config("sk-test-123")
        self.assertTrue(app.llm_ready(config))
        self.assertEqual(app.llm_config_issue(config), "")

    def test_missing_cloud_key(self) -> None:
        config = self.cloud_config("")
        self.assertFalse(app.llm_ready(config))
        self.assertIn("API-ключ", app.llm_config_issue(config))

    def test_cyrillic_cloud_key_is_rejected(self) -> None:
        config = self.cloud_config("sk-тест")
        self.assertFalse(app.llm_ready(config))
        self.assertIn("кириллицу", app.llm_config_issue(config))

    def test_internal_space_is_rejected(self) -> None:
        config = self.cloud_config("sk-test 123")
        self.assertFalse(app.llm_ready(config))
        self.assertIn("пробелы", app.llm_config_issue(config))

    def test_wrong_prefix_is_rejected(self) -> None:
        config = self.cloud_config("test-key-123")
        self.assertFalse(app.llm_ready(config))
        self.assertIn("sk-", app.llm_config_issue(config))

    def test_local_config_requires_endpoint(self) -> None:
        config = app.LLMConfig(
            mode="local",
            provider="Ollama",
            model="qwen",
            api_key="",
            endpoint="",
            temperature=0.2,
            max_tokens=800,
        )
        self.assertFalse(app.llm_ready(config))
        self.assertIn("Ollama", app.llm_config_issue(config))


class JsonParsingTests(unittest.TestCase):
    def test_plain_json(self) -> None:
        self.assertEqual(app.parse_json_object('{"ok": true}'), {"ok": True})

    def test_json_code_fence(self) -> None:
        raw = '```json\n{"score": 80}\n```'
        self.assertEqual(app.parse_json_object(raw), {"score": 80})

    def test_json_inside_text(self) -> None:
        raw = 'Результат: {"findings": []}'
        self.assertEqual(app.parse_json_object(raw), {"findings": []})

    def test_invalid_json(self) -> None:
        self.assertIsNone(app.parse_json_object("not json"))


class DocumentLogicTests(unittest.TestCase):
    def test_short_document_is_not_trimmed(self) -> None:
        text, truncated = app.trim_document("Короткий документ")
        self.assertEqual(text, "Короткий документ")
        self.assertFalse(truncated)

    def test_long_document_is_trimmed(self) -> None:
        text = "A" * (app.MAX_DOCUMENT_CHARS + 1000)
        trimmed, truncated = app.trim_document(text)
        self.assertTrue(truncated)
        self.assertIn("СЕРЕДИНА ДОКУМЕНТА СОКРАЩЕНА", trimmed)
        self.assertTrue(trimmed.startswith("A"))
        self.assertTrue(trimmed.endswith("A"))

    def test_heuristic_audit_returns_expected_shape(self) -> None:
        text = (
            "Цель и результат: сократить время проверки. "
            "Целевая аудитория: архитекторы. "
            "Функциональные требования: загрузка документов. "
            "Срок: 30.12.2026. Ответственные: команда. "
            "Критерии приемки: тест. Риски: ограниченное время. "
            "Бюджет: 100000."
        )
        documents = [{"name": "brief.txt", "text": text, "pages": 1, "extension": "txt"}]
        result = app.heuristic_document_audit(text, documents)
        self.assertIn("completeness_score", result)
        self.assertIn("risks", result)
        self.assertIn("recommendations", result)
        self.assertTrue(0 <= result["completeness_score"] <= 100)


class MentorAndCrmTests(unittest.TestCase):
    def test_mentor_normalization_clamps_scores(self) -> None:
        fallback = {
            "overall_score": 50,
            "verdict": "fallback",
            "scores": {key: 5 for key in app.MENTOR_CRITERIA},
            "strengths": [],
            "weaknesses": [],
            "risks": [],
            "mvp_scope": [],
            "next_steps": [],
            "experiment": "",
        }
        result = app.normalize_mentor_result(
            {
                "overall_score": 150,
                "scores": {key: 99 for key in app.MENTOR_CRITERIA},
            },
            fallback,
        )
        self.assertEqual(result["overall_score"], 100)
        self.assertTrue(all(value == 10 for value in result["scores"].values()))

    def test_empty_task_metrics(self) -> None:
        self.assertEqual(app.readiness_metrics([]), (0.0, 0, 0))

    def test_legacy_backlog_status_moves_to_tasks(self) -> None:
        self.assertEqual(app.normalize_task_status("Бэклог"), "К выполнению")
        self.assertEqual(app.normalize_task_status("Задачи"), "К выполнению")
        self.assertEqual(app.normalize_task_status("Готово"), "Готово")

    def test_overdue_task_is_counted(self) -> None:
        tasks = [
            {
                "title": "Просроченная",
                "status": "К выполнению",
                "priority": "Высокий",
                "due_date": (date.today() - timedelta(days=1)).isoformat(),
            }
        ]
        readiness, done, overdue = app.readiness_metrics(tasks)
        self.assertEqual(readiness, 0.0)
        self.assertEqual(done, 0)
        self.assertEqual(overdue, 1)

    def test_assistant_can_mark_one_task_done(self) -> None:
        tasks = [
            {"id": "T-001", "title": "Первая", "status": "В работе"},
            {"id": "T-002", "title": "Вторая", "status": "К выполнению"},
        ]
        updated = app.set_task_status(tasks, "T-001", "Готово")
        self.assertEqual(updated[0]["status"], "Готово")
        self.assertEqual(updated[1]["status"], "К выполнению")
        self.assertEqual(tasks[0]["status"], "В работе")

    def test_assistant_ignores_unknown_task_and_status(self) -> None:
        tasks = [{"id": "T-001", "title": "Первая", "status": "В работе"}]
        self.assertEqual(app.set_task_status(tasks, "T-999", "Готово")[0]["status"], "В работе")
        self.assertEqual(app.set_task_status(tasks, "T-001", "Неизвестно")[0]["status"], "В работе")


class DrawingLogicTests(unittest.TestCase):
    def test_parse_drawing_norms(self) -> None:
        norms = app.parse_drawing_norms(
            "СН РК | 1.1 | Проверить ширину пути | layout,doors_windows"
        )
        self.assertEqual(len(norms), 1)
        self.assertEqual(norms[0]["source"], "СН РК")
        self.assertEqual(norms[0]["clause"], "1.1")
        self.assertEqual(norms[0]["scopes"], {"layout", "doors_windows"})

    def test_invalid_norm_line_is_ignored(self) -> None:
        self.assertEqual(app.parse_drawing_norms("Нет разделителей"), [])

    def test_normalize_bbox_normalized(self) -> None:
        self.assertEqual(app.normalize_bbox([0.1, 0.2, 0.8, 0.9]), [0.1, 0.2, 0.8, 0.9])

    def test_normalize_bbox_percent_coordinates(self) -> None:
        self.assertEqual(app.normalize_bbox([10, 20, 80, 90]), [0.1, 0.2, 0.8, 0.9])

    def test_normalize_bbox_invalid_degenerate_box(self) -> None:
        self.assertIsNone(app.normalize_bbox([0.1, 0.1, 0.1, 0.2]))


class RetrievalTests(unittest.TestCase):
    def test_tokenize_removes_stopwords(self) -> None:
        tokens = app.tokenize("Как подготовить проект для проверки")
        self.assertNotIn("как", tokens)
        self.assertIn("проверк", tokens)


if __name__ == "__main__":
    unittest.main()
