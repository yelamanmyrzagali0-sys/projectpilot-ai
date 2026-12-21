"""Regression coverage for requested release fixes."""
from __future__ import annotations

import ast
import io
import unittest
from datetime import date, timedelta
import json
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import app
from streamlit.testing.v1 import AppTest


PROJECT_ROOT = Path(__file__).resolve().parents[1]


class PdfFontTests(unittest.TestCase):
    def test_bundled_cyrillic_font_builds_pdf(self) -> None:
        font_path = PROJECT_ROOT / "fonts" / "DejaVuSans.ttf"
        self.assertTrue(font_path.is_file())
        config = app.LLMConfig(
            mode="local",
            provider="Ollama",
            model="test-model",
            api_key="",
            endpoint="http://localhost:11434",
            temperature=0.1,
            max_tokens=1800,
        )
        analysis = {
            "score": 75,
            "analysis_failed": False,
            "analysis_mode": "vision_model",
            "check_type": "full",
            "summary": "Проверка чертежа выполнена.",
            "findings": [],
            "counts": {"error": 0, "warning": 0, "ok": 0},
            "limitations": [],
        }
        report = app.build_drawing_pdf(
            analysis=analysis,
            filename="план.pdf",
            page_index=0,
            config=config,
            overlay_image=None,
        )
        self.assertTrue(report.startswith(b"%PDF"))
        self.assertGreater(len(report), 1000)

    def test_pdf_with_bbox_finding_starts_with_pdf_header(self) -> None:
        config = app.LLMConfig(
            mode="local",
            provider="Ollama",
            model="test-model",
            api_key="",
            endpoint="http://localhost:11434",
            temperature=0.1,
            max_tokens=1800,
        )
        analysis = {
            "score": 50,
            "analysis_failed": False,
            "analysis_mode": "vision_model",
            "check_type": "full",
            "summary": "Проверка чертежа выполнена.",
            "findings": [
                {
                    "id": "H-01",
                    "severity": "warning",
                    "title": "Проверка привязки",
                    "observation": "Замечание с координатами.",
                    "evidence": "Размер 1200 мм.",
                    "norm_id": "GENERAL",
                    "source": "Проверка",
                    "clause": "—",
                    "requirement": "Проверить расположение.",
                    "recommendation": "Уточнить привязку.",
                    "confidence": 60,
                    "bbox": [0.1, 0.2, 0.45, 0.6],
                }
            ],
            "counts": {"error": 0, "warning": 1, "ok": 0},
            "limitations": [],
        }
        report = app.build_drawing_pdf(
            analysis=analysis,
            filename="план.pdf",
            page_index=0,
            config=config,
            overlay_image=None,
        )
        self.assertTrue(report.startswith(b"%PDF"))


class AiSettingsRestrictionTests(unittest.TestCase):
    def setUp(self) -> None:
        self.config = app.LLMConfig(
            mode="cloud",
            provider="OpenAI",
            model=app.ALLOWED_MODELS[0],
            api_key="sk-test-0000",
            endpoint="",
            temperature=0.2,
            max_tokens=4000,
        )

    def test_openai_model_is_fixed_to_allowed_model(self) -> None:
        with mock.patch.dict(
            app.os.environ,
            {"OPENAI_MODEL": "gpt-6-luna", "OPENAI_API_KEY": "sk-test-0000"},
            clear=True,
        ), mock.patch.object(app.st, "secrets", {}):
            self.assertEqual(app.ALLOWED_MODELS, ["gpt-4.1-mini"])
            self.assertEqual(app.default_model_for("OpenAI"), "gpt-4.1-mini")

    def test_response_limit_is_capped_at_1800_tokens(self) -> None:
        client = mock.MagicMock()
        client.chat.completions.create.return_value = SimpleNamespace(
            choices=[SimpleNamespace(message=SimpleNamespace(content="ОК"))]
        )
        with mock.patch.object(app, "OpenAI", return_value=client), mock.patch.object(
            app.st, "session_state", {app.AI_CALL_COUNT_KEY: 0}
        ):
            app.call_llm("ping", self.config, max_tokens=5000)
        self.assertEqual(client.chat.completions.create.call_args.kwargs["max_tokens"], 1800)

    def test_session_allows_no_more_than_20_ai_calls(self) -> None:
        client = mock.MagicMock()
        client.chat.completions.create.return_value = SimpleNamespace(
            choices=[SimpleNamespace(message=SimpleNamespace(content="ОК"))]
        )
        state: dict[str, int] = {app.AI_CALL_COUNT_KEY: 0}
        with mock.patch.object(app, "OpenAI", return_value=client), mock.patch.object(
            app.st, "session_state", state
        ):
            for _ in range(app.MAX_AI_CALLS_PER_SESSION):
                app.call_llm("ping", self.config)
            with self.assertRaises(app.LLMError):
                app.call_llm("ping", self.config)
        self.assertEqual(state[app.AI_CALL_COUNT_KEY], 20)


class AiModeTests(unittest.TestCase):
    def test_openai_key_defaults_to_cloud_mode(self) -> None:
        state: dict[str, str] = {}
        app.apply_runtime_defaults(state, {"OpenAI": "sk-test-0000"})
        self.assertEqual(state["ai_mode"], app.RUNTIME_MODE_CLOUD)

    def test_local_mode_is_available_only_when_ollama_responds(self) -> None:
        with mock.patch.object(
            app.requests,
            "get",
            return_value=SimpleNamespace(status_code=200),
        ) as request:
            self.assertTrue(app.ollama_reachable())
        self.assertEqual(request.call_args.args[0], "http://localhost:11434/api/tags")

        with mock.patch.object(
            app.requests,
            "get",
            side_effect=app.requests.ConnectionError("offline"),
        ):
            self.assertFalse(app.ollama_reachable())

    def test_ai_mode_widget_uses_key_without_index(self) -> None:
        settings = mock.MagicMock()
        settings.__enter__.return_value = None
        fake_st = mock.MagicMock()
        fake_st.session_state = {}
        fake_st.popover.return_value = settings
        fake_st.radio.return_value = app.RUNTIME_MODE_CLOUD
        fake_st.slider.side_effect = [0.25, 1800]
        fake_st.selectbox.return_value = "OpenAI"
        fake_st.text_input.return_value = "sk-test-0000"
        fake_st.button.return_value = False
        with mock.patch.object(app, "st", fake_st), mock.patch.object(
            app, "ollama_reachable", return_value=False
        ), mock.patch.object(
            app,
            "configured_cloud_keys",
            return_value={"OpenAI": "sk-test-0000", "Anthropic": ""},
        ):
            app.render_ai_settings()
        self.assertEqual(fake_st.radio.call_args.args[1], [app.RUNTIME_MODE_CLOUD])
        self.assertEqual(fake_st.radio.call_args.kwargs["key"], "ai_mode")
        self.assertNotIn("index", fake_st.radio.call_args.kwargs)


class SmartCommandsTodayTests(unittest.TestCase):
    def run_today(self, tasks: list[dict]) -> str:
        with mock.patch.object(
            app.st,
            "session_state",
            SimpleNamespace(tasks=tasks),
        ):
            result, _ = app.execute_smart_command({"action": "plan_today"})
        return result

    def test_today_includes_only_open_tasks_due_today_or_overdue(self) -> None:
        today = date.today()
        tasks = [
            {
                "id": "T-001",
                "title": "Просроченная задача",
                "status": "В работе",
                "due_date": (today - timedelta(days=1)).isoformat(),
            },
            {
                "id": "T-002",
                "title": "Задача на сегодня",
                "status": "Задачи",
                "due_date": today.isoformat(),
            },
            {
                "id": "T-003",
                "title": "Завершённая задача",
                "status": "Готово",
                "due_date": today.isoformat(),
            },
            {
                "id": "T-004",
                "title": "Будущая задача",
                "status": "В работе",
                "due_date": (today + timedelta(days=2)).isoformat(),
            },
            {
                "id": "T-005",
                "title": "Задача без срока",
                "status": "В работе",
                "due_date": "",
            },
        ]
        result = self.run_today(tasks)
        self.assertIn("Просроченная задача", result)
        self.assertIn("Задача на сегодня", result)
        self.assertNotIn("Завершённая задача", result)
        self.assertNotIn("Будущая задача", result)
        self.assertNotIn("Задача без срока", result)

    def test_empty_today_shows_nearest_future_task(self) -> None:
        today = date.today()
        future_date = today + timedelta(days=3)
        tasks = [
            {
                "id": "T-010",
                "title": "Ближайшая задача",
                "status": "Задачи",
                "due_date": future_date.isoformat(),
            },
            {
                "id": "T-011",
                "title": "Ближайшая завершённая",
                "status": "Готово",
                "due_date": today.isoformat(),
            },
        ]
        result = self.run_today(tasks)
        self.assertEqual(
            result,
            "На сегодня задач нет. Ближайшая: T-010 · Ближайшая задача — "
            f"{future_date.strftime('%d.%m.%Y')}.",
        )


class DrawingLocalizationTests(unittest.TestCase):
    def test_prompt_requires_bbox_or_null_and_non_readable_wording(self) -> None:
        prompt = app.drawing_prompt(
            "full",
            "",
            False,
            1000,
            800,
            app.parse_drawing_norms(app.DEFAULT_DRAWING_NORMS),
        )
        self.assertIn('"bbox": null', prompt)
        self.assertIn("Без привязки к месту", prompt)
        self.assertIn("не обозначены", prompt)
        self.assertNotIn("отсутствуют", prompt.lower())

    def test_report_marks_finding_without_bbox(self) -> None:
        analysis = {
            "check_type": "full",
            "score": 50,
            "drawing_type": "план",
            "scale_detected": False,
            "summary": "Проверка выполнена.",
            "findings": [
                {
                    "id": "H-01",
                    "severity": "warning",
                    "title": "Нечитаемый элемент",
                    "observation": "Элемент не читается.",
                    "evidence": "Не обозначены.",
                    "norm_id": "GENERAL",
                    "source": "Проверка",
                    "clause": "—",
                    "requirement": "",
                    "confidence": 50,
                    "recommendation": "Уточнить.",
                    "bbox": None,
                }
            ],
            "limitations": [],
        }
        config = app.LLMConfig("local", "Ollama", "test", "", "http://localhost:11434", 0.1, 1800)
        report = app.drawing_report_markdown(analysis, "план.png", 0, config)
        self.assertIn("Без привязки к месту", report)


class DrawingNormsTests(unittest.TestCase):
    def test_norms_live_in_json_and_are_marked_demo(self) -> None:
        path = PROJECT_ROOT / "data" / "norms_kz.json"
        self.assertTrue(path.is_file())
        payload = json.loads(path.read_text(encoding="utf-8"))
        self.assertIs(payload["demo"], True)
        self.assertGreaterEqual(len(payload["norms"]), 5)
        self.assertTrue(all(item.get("demo") is True for item in payload["norms"]))
        self.assertTrue(all(item.get("clause") == "—" for item in payload["norms"]))

    def test_drawing_section_shows_demo_norms_badge(self) -> None:
        at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=30).run()
        button = next(item for item in at.sidebar.button if item.label == app.DRAWING_SECTION)
        button.click().run()
        markdown = "\n".join(item.value for item in at.markdown)
        self.assertIn("Демо-нормы", markdown)
        self.assertFalse([item.message for item in at.exception])


class BrandingTests(unittest.TestCase):
    def test_app_uses_projectpilot_brand_only(self) -> None:
        source = (PROJECT_ROOT / "app.py").read_text(encoding="utf-8")
        self.assertNotIn("NormaCheck AI", source)
        at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=30).run()
        self.assertEqual(at.session_state.project_profile["name"], "ProjectPilot AI")


class DetailFixesTests(unittest.TestCase):
    def test_file_count_declension(self) -> None:
        self.assertEqual(app.russian_file_word(1), "файла")
        self.assertEqual(app.russian_file_word(21), "файла")
        self.assertEqual(app.russian_file_word(2), "файлов")
        self.assertEqual(app.russian_file_word(5), "файлов")
        self.assertEqual(app.russian_file_word(11), "файлов")
        self.assertEqual(app.russian_file_word(22), "файлов")

    def test_task_status_and_ui_details(self) -> None:
        self.assertEqual(app.TASK_STATUSES[0], "К выполнению")
        at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=30).run()
        labels = [item.label for item in at.button]
        self.assertIn("ИИ", labels)
        self.assertIn("padding-bottom: 80px", at.markdown[0].value)

    def test_smart_commands_empty_clear_and_human_undo(self) -> None:
        at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=30).run()
        next(
            item for item in at.sidebar.button if item.label == app.AI_ASSISTANT_SECTION
        ).click().run()
        at.segmented_control[0].set_value("Smart Commands").run()

        next(
            item for item in at.button if item.label == "Выполнить"
        ).click().run()
        self.assertEqual(at.session_state.smart_command_last_result, "Введите команду")
        self.assertIn("Введите команду", [item.value for item in at.markdown])

        at.session_state["smart_command_last_result"] = "Старый результат"
        next(
            item for item in at.text_area if item.key == "smart_command_input"
        ).set_value("Перенеси T-001 на пятницу")
        next(
            item for item in at.button if item.label == "Выполнить"
        ).click().run()
        self.assertEqual(at.session_state.smart_command_last_result, "")
        self.assertNotIn("Старый результат", [item.value for item in at.markdown])

        next(item for item in at.button if item.label == "Подтвердить").click().run()
        undo_button = next(
            item for item in at.button if item.label == "Отменить"
        )
        self.assertEqual(undo_button.label, "Отменить")
        self.assertIn("перенос срока", undo_button.proto.help)
        self.assertNotIn("reschedule_task", undo_button.proto.help)


class DocxSupportTests(unittest.TestCase):
    def test_docx_paragraphs_and_tables_are_extracted(self) -> None:
        from docx import Document

        document = Document()
        document.add_paragraph("Техническое задание для ProjectPilot AI.")
        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Ответственный"
        table.cell(0, 1).text = "Иван"
        table.cell(1, 0).text = "Срок"
        table.cell(1, 1).text = "15 дней"
        buffer = io.BytesIO()
        document.save(buffer)

        extracted = app.extract_document_bytes(buffer.getvalue(), "ТЗ.docx")
        self.assertEqual(extracted["extension"], "docx")
        self.assertIn("Техническое задание", extracted["text"])
        self.assertIn("Ответственный | Иван", extracted["text"])
        self.assertIn("Срок | 15 дней", extracted["text"])
        self.assertIn("python-docx", (PROJECT_ROOT / "requirements.txt").read_text())


class LayoutRestructureTests(unittest.TestCase):
    def test_home_hero_and_one_primary_button(self) -> None:
        at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=30).run()
        labels = [item.label for item in at.button]
        self.assertIn("Проверить документ", labels)
        self.assertIn("Пример", labels)
        self.assertIn("Все →", labels)
        primary = [item.label for item in at.button if item.proto.type == "primary"]
        self.assertEqual(primary, ["Проверить документ"])
        self.assertEqual(len(at.metric), 4)
        self.assertTrue(
            any(item.label == "Сохранить проект" for item in at.download_button)
        )

    def test_each_screen_has_exactly_one_primary_button(self) -> None:
        at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=30).run()
        for section in app.SECTION_OPTIONS:
            with self.subTest(section=section):
                next(
                    item for item in at.sidebar.button if item.label == section
                ).click().run()
                primary = [item.label for item in at.button if item.proto.type == "primary"]
                self.assertEqual(len(primary), 1, primary)
                self.assertFalse([item.message for item in at.exception])

    def test_ai_assistant_has_five_prompt_chips_and_sources(self) -> None:
        at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=30).run()
        next(
            item for item in at.sidebar.button if item.label == app.AI_ASSISTANT_SECTION
        ).click().run()
        self.assertEqual(len(at.pills), 1)
        self.assertEqual(len(at.pills[0].options), 5)
        labels = [item.label for item in at.button]
        self.assertIn("Найти", labels)
        self.assertIn("Добавить", labels)
        markdown = "\n".join(item.value for item in at.markdown)
        self.assertIn("Источники", markdown)

    def test_desktop_buttons_do_not_force_full_width(self) -> None:
        source = (PROJECT_ROOT / "app.py").read_text(encoding="utf-8")
        tree = ast.parse(source)
        for node in ast.walk(tree):
            if not (
                isinstance(node, ast.Call)
                and isinstance(node.func, ast.Attribute)
                and node.func.attr in {"button", "download_button", "form_submit_button"}
            ):
                continue
            keywords = {item.arg: item.value for item in node.keywords}
            self.assertNotIn("use_container_width", keywords, node.lineno)
            width = keywords.get("width")
            if isinstance(width, ast.Constant):
                self.assertNotEqual(width.value, "stretch", node.lineno)

    def test_kanban_card_uses_done_button_instead_of_status_select(self) -> None:
        source = (PROJECT_ROOT / "components" / "kanban" / "index.html").read_text(
            encoding="utf-8"
        )
        self.assertIn("Готово ✓", source)
        self.assertNotIn('createElement("select")', source)
        self.assertNotIn("status-select", source)

    def test_demo_example_loads_document_with_critical_risk(self) -> None:
        at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=30).run()
        demo_button = next(item for item in at.button if item.label == "Пример")
        demo_button.click().run()
        self.assertEqual(at.session_state.active_section, app.DOCUMENT_SECTION)
        risks = at.session_state.doc_analysis.get("risks", [])
        self.assertTrue(any(risk.get("level") == "high" for risk in risks))
        self.assertFalse([item.message for item in at.exception])


if __name__ == "__main__":
    unittest.main()
