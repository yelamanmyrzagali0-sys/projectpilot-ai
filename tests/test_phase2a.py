"""Phase 2A regression tests: config, cloud default, model compatibility.

All tests run offline: no API keys, no Ollama, no Streamlit Cloud Secrets, no network.
Only fake keys of the form "sk-test-..." are used and they are never printed.
"""
from __future__ import annotations

import os
import socket
import unittest
from datetime import date, timedelta
from types import SimpleNamespace
from unittest import mock

import app
from offline import NetworkBlockedError, block_network, unblock_network

FAKE_KEY = "sk-test-0000"
KEY_VARS = ("OPENAI_API_KEY", "ANTHROPIC_API_KEY", "OPENAI_MODEL", "ANTHROPIC_MODEL",
            "OLLAMA_ENDPOINT", "OLLAMA_MODEL")


def setUpModule() -> None:
    block_network()


def tearDownModule() -> None:
    unblock_network()


def clean_env(**values: str) -> mock._patch:
    """Environment without any real provider settings (a local .env is ignored)."""
    env = {key: value for key, value in os.environ.items() if key not in KEY_VARS}
    env.update(values)
    return mock.patch.dict(os.environ, env, clear=True)


def fake_secrets(**values: str) -> mock._patch:
    return mock.patch.object(app.st, "secrets", dict(values))


class NetworkGuardTests(unittest.TestCase):
    def test_network_is_blocked(self) -> None:
        with self.assertRaises(NetworkBlockedError):
            socket.create_connection(("example.com", 443), timeout=1)


class ConfigValueTests(unittest.TestCase):
    def test_environment_has_priority(self) -> None:
        with clean_env(ANTHROPIC_MODEL="env-model"), fake_secrets(ANTHROPIC_MODEL="secret-model"):
            self.assertEqual(app.get_config_value("ANTHROPIC_MODEL", "default"), "env-model")

    def test_secrets_used_when_environment_empty(self) -> None:
        with clean_env(), fake_secrets(ANTHROPIC_MODEL="  secret-model  "):
            self.assertEqual(app.get_config_value("ANTHROPIC_MODEL", "default"), "secret-model")

    def test_default_when_nothing_configured(self) -> None:
        with clean_env(), fake_secrets():
            self.assertEqual(app.get_config_value("ANTHROPIC_MODEL", "default"), "default")

    def test_broken_secrets_fall_back_to_default(self) -> None:
        broken = mock.MagicMock()
        broken.get.side_effect = FileNotFoundError("no secrets.toml")
        with clean_env(), mock.patch.object(app.st, "secrets", broken):
            self.assertEqual(app.get_config_value("OPENAI_MODEL", "fallback"), "fallback")

    def test_default_models_are_not_retired_ids(self) -> None:
        with clean_env(), fake_secrets():
            openai_model = app.default_model_for("OpenAI")
            anthropic_model = app.default_model_for("Anthropic")
        self.assertEqual(openai_model, app.ALLOWED_MODELS[0])
        self.assertNotEqual(anthropic_model, "claude-sonnet-4-20250514")
        self.assertEqual(anthropic_model, app.DEFAULT_CLOUD_MODELS["Anthropic"])

    def test_model_read_from_secrets(self) -> None:
        with clean_env(), fake_secrets(OPENAI_MODEL="custom-openai", OLLAMA_MODEL="llava"):
            self.assertEqual(app.default_model_for("OpenAI"), app.ALLOWED_MODELS[0])
            self.assertEqual(app.default_model_for("Ollama"), "llava")

    def test_secret_available_uses_same_reader(self) -> None:
        with clean_env(), fake_secrets(ANTHROPIC_API_KEY=FAKE_KEY):
            self.assertTrue(app.secret_available("Anthropic"))
            self.assertFalse(app.secret_available("OpenAI"))


class RuntimeDefaultTests(unittest.TestCase):
    def test_no_keys_keeps_local_mode(self) -> None:
        mode, provider = app.initial_runtime_defaults({"OpenAI": "", "Anthropic": ""})
        self.assertEqual(mode, app.RUNTIME_MODE_LOCAL)
        self.assertEqual(provider, "OpenAI")

    def test_valid_openai_key_selects_cloud(self) -> None:
        mode, provider = app.initial_runtime_defaults({"OpenAI": FAKE_KEY, "Anthropic": ""})
        self.assertEqual(mode, app.RUNTIME_MODE_CLOUD)
        self.assertEqual(provider, "OpenAI")

    def test_valid_anthropic_key_selects_claude(self) -> None:
        mode, provider = app.initial_runtime_defaults({"OpenAI": "", "Anthropic": FAKE_KEY})
        self.assertEqual(mode, app.RUNTIME_MODE_CLOUD)
        self.assertEqual(provider, "Anthropic (Claude)")

    def test_invalid_key_does_not_select_cloud(self) -> None:
        for bad in ("sk-тест", "sk-test 1", "placeholder", "ВАШ_КЛЮЧ"):
            with self.subTest(kind=len(bad)):
                mode, _ = app.initial_runtime_defaults({"OpenAI": bad, "Anthropic": ""})
                self.assertEqual(mode, app.RUNTIME_MODE_LOCAL)

    def test_invalid_openai_valid_anthropic(self) -> None:
        _, provider = app.initial_runtime_defaults({"OpenAI": "bad", "Anthropic": FAKE_KEY})
        self.assertEqual(provider, "Anthropic (Claude)")

    def test_defaults_applied_to_fresh_session(self) -> None:
        state: dict[str, str] = {}
        app.apply_runtime_defaults(state, {"OpenAI": FAKE_KEY})
        self.assertEqual(state["ai_mode"], app.RUNTIME_MODE_CLOUD)
        self.assertEqual(state["runtime_mode"], app.RUNTIME_MODE_CLOUD)
        self.assertEqual(state["cloud_provider"], "OpenAI")

    def test_explicit_user_choice_is_not_overridden(self) -> None:
        state = {"runtime_mode": app.RUNTIME_MODE_LOCAL, "cloud_provider": "Anthropic (Claude)"}
        app.apply_runtime_defaults(state, {"OpenAI": FAKE_KEY})
        self.assertEqual(state["ai_mode"], app.RUNTIME_MODE_LOCAL)
        self.assertEqual(state["runtime_mode"], app.RUNTIME_MODE_LOCAL)
        self.assertEqual(state["cloud_provider"], "Anthropic (Claude)")

    def test_configured_keys_read_env_and_secrets(self) -> None:
        with clean_env(OPENAI_API_KEY=FAKE_KEY), fake_secrets(ANTHROPIC_API_KEY=FAKE_KEY):
            keys = app.configured_cloud_keys()
        self.assertEqual(set(keys), {"OpenAI", "Anthropic"})
        self.assertTrue(all(keys.values()))

    def test_api_key_issue_never_echoes_key(self) -> None:
        secret_like = "sk-secret value"
        message = app.api_key_issue(secret_like)
        self.assertTrue(message)
        self.assertNotIn(secret_like, message)
        self.assertNotIn("secret", message)

    def test_local_mode_config_is_ready(self) -> None:
        config = app.LLMConfig("local", "Ollama", "qwen2.5vl:3b", "", "http://localhost:11434",
                               0.2, 800)
        self.assertEqual(app.llm_config_issue(config), "")

    def test_missing_model_is_reported(self) -> None:
        config = app.LLMConfig("cloud", "Anthropic", " ", FAKE_KEY, "", 0.2, 800)
        self.assertIn("модели", app.llm_config_issue(config))


class AnthropicCompatibilityTests(unittest.TestCase):
    messages = [{"role": "user", "content": "test"}]

    def build(self, model: str, max_tokens: int = 1800, effort: str | None = None) -> dict:
        return app.build_anthropic_request(model, "system", self.messages, max_tokens, 0.25, effort)

    def test_legacy_model_sends_temperature(self) -> None:
        for model in ("claude-sonnet-4-6", "claude-haiku-4-5-20251001", "claude-3-5-haiku-latest"):
            with self.subTest(model=model):
                request = self.build(model)
                self.assertEqual(request["temperature"], 0.25)
                self.assertEqual(request["max_tokens"], 1800)
                self.assertNotIn("output_config", request)

    def test_new_models_omit_temperature(self) -> None:
        for model in ("claude-haiku-5-5", "claude-sonnet-5-5", "claude-opus-5-5",
                      "claude-opus-4-7", "claude-fable-5-2", "Claude-Sonnet-5"):
            with self.subTest(model=model):
                request = self.build(model)
                self.assertNotIn("temperature", request)
                self.assertNotIn("top_p", request)
                self.assertNotIn("top_k", request)

    def test_unknown_model_uses_safe_parameters(self) -> None:
        request = self.build("claude-future-9")
        self.assertNotIn("temperature", request)
        self.assertNotIn("output_config", request)
        self.assertEqual(app.anthropic_model_family("claude-future-9"), "unknown")

    def test_effort_only_when_requested_and_supported(self) -> None:
        self.assertEqual(self.build("claude-haiku-5-5", effort="low")["output_config"],
                         {"effort": "low"})
        self.assertNotIn("output_config", self.build("claude-haiku-5-5"))
        self.assertNotIn("output_config", self.build("claude-fable-5-2", effort="low"))
        self.assertNotIn("output_config", self.build("claude-sonnet-4-6", effort="low"))

    def test_adaptive_models_get_token_floor(self) -> None:
        self.assertEqual(self.build("claude-haiku-5-5", max_tokens=20)["max_tokens"],
                         app.REASONING_MIN_TOKENS)
        self.assertEqual(self.build("claude-haiku-5-5", max_tokens=4000)["max_tokens"], 4000)

    def test_request_keeps_prompt_and_model(self) -> None:
        request = self.build("claude-sonnet-5-5")
        self.assertEqual(request["model"], "claude-sonnet-5-5")
        self.assertEqual(request["system"], "system")
        self.assertEqual(request["messages"], self.messages)


class OpenAICompatibilityTests(unittest.TestCase):
    messages = [{"role": "user", "content": "test"}]

    def test_legacy_model_parameters(self) -> None:
        request = app.build_openai_request("gpt-4o-mini", self.messages, 900, 0.3)
        self.assertEqual(request["temperature"], 0.3)
        self.assertEqual(request["max_tokens"], 900)
        self.assertNotIn("max_completion_tokens", request)

    def test_reasoning_model_parameters(self) -> None:
        request = app.build_openai_request("gpt-6-luna", self.messages, 20, 0.3, effort="low")
        self.assertNotIn("temperature", request)
        self.assertNotIn("max_tokens", request)
        self.assertEqual(request["max_completion_tokens"], app.REASONING_MIN_TOKENS)
        self.assertEqual(request["reasoning_effort"], "low")

    def test_unknown_model_safe_parameters(self) -> None:
        request = app.build_openai_request("future-model", self.messages, 2000, 0.3)
        self.assertNotIn("temperature", request)
        self.assertNotIn("reasoning_effort", request)
        self.assertEqual(request["max_completion_tokens"], 2000)

    def test_json_mode(self) -> None:
        request = app.build_openai_request("gpt-6-luna", self.messages, 2000, 0.3, json_mode=True)
        self.assertEqual(request["response_format"], {"type": "json_object"})

    def test_supports_temperature(self) -> None:
        self.assertTrue(app.supports_temperature("OpenAI", "gpt-4.1-mini"))
        self.assertFalse(app.supports_temperature("OpenAI", "gpt-6-luna"))
        self.assertTrue(app.supports_temperature("Anthropic", "claude-sonnet-4-6"))
        self.assertFalse(app.supports_temperature("Anthropic", "claude-haiku-5-5"))
        self.assertTrue(app.supports_temperature("Ollama", "qwen2.5vl:3b"))


class CallRoutingTests(unittest.TestCase):
    """Provider SDKs are mocked: verifies the compatible kwargs reach the client."""

    @staticmethod
    def text_response(text: str) -> SimpleNamespace:
        return SimpleNamespace(content=[SimpleNamespace(type="thinking", thinking="..."),
                                        SimpleNamespace(type="text", text=text)])

    def test_anthropic_call_without_temperature(self) -> None:
        client = mock.MagicMock()
        client.messages.create.return_value = self.text_response("ОК")
        config = app.LLMConfig("cloud", "Anthropic", "claude-haiku-5-5", FAKE_KEY, "", 0.25, 1800)
        with mock.patch.object(app, "Anthropic", return_value=client):
            answer = app.call_llm("ping", config, max_tokens=20, effort="low")
        self.assertEqual(answer, "ОК")
        kwargs = client.messages.create.call_args.kwargs
        self.assertNotIn("temperature", kwargs)
        self.assertEqual(kwargs["output_config"], {"effort": "low"})

    def test_openai_vision_call_uses_builder(self) -> None:
        client = mock.MagicMock()
        client.chat.completions.create.return_value = SimpleNamespace(
            choices=[SimpleNamespace(message=SimpleNamespace(content='{"findings": []}'))]
        )
        config = app.LLMConfig("cloud", "OpenAI", "gpt-6-luna", FAKE_KEY, "", 0.25, 1800)
        with mock.patch.object(app, "OpenAI", return_value=client):
            answer = app.call_vision_llm("check", b"img", "image/png", config)
        self.assertIn("findings", answer)
        kwargs = client.chat.completions.create.call_args.kwargs
        self.assertNotIn("temperature", kwargs)
        self.assertEqual(kwargs["response_format"], {"type": "json_object"})

    def test_sdk_error_masks_api_key(self) -> None:
        client = mock.MagicMock()
        client.messages.create.side_effect = RuntimeError(f"bad key {FAKE_KEY}")
        config = app.LLMConfig("cloud", "Anthropic", "claude-haiku-5-5", FAKE_KEY, "", 0.25, 1800)
        with mock.patch.object(app, "Anthropic", return_value=client):
            with self.assertRaises(app.LLMError) as caught:
                app.call_llm("ping", config)
        self.assertNotIn(FAKE_KEY, str(caught.exception))

    def test_invalid_key_never_reaches_provider(self) -> None:
        factory = mock.MagicMock()
        config = app.LLMConfig("cloud", "Anthropic", "claude-haiku-5-5", "sk-тест", "", 0.25, 1800)
        with mock.patch.object(app, "Anthropic", factory):
            with self.assertRaises(app.LLMError):
                app.call_llm("ping", config)
        factory.assert_not_called()


class DocumentCoverageTests(unittest.TestCase):
    def test_trimmed_document_within_limit(self) -> None:
        trimmed, truncated = app.trim_document("Б" * (app.MAX_DOCUMENT_CHARS * 3))
        self.assertTrue(truncated)
        self.assertLessEqual(len(trimmed), app.MAX_DOCUMENT_CHARS + 100)

    def test_document_at_limit_is_unchanged(self) -> None:
        text = "В" * app.MAX_DOCUMENT_CHARS
        self.assertEqual(app.trim_document(text), (text, False))

    def test_heuristic_audit_reports_missing_sections(self) -> None:
        text = "Просто заметка без структуры."
        result = app.heuristic_document_audit(text, [{"name": "a.txt", "text": text,
                                                       "pages": 1, "extension": "txt"}])
        missing = [item for item in result["completeness"] if item["status"] == "missing"]
        self.assertGreaterEqual(len(missing), 6)
        self.assertTrue(any(risk["level"] == "high" for risk in result["risks"]))

    def test_heuristic_audit_full_document_scores_higher(self) -> None:
        full = ("Цель проекта и результат. Целевая аудитория: пользователи. "
                "Функциональные требования описаны. Сроки и этапы: 4 недели. "
                "Ответственные: команда. Критерии приемки: тест. Риски: ограничения. "
                "Бюджет: 100000 тенге. ") * 4
        poor = "Просто заметка без структуры."
        docs = [{"name": "a.txt", "text": "", "pages": 1, "extension": "txt"}]
        self.assertGreater(app.heuristic_document_audit(full, docs)["completeness_score"],
                           app.heuristic_document_audit(poor, docs)["completeness_score"])

    def test_normalize_document_analysis_clamps_and_falls_back(self) -> None:
        fallback = {"executive_summary": "fb", "completeness_score": 40, "completeness": ["x"],
                    "risks": ["r"], "recommendations": ["rec"], "questions_to_author": ["q"]}
        high = app.normalize_document_analysis({"completeness_score": 250}, fallback)
        low = app.normalize_document_analysis({"completeness_score": -5}, fallback)
        self.assertEqual(high["completeness_score"], 100)
        self.assertEqual(low["completeness_score"], 0)
        broken = app.normalize_document_analysis(
            {"completeness_score": "abc", "risks": "not a list", "executive_summary": 5,
             "recommendations": []},
            fallback,
        )
        self.assertEqual(broken["completeness_score"], 40)
        self.assertEqual(broken["risks"], ["r"])
        self.assertEqual(broken["executive_summary"], "fb")
        self.assertEqual(broken["recommendations"], ["rec"])
        self.assertIs(app.normalize_document_analysis(None, fallback), fallback)


class CrmCoverageTests(unittest.TestCase):
    def test_all_tasks_done(self) -> None:
        tasks = [{"status": "Готово", "priority": p, "due_date": "2020-01-01"}
                 for p in app.TASK_PRIORITIES]
        readiness, done, overdue = app.readiness_metrics(tasks)
        self.assertAlmostEqual(readiness, 100.0)
        self.assertEqual(done, len(tasks))
        self.assertEqual(overdue, 0)

    def test_future_and_invalid_dates_are_not_overdue(self) -> None:
        tasks = [
            {"status": "В работе", "priority": "Средний",
             "due_date": (date.today() + timedelta(days=3)).isoformat()},
            {"status": "Задачи", "priority": "Низкий", "due_date": "не дата"},
        ]
        _, _, overdue = app.readiness_metrics(tasks)
        self.assertEqual(overdue, 0)

    def test_task_urgency_levels(self) -> None:
        cases = [
            (-1, "overdue", "Просрочено"),
            (0, "today", "сегодня"),
            (2, "urgent", "Срочно"),
            (5, "soon", "Скоро"),
            (10, "planned", "В запасе"),
        ]
        for offset, level, label in cases:
            task = {
                "status": "В работе",
                "due_date": (date.today() + timedelta(days=offset)).isoformat(),
            }
            with self.subTest(offset=offset):
                result = app.task_urgency(task)
                self.assertEqual(result["level"], level)
                self.assertIn(label.lower(), result["label"].lower())

    def test_completed_and_invalid_dates_have_neutral_urgency(self) -> None:
        self.assertEqual(app.task_urgency({"status": "Готово"})["level"], "done")
        self.assertEqual(
            app.task_urgency({"status": "Задачи", "due_date": "bad"})["level"],
            "unknown",
        )

    def test_urgency_counts_and_russian_days(self) -> None:
        tasks = [
            {"status": "В работе", "due_date": (date.today() - timedelta(days=1)).isoformat()},
            {"status": "В работе", "due_date": date.today().isoformat()},
            {"status": "Готово", "due_date": date.today().isoformat()},
        ]
        counts = app.urgency_counts(tasks)
        self.assertEqual(counts["overdue"], 1)
        self.assertEqual(counts["today"], 1)
        self.assertEqual(counts["done"], 1)
        self.assertEqual(app.russian_day_word(1), "день")
        self.assertEqual(app.russian_day_word(2), "дня")
        self.assertEqual(app.russian_day_word(5), "дней")


class MentorCoverageTests(unittest.TestCase):
    def test_score_bands(self) -> None:
        self.assertEqual(app.mentor_score_band(49)["label"], "Требует доработки")
        self.assertEqual(app.mentor_score_band(50)["label"], "Рабочая основа")
        self.assertEqual(app.mentor_score_band(70)["label"], "Хорошая готовность")
        self.assertEqual(app.mentor_score_band(85)["label"], "Высокая готовность")

    def test_action_plan_is_deduplicated_and_limited(self) -> None:
        result = {
            "next_steps": ["Шаг A", "Шаг B", "Шаг C"],
            "weaknesses": ["шаг a", "Слабость D"],
        }
        self.assertEqual(app.mentor_action_plan(result), ["Шаг A", "Шаг B", "Шаг C"])
        self.assertEqual(app.mentor_action_plan(result, limit=2), ["Шаг A", "Шаг B"])


class DrawingCoverageTests(unittest.TestCase):
    def test_default_scopes(self) -> None:
        norms = app.parse_drawing_norms("СП РК | 2.1 | Требование")
        self.assertEqual(norms[0]["scopes"], {"dimensions", "layout", "doors_windows"})

    def test_multiple_lines_and_ids(self) -> None:
        norms = app.parse_drawing_norms("А | 1 | Т1 | layout\n\nбез разделителя\nБ | 2 | Т2 | dimensions")
        self.assertEqual([item["id"] for item in norms], ["KZ-01", "KZ-02"])
        self.assertEqual(norms[1]["line"], 4)

    def test_builtin_demo_norms_parse(self) -> None:
        self.assertEqual(len(app.parse_drawing_norms(app.DEFAULT_DRAWING_NORMS)), 5)

    def test_bbox_from_dict(self) -> None:
        self.assertEqual(app.normalize_bbox({"x1": 0.1, "y1": 0.2, "x2": 0.5, "y2": 0.6}),
                         [0.1, 0.2, 0.5, 0.6])

    def test_bbox_out_of_bounds_is_clamped(self) -> None:
        self.assertEqual(app.normalize_bbox([-0.2, 0.1, 1.0, 0.9]), [0.0, 0.1, 1.0, 0.9])
        self.assertEqual(app.normalize_bbox([-10, 20, 80, 90]), [0.0, 0.2, 0.8, 0.9])

    def test_bbox_mixed_scale_is_read_as_percent(self) -> None:
        # Documents current behaviour: any value > 1 switches the whole box to 0-100 scale.
        self.assertEqual(app.normalize_bbox([0.1, 0.2, 50, 60]), [0.001, 0.002, 0.5, 0.6])

    def test_bbox_invalid_inputs(self) -> None:
        for value in ([0.1, 0.2, 0.3], "box", None, [0.1, "x", 0.5, 0.6], {"x1": 0.1}):
            with self.subTest(value=value):
                self.assertIsNone(app.normalize_bbox(value))

    def test_drawing_crm_candidates_exclude_verified_items(self) -> None:
        findings = [
            {"severity": "error", "title": "Ошибка"},
            {"severity": "warning", "title": "Предупреждение"},
            {"severity": "ok", "title": "Проверено"},
        ]
        self.assertEqual(
            [item["title"] for item in app.drawing_crm_candidates(findings)],
            ["Ошибка", "Предупреждение"],
        )

    def test_drawing_crm_priority_auto_and_override(self) -> None:
        auto = app.DRAWING_CRM_AUTO_PRIORITY
        self.assertEqual(app.drawing_crm_priority("error", auto), "Высокий")
        self.assertEqual(app.drawing_crm_priority("warning", auto), "Средний")
        self.assertEqual(app.drawing_crm_priority("error", "Низкий"), "Низкий")


class RetrievalCoverageTests(unittest.TestCase):
    docs = [
        {"title": "Требования к презентации", "tags": "защита", "content": "Слайды и демо."},
        {"title": "Паспорт команды", "tags": "КТ1", "content": "Роли участников и презентации."},
        {"title": "Бюджет", "tags": "финансы", "content": "Расходы на хостинг."},
    ]

    def retrieve(self, query: str) -> list[dict]:
        with mock.patch.object(app.st, "session_state", SimpleNamespace(knowledge_docs=self.docs)):
            return app.retrieve_knowledge(query)

    def test_relevant_document_found(self) -> None:
        results = self.retrieve("хостинг расходы")
        self.assertEqual(results[0]["title"], "Бюджет")

    def test_no_matches(self) -> None:
        self.assertEqual(self.retrieve("квантовая гравитация"), [])

    def test_title_match_ranks_first(self) -> None:
        results = self.retrieve("презентации")
        self.assertEqual([item["title"] for item in results][:2],
                         ["Требования к презентации", "Паспорт команды"])

    def test_limit_respected(self) -> None:
        with mock.patch.object(app.st, "session_state", SimpleNamespace(knowledge_docs=self.docs)):
            self.assertLessEqual(len(app.retrieve_knowledge("презентации бюджет", limit=1)), 1)


if __name__ == "__main__":
    unittest.main()
