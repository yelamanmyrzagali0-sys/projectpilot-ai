from __future__ import annotations

import base64
import copy
import hashlib
import html
import io
import json
import os
import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import pandas as pd
import pymupdf
import requests
import streamlit as st
from streamlit.components.v1 import declare_component, html as components_html
from dotenv import load_dotenv
from PIL import Image, ImageDraw, ImageFont, ImageOps
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    Image as ReportLabImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
from xml.sax.saxutils import escape as xml_escape

try:
    from anthropic import Anthropic
except ImportError:
    Anthropic = None

try:
    from openai import OpenAI
except ImportError:
    OpenAI = None

try:
    from docx import Document as DocxDocument
    from docx.table import Table as DocxTable
except ImportError:
    DocxDocument = None
    DocxTable = None


load_dotenv()

APP_NAME = "ProjectPilot AI"
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
MAX_DOCUMENT_CHARS = 36_000
TASK_STATUSES = ["К выполнению", "В работе", "Проверка", "Готово"]
TASK_PRIORITIES = ["Низкий", "Средний", "Высокий", "Критический"]
STATUS_WEIGHTS = {
    "К выполнению": 0.0,
    "В работе": 0.45,
    "Проверка": 0.8,
    "Готово": 1.0,
}
PRIORITY_WEIGHTS = {
    "Низкий": 1.0,
    "Средний": 1.5,
    "Высокий": 2.0,
    "Критический": 3.0,
}
TASK_STATUS_ALIASES = {
    "Бэклог": "К выполнению",
    "Задачи": "К выполнению",
}
SMART_COMMAND_ACTION_LABELS = {
    "create_task": "создание задачи",
    "reschedule_task": "перенос срока",
    "rename_task": "переименование задачи",
    "change_owner": "смена ответственного",
    "change_status": "изменение статуса",
    "delete_task": "удаление задачи",
    "change_priority": "изменение приоритета",
    "split_task": "разбиение задачи",
}
PROJECTPILOT_KANBAN = declare_component(
    "projectpilot_kanban",
    path=str(Path(__file__).resolve().parent / "components" / "kanban"),
)
DRAWING_CHECK_TYPES = {
    "dimensions": "Размеры · Dimension Checker",
    "layout": "Планировка · Layout Checker",
    "doors_windows": "Двери и окна · Door & Window Checker",
    "full": "Полная проверка · Full Check",
}
DRAWING_CHECK_SCOPES = {
    "dimensions": "размеры, размерные цепи, единицы измерения и масштаб",
    "layout": "планировка, функциональные связи, эвакуация и доступность",
    "doors_windows": "двери, окна, направление открывания и достаточность проёмов",
    "full": "размеры, планировка, эвакуация, инсоляция, двери и окна",
}
DRAWING_SEVERITIES = {
    "error": ("Ошибка", "#D93F4C"),
    "warning": ("Предупреждение", "#E8A317"),
    "ok": ("Проверено", "#12A150"),
}
DRAWING_CRM_OWNERS = (
    "Архитектор",
    "Главный инженер проекта (ГИП)",
    "Инженер-конструктор",
    "Руководитель проекта",
    "Сметчик",
    "Другое",
)
DRAWING_CRM_AUTO_PRIORITY = "По важности замечания"
DRAWING_NORMS_PATH = Path(__file__).resolve().parent / "data" / "norms_kz.json"


def load_drawing_norms_payload(path: Path = DRAWING_NORMS_PATH) -> dict[str, Any]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    norms = payload.get("norms")
    if not isinstance(norms, list) or not norms:
        raise RuntimeError("Файл демонстрационных норм пуст или имеет неверный формат.")
    normalized: list[dict[str, Any]] = []
    for item in norms:
        if not isinstance(item, dict):
            continue
        source = str(item.get("source", "")).strip()
        clause = str(item.get("clause", "")).strip() or "—"
        requirement = str(item.get("requirement", "")).strip()
        if not source or not requirement:
            continue
        scopes = [
            str(scope).strip()
            for scope in item.get("scopes", [])
            if str(scope).strip()
        ]
        normalized.append(
            {
                "source": source,
                "clause": clause,
                "requirement": requirement,
                "scopes": scopes or ["dimensions", "layout", "doors_windows"],
                "demo": bool(item.get("demo", payload.get("demo", False))),
            }
        )
    if not normalized:
        raise RuntimeError("В файле демонстрационных норм нет валидных записей.")
    return {
        "demo": bool(payload.get("demo", False)),
        "badge": str(payload.get("badge", "Демо-нормы")),
        "norms": normalized,
    }


DEFAULT_DRAWING_NORMS_PAYLOAD = load_drawing_norms_payload()
DEFAULT_DRAWING_NORMS_DEMO = bool(DEFAULT_DRAWING_NORMS_PAYLOAD["demo"])
DEFAULT_DRAWING_NORMS_BADGE = DEFAULT_DRAWING_NORMS_PAYLOAD["badge"]
DEFAULT_DRAWING_NORMS = "\n".join(
    f"{norm['source']} | {norm['clause']} | {norm['requirement']} | "
    f"{','.join(norm['scopes'])}"
    for norm in DEFAULT_DRAWING_NORMS_PAYLOAD["norms"]
)

HOME_SECTION = "Главная"
DOCUMENT_SECTION = "Документы"
DRAWING_SECTION = "Чертежи"
TASKS_SECTION = "Задачи"
AI_ASSISTANT_SECTION = "ИИ-помощник"
MENTOR_SECTION = "Ментор"
KNOWLEDGE_SECTION = "База знаний"
KNOWLEDGE_CATEGORY = "База знаний"
MATERIAL_CATEGORIES = (
    DOCUMENT_SECTION,
    DRAWING_SECTION,
    KNOWLEDGE_CATEGORY,
)
SECTION_OPTIONS = (
    HOME_SECTION,
    DOCUMENT_SECTION,
    DRAWING_SECTION,
    TASKS_SECTION,
    AI_ASSISTANT_SECTION,
)
SECTION_ICON_NAMES = {
    HOME_SECTION: "home",
    DOCUMENT_SECTION: "description",
    DRAWING_SECTION: "architecture",
    TASKS_SECTION: "task_alt",
    AI_ASSISTANT_SECTION: "auto_awesome",
}
LEGACY_SECTION_MAP = {
    "\U0001f3e0 Главная": HOME_SECTION,
    "\U0001f4c4 Документы": DOCUMENT_SECTION,
    "\U0001f4d0 Чертежи": DRAWING_SECTION,
    "\U0001f9ed Ментор": AI_ASSISTANT_SECTION,
    "\U0001f4da База знаний": AI_ASSISTANT_SECTION,
    "\u2705 Задачи": TASKS_SECTION,
}
@dataclass
class LLMConfig:
    mode: str
    provider: str
    model: str
    api_key: str
    endpoint: str
    temperature: float
    max_tokens: int


class LLMError(RuntimeError):
    """An error safe to display to the end user."""


RUNTIME_MODE_LOCAL = "Локальный (Ollama)"
RUNTIME_MODE_CLOUD = "Облачный"
CLOUD_PROVIDERS = ("OpenAI", "Anthropic")
CLOUD_PROVIDER_LABELS = {"OpenAI": "OpenAI", "Anthropic": "Anthropic (Claude)"}
PROVIDER_KEY_NAMES = {"OpenAI": "OPENAI_API_KEY", "Anthropic": "ANTHROPIC_API_KEY"}
PROVIDER_MODEL_NAMES = {"OpenAI": "OPENAI_MODEL", "Anthropic": "ANTHROPIC_MODEL"}
# Model IDs verified against provider documentation on 2026-11-29.
# Override them with OPENAI_MODEL / ANTHROPIC_MODEL in the environment or Streamlit Secrets.
ALLOWED_MODELS = ["gpt-4.1-mini"]
MAX_RESPONSE_TOKENS = 1800
MAX_AI_CALLS_PER_SESSION = 20
AI_CALL_COUNT_KEY = "ai_calls_count"
DEFAULT_CLOUD_MODELS = {"OpenAI": ALLOWED_MODELS[0], "Anthropic": "claude-haiku-5-5"}
DEFAULT_OLLAMA_ENDPOINT = "http://localhost:11434"
DEFAULT_OLLAMA_MODEL = "qwen2.5vl:3b"

# Claude Opus 4.7+ and the Claude 5.x families reject non-default temperature/top_p/top_k
# and use adaptive thinking whose tokens count toward max_tokens.
ANTHROPIC_ADAPTIVE_PREFIXES = (
    "claude-opus-4-7",
    "claude-opus-4-8",
    "claude-opus-5",
    "claude-sonnet-5",
    "claude-haiku-5",
    "claude-fable",
    "claude-mythos",
)
ANTHROPIC_EFFORT_PREFIXES = (
    "claude-opus-4-7",
    "claude-opus-4-8",
    "claude-opus-5",
    "claude-sonnet-5",
    "claude-haiku-5",
)
ANTHROPIC_LEGACY_PREFIXES = ("claude-3", "claude-opus-4", "claude-sonnet-4", "claude-haiku-4")
OPENAI_LEGACY_PREFIXES = ("gpt-4", "gpt-3.5", "chatgpt-4o")
OPENAI_REASONING_PREFIXES = ("gpt-5", "gpt-6", "o1", "o3", "o4")
REASONING_MIN_TOKENS = 1024


def inject_styles() -> None:
    st.markdown(
        """
        <style>
        :root {
            --ink: #0f1b33;
            --muted: #687386;
            --line: #e3e8f0;
            --brand: #1f4fd1;
            --brand-2: #2f80ed;
            --success: #12a150;
            --warning: #e8a317;
            --error: #d93f4c;
            --info: #2f80ed;
            --surface: #ffffff;
            --shadow: 0 8px 24px rgba(15, 27, 51, 0.06);
        }
        .stApp {
            background:
                radial-gradient(circle at 8% 2%, rgba(31, 79, 209, 0.06), transparent 28rem),
                radial-gradient(circle at 92% 0%, rgba(47, 128, 237, 0.06), transparent 30rem),
                #f5f7fb;
        }
        .block-container {
            max-width: 1440px;
            padding-top: 1.2rem;
            padding-bottom: 80px;
        }
        .stApp h1,
        .stApp h2 {
            font-weight: 600 !important;
        }
        [data-testid="stSidebar"] {
            background: linear-gradient(180deg, #24395f 0%, #1b2e4e 58%, #172845 100%);
        }
        [data-testid="stSidebar"] * {
            color: #f4fbff;
        }
        [data-testid="stSidebar"] [data-testid="stAlert"],
        [data-testid="stSidebar"] [data-testid="stAlert"] * {
            color: #0f1b33 !important;
        }
        [data-testid="stSidebar"] [data-testid="stAlertContainer"] {
            background: rgba(255, 255, 255, 0.96) !important;
        }
        [data-testid="stAlertContainer"] {
            border-radius: 14px !important;
        }
        [data-testid="stAlertContentSuccess"] {
            color: #0b7d3e !important;
        }
        [data-testid="stAlertContentWarning"] {
            color: #8a5b00 !important;
        }
        [data-testid="stAlertContentError"] {
            color: #b52f3b !important;
        }
        [data-testid="stAlertContentInfo"] {
            color: #1f5db3 !important;
        }
        [data-testid="stSidebar"] .stCaption,
        [data-testid="stSidebar"] small {
            color: rgba(244, 251, 255, 0.72) !important;
        }
        [data-testid="stSidebar"] input,
        [data-testid="stSidebar"] textarea {
            color: #0f1b33 !important;
        }
        [data-testid="stSidebar"] .stButton > button {
            border-color: rgba(255, 255, 255, 0.46);
            background: rgba(255, 255, 255, 0.94);
            color: #0f1b33 !important;
        }
        [data-testid="stSidebar"] .stButton > button *,
        [data-testid="stSidebar"] .stButton > button p {
            color: #0f1b33 !important;
        }
        [data-testid="stSidebar"] .stButton > button:hover {
            border-color: #1f4fd1;
            background: white;
        }
        [data-testid="stSidebar"] [data-testid="stPopoverButton"] {
            border-color: rgba(255, 255, 255, 0.34) !important;
            background: rgba(255, 255, 255, 0.96) !important;
            color: #0f1b33 !important;
        }
        [data-testid="stSidebar"] [data-testid="stPopoverButton"] *,
        [data-testid="stSidebar"] [data-testid="stPopoverButton"] p {
            color: #0f1b33 !important;
        }
        .brand-card {
            padding: 0.95rem 1rem;
            margin-bottom: 1rem;
            border: 1px solid rgba(255, 255, 255, 0.18);
            border-radius: 14px;
            background: rgba(255, 255, 255, 0.08);
        }
        .brand-card strong {
            display: block;
            font-size: 1.12rem;
            color: white;
        }
        .brand-card span {
            color: rgba(255, 255, 255, 0.68);
            font-size: 0.82rem;
        }
        .page-header-copy {
            margin: 0.1rem 0 0.75rem;
        }
        .page-header-copy h1 {
            margin: 0;
            font-size: clamp(1.55rem, 2.3vw, 1.95rem);
            font-weight: 600;
            line-height: 1.12;
            letter-spacing: -0.025em;
            color: var(--ink);
        }
        .page-header-copy p {
            margin: 0.28rem 0 0;
            color: var(--muted);
            font-size: 0.92rem;
            line-height: 1.45;
        }
        [data-testid="stHeader"] {
            background: rgba(245, 247, 251, 0.94) !important;
            box-shadow: none !important;
        }
        [data-testid="stToolbarActions"],
        [data-testid="stMainMenu"] {
            position: fixed !important;
            top: auto !important;
            right: auto !important;
            bottom: 0.9rem !important;
            z-index: 1004 !important;
            opacity: 0;
            pointer-events: none;
            transition: opacity 160ms ease;
        }
        [data-testid="stToolbarActions"] {
            left: 0.8rem !important;
            width: auto !important;
            padding: 0.25rem 0.35rem !important;
            border: 1px solid rgba(255, 255, 255, 0.16);
            border-radius: 12px;
            background: rgba(255, 255, 255, 0.08);
        }
        [data-testid="stToolbarActions"]:not(:has(button)) {
            display: none !important;
        }
        [data-testid="stToolbarActions"] *,
        [data-testid="stMainMenu"] * {
            color: #f4fbff !important;
        }
        [data-testid="stMainMenu"] {
            left: 14rem !important;
        }
        [data-testid="stButtonGroup"],
        [data-testid="stSegmentedControl"] {
            margin-bottom: 1.25rem;
            padding: 0.3rem;
            border: 1px solid var(--line);
            border-radius: 14px;
            background: #ffffff;
            box-shadow: var(--shadow);
            overflow-x: auto;
            scrollbar-width: none;
        }
        [data-testid="stButtonGroup"]::-webkit-scrollbar,
        [data-testid="stSegmentedControl"]::-webkit-scrollbar {
            display: none;
        }
        [data-testid="stButtonGroup"] [role="radiogroup"],
        [data-testid="stButtonGroup"] > div,
        [data-testid="stSegmentedControl"] [role="radiogroup"],
        [data-testid="stSegmentedControl"] > div {
            flex-wrap: nowrap !important;
            min-width: max-content;
        }
        [data-testid="stButtonGroup"] button,
        [data-testid="stSegmentedControl"] button {
            min-height: 2.35rem;
            padding-inline: 0.85rem;
            border-radius: 10px !important;
            white-space: nowrap;
        }
        .section-heading {
            margin: 0.05rem 0 1rem;
        }
        .section-heading h2 {
            margin: 0;
            color: var(--ink);
            font-size: clamp(1.35rem, 2vw, 1.65rem);
            font-weight: 600;
            line-height: 1.2;
            letter-spacing: -0.015em;
        }
        .section-heading p {
            margin: 0.3rem 0 0;
            color: var(--muted);
            font-size: 0.92rem;
            line-height: 1.5;
        }
        .st-key-task_header [data-testid="stHorizontalBlock"] {
            align-items: center;
        }
        .st-key-task_header .section-heading {
            margin-bottom: 0;
        }
        .st-key-crm_view [data-testid="stButtonGroup"],
        .st-key-crm_view [data-testid="stSegmentedControl"] {
            margin-bottom: 0;
            padding: 0.2rem;
            box-shadow: none;
        }
        .st-key-quick_ai_access {
            justify-content: flex-end;
            margin: -0.35rem 0 0.65rem;
        }
        .st-key-quick_ai_access .stButton > button {
            width: auto !important;
            min-height: 2.15rem;
        }
        .st-key-document_check_action,
        .st-key-drawing_check_action {
            justify-content: flex-end;
        }
        .st-key-document_check_action .stButton > button,
        .st-key-drawing_check_action .stButton > button {
            width: auto !important;
            min-width: 12rem;
            min-height: 2.35rem;
            padding-inline: 1rem;
            white-space: nowrap;
        }
        .ai-status {
            display: inline-flex;
            align-items: center;
            gap: 0.42rem;
            min-height: 2rem;
            margin: 0 0 0.5rem;
            padding: 0.3rem 0.68rem;
            border: 1px solid transparent;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 700;
            white-space: nowrap;
        }
        .ai-status-dot {
            width: 0.48rem;
            height: 0.48rem;
            border-radius: 50%;
            background: currentColor;
        }
        .ai-status.connected {
            color: #0b7d3e;
            border-color: rgba(18, 161, 80, 0.24);
            background: #eaf8f0;
        }
        .ai-status.local {
            color: #8a5b00;
            border-color: rgba(232, 163, 23, 0.28);
            background: #fff7e4;
        }
        .ai-status.missing {
            color: #b52f3b;
            border-color: rgba(217, 63, 76, 0.24);
            background: #fdecee;
        }
        .step-label {
            margin: 0.1rem 0 0.55rem;
            color: var(--ink);
            font-size: 0.82rem;
            font-weight: 700;
            letter-spacing: 0.035em;
            text-transform: uppercase;
        }
        div[data-testid="stVerticalBlockBorderWrapper"] {
            border-color: var(--line);
            border-radius: 14px;
            background: var(--surface);
            box-shadow: var(--shadow);
        }
        .st-key-kanban_mobile {
            display: none;
        }
        .st-key-mobile_bottom_nav {
            display: none;
        }
        .metric-note {
            margin-top: -0.2rem;
            color: var(--muted);
            font-size: 0.72rem;
        }
        .home-task-list {
            border: 1px solid var(--line);
            border-radius: 14px;
            background: var(--surface);
            box-shadow: var(--shadow);
            overflow: hidden;
        }
        .home-task-row {
            display: flex;
            align-items: flex-start;
            justify-content: space-between;
            gap: 1rem;
            padding: 1rem;
            border-bottom: 1px solid var(--line);
            border-left: 4px solid var(--brand);
            background: linear-gradient(
                90deg,
                rgba(31, 79, 209, 0.035),
                transparent 28%
            );
        }
        .home-task-row:last-child {
            border-bottom: 0;
        }
        .home-task-row strong {
            display: block;
            color: var(--ink);
            font-size: 0.9rem;
            font-weight: 600;
        }
        .home-task-row.overdue,
        .home-task-row.today,
        .home-task-row.urgent {
            border-left-color: var(--error);
        }
        .home-task-row.soon {
            border-left-color: var(--warning);
        }
        .home-task-row.planned {
            border-left-color: var(--info);
        }
        .home-task-row .home-task-owner {
            color: var(--muted);
            font-size: 0.76rem;
        }
        .home-task-urgency {
            padding: 0.22rem 0.55rem;
            border: 1px solid rgba(47, 128, 237, 0.2);
            border-radius: 999px;
            background: #eef5ff;
            color: #1f5db3;
            white-space: nowrap;
        }
        .home-task-urgency.overdue,
        .home-task-urgency.today,
        .home-task-urgency.urgent {
            border-color: rgba(217, 63, 76, 0.22);
            background: #fdecee;
            color: #b52f3b;
        }
        .home-task-urgency.soon {
            border-color: rgba(232, 163, 23, 0.26);
            background: #fff7e4;
            color: #8a5b00;
        }
        .home-task-heading {
            display: flex;
            align-items: flex-end;
            justify-content: space-between;
            gap: 1rem;
        }
        .home-task-heading h2 {
            margin: 0;
            color: var(--ink);
            font-size: clamp(1.3rem, 1.8vw, 1.55rem);
            font-weight: 600;
            letter-spacing: -0.015em;
        }
        .home-task-heading p {
            margin: 0.25rem 0 0;
            color: var(--muted);
            font-size: 0.84rem;
        }
        .st-key-home_tasks_action {
            justify-content: flex-end;
        }
        .st-key-home_tasks_action .stButton > button {
            width: auto !important;
            min-height: 2.3rem;
            padding-inline: 0.85rem;
            white-space: nowrap;
        }
        .empty-state {
            display: flex;
            align-items: center;
            gap: 0.8rem;
            padding: 1rem 1.1rem;
            border: 1px dashed #cbd5e5;
            border-radius: 14px;
            background: rgba(255, 255, 255, 0.66);
            color: var(--muted);
        }
        .empty-state .material-symbols-rounded {
            color: var(--brand);
            font-family: "Material Symbols Rounded";
            font-size: 1.4rem;
            font-weight: 400;
            font-variation-settings: "FILL" 0, "wght" 400, "GRAD" 0, "opsz" 24;
            line-height: 1;
        }
        .result-summary {
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem;
            margin: 0.35rem 0 0.9rem;
        }
        .result-badge {
            display: inline-flex;
            align-items: center;
            padding: 0.24rem 0.6rem;
            border: 1px solid transparent;
            border-radius: 999px;
            font-size: 0.74rem;
            font-weight: 700;
        }
        .result-badge.success {
            color: #0b7d3e;
            border-color: rgba(18, 161, 80, 0.24);
            background: #eaf8f0;
        }
        .result-badge.warning {
            color: #8a5b00;
            border-color: rgba(232, 163, 23, 0.28);
            background: #fff7e4;
        }
        .result-badge.error {
            color: #b52f3b;
            border-color: rgba(217, 63, 76, 0.24);
            background: #fdecee;
        }
        .result-badge.info {
            color: #1f5db3;
            border-color: rgba(47, 128, 237, 0.24);
            background: #ecf4ff;
        }
        .completeness-badges {
            display: flex;
            flex-wrap: wrap;
            gap: 0.4rem;
            margin: 0.25rem 0 0.75rem;
        }
        .completeness-badge {
            padding: 0.2rem 0.55rem;
            border-radius: 999px;
            background: #fff7e4;
            color: #8a5b00;
            font-size: 0.73rem;
            font-weight: 650;
        }
        .demo-note {
            margin: 0.2rem 0 0.8rem;
            padding: 0.65rem 0.8rem;
            border-left: 4px solid var(--warning);
            border-radius: 10px;
            background: #fff7e4;
            color: #76520a;
            font-size: 0.8rem;
            font-weight: 600;
        }
        .demo-note .demo-badge {
            display: inline-block;
            margin-right: 0.35rem;
            padding: 0.12rem 0.48rem;
            border-radius: 999px;
            background: var(--warning);
            color: #ffffff;
            font-size: 0.72rem;
            font-weight: 700;
        }
        .section-intro {
            margin: 0.15rem 0 1rem;
            color: var(--muted);
            line-height: 1.55;
        }
        .mini-kicker {
            color: var(--brand);
            font-size: 0.75rem;
            font-weight: 800;
            letter-spacing: 0.09em;
            text-transform: uppercase;
        }
        div[data-testid="stMetric"] {
            min-height: 96px;
            padding: 1rem;
            border: 1px solid var(--line);
            border-radius: 14px;
            background: var(--surface);
            box-shadow: var(--shadow);
        }
        div[data-testid="stMetricLabel"] {
            color: var(--muted);
        }
        div[data-testid="stMetricValue"] {
            color: var(--ink);
            font-size: clamp(1.25rem, 1.8vw, 1.65rem);
            line-height: 1.15;
        }
        .st-key-home_readiness_metric [data-testid="stMetric"] {
            border-top: 3px solid var(--brand);
            background: linear-gradient(180deg, #f3f6ff 0%, #ffffff 52%);
        }
        .st-key-home_documents_metric [data-testid="stMetric"] {
            border-top: 3px solid var(--info);
            background: linear-gradient(180deg, #f2f8ff 0%, #ffffff 52%);
        }
        .st-key-home_drawings_metric [data-testid="stMetric"] {
            border-top: 3px solid var(--warning);
            background: linear-gradient(180deg, #fff9ec 0%, #ffffff 52%);
        }
        .st-key-home_sources_metric [data-testid="stMetric"] {
            border-top: 3px solid var(--success);
            background: linear-gradient(180deg, #f1fbf6 0%, #ffffff 52%);
        }
        .st-key-home_documents_metric [data-testid^="stMetricDeltaIcon"],
        .st-key-home_drawings_metric [data-testid^="stMetricDeltaIcon"] {
            display: none !important;
        }
        .risk-card {
            padding: 0.9rem 1rem;
            margin: 0.55rem 0;
            border: 1px solid var(--line);
            border-left-width: 5px;
            border-radius: 13px;
            background: var(--surface);
        }
        .risk-card.high { border-left-color: var(--error); }
        .risk-card.medium { border-left-color: var(--warning); }
        .risk-card.low { border-left-color: var(--success); }
        .risk-card b {
            display: block;
            color: var(--ink);
            margin-bottom: 0.25rem;
        }
        .risk-card p {
            margin: 0.2rem 0;
            color: #536174;
            font-size: 0.9rem;
            line-height: 1.45;
        }
        .kanban-title {
            padding: 0.48rem 0.65rem;
            margin-bottom: 0.4rem;
            border-radius: 10px;
            background: rgba(31, 79, 209, 0.07);
            font-weight: 750;
            color: var(--ink);
        }
        .task-meta {
            color: var(--muted);
            font-size: 0.79rem;
            line-height: 1.35;
        }
        .task-urgency {
            display: inline-flex;
            align-items: center;
            gap: 0.2rem;
            margin: 0 0 0.55rem;
            padding: 0.18rem 0.52rem;
            border-radius: 999px;
            font-size: 0.72rem;
            font-weight: 750;
            letter-spacing: 0.02em;
        }
        .task-urgency.overdue {
            color: #922d42;
            background: #fde7eb;
            border: 1px solid #efb5c0;
        }
        .task-urgency.today,
        .task-urgency.urgent {
            color: #9a5a00;
            background: #fff1d7;
            border: 1px solid #efc77f;
        }
        .task-urgency.soon {
            color: #6b6411;
            background: #f7f2c9;
            border: 1px solid #ddd58b;
        }
        .task-urgency.planned {
            color: #1f5db3;
            background: #ecf4ff;
            border: 1px solid #c3d9fa;
        }
        .task-urgency.done {
            color: #0b7d3e;
            background: #e3f5ee;
            border: 1px solid #a8d9c8;
        }
        .task-urgency.unknown {
            color: #637083;
            background: #eef1f5;
            border: 1px solid #d4dbe4;
        }
        .task-urgency-line {
            height: 4px;
            margin: -0.2rem 0 0.7rem;
            border-radius: 999px;
        }
        .task-urgency-line.overdue { background: var(--error); }
        .task-urgency-line.today,
        .task-urgency-line.urgent { background: var(--warning); }
        .task-urgency-line.soon { background: #c8b832; }
        .task-urgency-line.planned { background: var(--info); }
        .task-urgency-line.done { background: var(--success); }
        .task-urgency-line.unknown { background: #a7b1bf; }
        .source-tag {
            display: inline-block;
            margin: 0.12rem 0.18rem 0.12rem 0;
            padding: 0.15rem 0.45rem;
            border-radius: 999px;
            background: rgba(31, 79, 209, 0.08);
            color: var(--brand);
            font-size: 0.74rem;
            font-weight: 700;
        }
        .sr-only {
            position: absolute;
            width: 1px;
            height: 1px;
            padding: 0;
            margin: -1px;
            overflow: hidden;
            clip: rect(0, 0, 0, 0);
            white-space: nowrap;
            border: 0;
        }
        .drawing-card {
            padding: 0.95rem 1rem;
            margin: 0.58rem 0;
            border: 1px solid var(--line);
            border-left: 5px solid #637083;
            border-radius: 13px;
            background: var(--surface);
        }
        .drawing-card.error { border-left-color: var(--error); }
        .drawing-card.warning { border-left-color: var(--warning); }
        .drawing-card.ok { border-left-color: var(--success); }
        .drawing-card b {
            display: block;
            margin: 0.18rem 0 0.3rem;
            color: var(--ink);
        }
        .drawing-card p {
            margin: 0.18rem 0;
            color: #536174;
            font-size: 0.9rem;
            line-height: 1.45;
        }
        .drawing-legend {
            display: flex;
            flex-wrap: wrap;
            gap: 0.55rem;
            margin: 0.35rem 0 0.8rem;
        }
        .drawing-legend span {
            padding: 0.25rem 0.55rem;
            border-radius: 999px;
            font-size: 0.76rem;
            font-weight: 750;
            background: rgba(20, 33, 61, 0.06);
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.35rem;
            padding: 0.34rem;
            border: 1px solid var(--line);
            border-radius: 14px;
            background: rgba(255, 255, 255, 0.66);
            overflow-x: auto;
        }
        .stTabs [data-baseweb="tab"] {
            height: 2.75rem;
            padding: 0 1rem;
            border-radius: 10px;
            white-space: nowrap;
            font-weight: 650;
        }
        .stTabs [aria-selected="true"] {
            background: white;
            box-shadow: 0 5px 15px rgba(20, 33, 61, 0.08);
        }
        .stButton > button,
        .stDownloadButton > button {
            border-radius: 11px;
            font-weight: 650;
            min-height: 2.55rem;
        }
        .stButton > button[kind="primary"] {
            border-color: transparent;
            background: var(--brand);
            color: #ffffff;
        }
        .stButton > button[kind="primary"]:hover {
            border-color: transparent;
            background: #173ea8;
        }
        [data-testid="stFileUploaderDropzone"] {
            border-color: #cfd8e6;
            border-radius: 14px;
            background: #ffffff;
        }
        [data-testid="stFileUploaderDropzone"] button [data-testid="stMarkdownContainer"] {
            font-size: 0 !important;
        }
        [data-testid="stFileUploaderDropzone"] button [data-testid="stMarkdownContainer"] p {
            display: none !important;
        }
        [data-testid="stFileUploaderDropzone"] button [data-testid="stMarkdownContainer"]::after {
            content: "Выбрать файл";
            color: var(--ink);
            font-size: 0.9rem;
        }
        div[data-testid="stFileUploaderDropzoneInstructions"] {
            display: none !important;
        }
        @media (min-width: 641px) {
            [data-testid="stSidebar"] {
                position: fixed !important;
                inset: 0 auto 0 0 !important;
                width: 76px !important;
                min-width: 76px !important;
                max-width: 76px !important;
                height: 100vh !important;
                z-index: 1001 !important;
                transform: translateX(0) !important;
                opacity: 1 !important;
                pointer-events: auto !important;
                overflow: hidden !important;
                box-shadow: 10px 0 28px rgba(16, 42, 67, 0.18) !important;
                transition:
                    width 220ms ease,
                    min-width 220ms ease,
                    max-width 220ms ease,
                    box-shadow 220ms ease !important;
            }
            .stApp:not(.sidebar-collapse-after-select) [data-testid="stSidebar"]:hover,
            .stApp:not(.sidebar-collapse-after-select):has(.sidebar-hover-zone:hover) [data-testid="stSidebar"] {
                width: 300px !important;
                min-width: 300px !important;
                max-width: 300px !important;
                box-shadow: 18px 0 42px rgba(16, 42, 67, 0.25) !important;
            }
            [data-testid="stSidebar"] [data-testid="stSidebarContent"] {
                width: 300px !important;
                min-width: 300px !important;
                overflow-x: hidden !important;
            }
            [data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {
                padding-top: 0.8rem !important;
            }
            [data-testid="stMain"] {
                width: calc(100% - 76px) !important;
                margin-left: 76px !important;
            }
            [data-testid="stExpandSidebarButton"],
            [data-testid="stSidebarCollapseButton"] {
                display: none !important;
            }
            .sidebar-hover-zone {
                display: none !important;
            }
            [data-testid="stSidebar"] .st-key-sidebar_section_nav {
                margin: 0;
                padding: 0.55rem !important;
            }
            [data-testid="stSidebar"] .st-key-sidebar_section_nav .stButton > button {
                justify-content: center;
                width: 52px !important;
                min-width: 52px !important;
                height: 44px;
                min-height: 44px;
                padding: 0 !important;
                border-color: rgba(255, 255, 255, 0.16) !important;
                background: rgba(255, 255, 255, 0.065) !important;
                color: #f4fbff !important;
                text-align: center;
            }
            [data-testid="stSidebar"] .st-key-sidebar_section_nav .stButton > button *,
            [data-testid="stSidebar"] .st-key-sidebar_section_nav .stButton > button p {
                color: #f4fbff !important;
            }
            [data-testid="stSidebar"] .st-key-sidebar_section_nav .stButton > button [data-testid="stMarkdownContainer"],
            [data-testid="stSidebar"] .st-key-sidebar_section_nav [data-testid="stCaptionContainer"],
            [data-testid="stSidebar"] .brand-card {
                display: none !important;
            }
            .stApp:not(.sidebar-collapse-after-select) [data-testid="stSidebar"]:hover .st-key-sidebar_section_nav [data-testid="stCaptionContainer"],
            .stApp:not(.sidebar-collapse-after-select) [data-testid="stSidebar"]:hover .st-key-sidebar_section_nav .stButton > button [data-testid="stMarkdownContainer"] {
                display: block !important;
            }
            .stApp:not(.sidebar-collapse-after-select) [data-testid="stSidebar"]:hover .st-key-sidebar_section_nav .stButton > button {
                justify-content: flex-start;
                width: 100% !important;
                min-width: 0 !important;
                padding: 0.45rem 0.8rem !important;
                text-align: left;
            }
            [data-testid="stSidebar"] .st-key-sidebar_section_nav .stButton > button:hover {
                border-color: rgba(255, 255, 255, 0.38) !important;
                background: rgba(255, 255, 255, 0.13) !important;
            }
            [data-testid="stSidebar"] .st-key-sidebar_section_nav .stButton > button[kind="primary"] {
                border-color: #ffffff !important;
                background: #ffffff !important;
                color: #0f1b33 !important;
                box-shadow: 0 8px 20px rgba(6, 16, 36, 0.22);
            }
            [data-testid="stSidebar"] .st-key-sidebar_section_nav .stButton > button[kind="primary"] *,
            [data-testid="stSidebar"] .st-key-sidebar_section_nav .stButton > button[kind="primary"] p {
                color: #0f1b33 !important;
                font-weight: 700;
            }
            [data-testid="stSidebar"] .st-key-sidebar_bottom_tools {
                position: absolute !important;
                inset: auto 0 0.7rem 0 !important;
                z-index: 20;
                padding: 0 0.55rem !important;
            }
            [data-testid="stSidebar"]:not(:hover) .st-key-sidebar_bottom_tools .ai-status,
            [data-testid="stSidebar"]:not(:hover) .st-key-sidebar_bottom_tools [data-testid="stExpander"],
            [data-testid="stSidebar"]:not(:hover) .st-key-sidebar_bottom_tools .stCaption,
            [data-testid="stSidebar"]:not(:hover) .st-key-sidebar_bottom_tools [data-testid="stCaptionContainer"],
            .stApp.sidebar-collapse-after-select [data-testid="stSidebar"] .st-key-sidebar_bottom_tools .ai-status,
            .stApp.sidebar-collapse-after-select [data-testid="stSidebar"] .st-key-sidebar_bottom_tools [data-testid="stExpander"],
            .stApp.sidebar-collapse-after-select [data-testid="stSidebar"] .st-key-sidebar_bottom_tools .stCaption,
            .stApp.sidebar-collapse-after-select [data-testid="stSidebar"] .st-key-sidebar_bottom_tools [data-testid="stCaptionContainer"] {
                display: none !important;
            }
            [data-testid="stSidebar"]:not(:hover) .st-key-sidebar_bottom_tools [data-testid="stPopoverButton"],
            .stApp.sidebar-collapse-after-select [data-testid="stSidebar"] .st-key-sidebar_bottom_tools [data-testid="stPopoverButton"] {
                justify-content: center !important;
                width: 52px !important;
                min-width: 52px !important;
                height: 48px !important;
                padding: 0 !important;
            }
            [data-testid="stSidebar"]:not(:hover) .st-key-sidebar_bottom_tools [data-testid="stPopoverButton"] [data-testid="stMarkdownContainer"],
            .stApp.sidebar-collapse-after-select [data-testid="stSidebar"] .st-key-sidebar_bottom_tools [data-testid="stPopoverButton"] [data-testid="stMarkdownContainer"] {
                display: none !important;
            }
        }
        @media (max-width: 640px) {
            .block-container {
                padding-left: 0.65rem;
                padding-right: 0.65rem;
                padding-top: 3.2rem;
                padding-bottom: calc(11rem + env(safe-area-inset-bottom));
            }
            .page-header-copy {
                margin-bottom: 0.2rem;
                padding-top: 2.2rem;
            }
            .page-header-copy h1 {
                display: none;
            }
            .page-header-copy p {
                font-size: 0.82rem;
            }
            .st-key-desktop_section_nav {
                display: none !important;
            }
            .st-key-sidebar_section_nav {
                display: none !important;
            }
            .st-key-mobile_bottom_nav {
                position: fixed !important;
                inset: auto 0 0 0 !important;
                bottom: calc(3.5rem + env(safe-area-inset-bottom)) !important;
                z-index: 1005 !important;
                display: block !important;
                width: 100vw !important;
                padding:
                    0.4rem
                    0.35rem
                    calc(0.4rem + env(safe-area-inset-bottom))
                    0.35rem !important;
                border-top: 1px solid var(--line);
                background: rgba(255, 255, 255, 0.98);
                box-shadow: 0 -8px 24px rgba(15, 27, 51, 0.08);
            }
            .st-key-mobile_bottom_nav [data-testid="stHorizontalBlock"] {
                flex-wrap: nowrap !important;
                gap: 0.15rem !important;
                width: 100% !important;
            }
            .st-key-mobile_bottom_nav [data-testid="stColumn"] {
                flex: 1 1 20% !important;
                width: 20% !important;
                min-width: 0 !important;
            }
            [data-testid="stToolbarActions"],
            [data-testid="stMainMenu"] {
                bottom: calc(8.8rem + env(safe-area-inset-bottom)) !important;
            }
            .stApp:has([data-testid="stSidebar"][data-collapsed="false"])
            [data-testid="stToolbarActions"],
            .stApp:has([data-testid="stSidebar"][data-collapsed="false"])
            [data-testid="stMainMenu"] {
                opacity: 1;
                pointer-events: auto;
            }
            .stApp .st-key-mobile_bottom_nav [data-testid="stHorizontalBlock"] {
                flex-wrap: nowrap !important;
            }
            .stApp .st-key-mobile_bottom_nav [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
                flex: 0 0 20% !important;
                width: 20% !important;
                min-width: 0 !important;
            }
            .st-key-mobile_bottom_nav .stButton > button {
                min-height: 3.5rem !important;
                padding: 0.3rem 0.08rem !important;
                border-color: transparent !important;
                background: transparent !important;
                box-shadow: none !important;
            }
            .st-key-mobile_bottom_nav .stButton > button [data-has-shortcut="false"] {
                display: flex !important;
                flex-direction: column !important;
                align-items: center !important;
                justify-content: center !important;
                gap: 0.14rem !important;
            }
            .st-key-mobile_bottom_nav .stButton > button[kind="primary"] {
                background: rgba(31, 79, 209, 0.09) !important;
            }
            .st-key-mobile_bottom_nav .stButton > button[kind="primary"] *,
            .st-key-mobile_bottom_nav .stButton > button[kind="primary"] p {
                color: var(--brand) !important;
            }
            .st-key-mobile_bottom_nav .stButton p {
                font-size: 0.6rem !important;
                line-height: 1.1 !important;
                text-align: center;
                white-space: normal;
                overflow: visible !important;
                overflow-wrap: normal !important;
                word-break: keep-all !important;
            }
            .st-key-mobile_bottom_nav .stButton [data-testid="stMarkdownContainer"] {
                width: 100% !important;
                overflow: visible !important;
                text-overflow: clip !important;
                white-space: normal !important;
            }
            [data-testid="stExpandSidebarButton"] {
                position: fixed !important;
                top: 0.55rem !important;
                left: 0.6rem !important;
                z-index: 1008 !important;
                width: 11.5rem !important;
                min-width: 2.1rem !important;
                height: 2.1rem !important;
                min-height: 2.1rem !important;
                border: 0 !important;
                background: transparent !important;
                justify-content: flex-start !important;
                padding: 0 0.2rem !important;
            }
            [data-testid="stExpandSidebarButton"] > div,
            [data-testid="stExpandSidebarButton"] [data-testid="stIconMaterial"] {
                display: none !important;
            }
            [data-testid="stExpandSidebarButton"]::before {
                content: "⋮";
                display: inline-grid;
                place-items: center;
                flex: 0 0 2.1rem;
                width: 2.1rem;
                height: 2.1rem;
                border-radius: 50%;
                background: #e9eefb;
                color: var(--ink);
                font-size: 1.3rem;
                line-height: 1;
            }
            [data-testid="stExpandSidebarButton"]::after {
                content: "ProjectPilot AI";
                margin-left: 0.55rem;
                color: var(--ink);
                font-family: "Source Sans Pro", sans-serif;
                font-size: 0.98rem;
                font-weight: 600;
                letter-spacing: -0.02em;
                line-height: 1.1;
                white-space: nowrap;
            }
            [data-testid="stButtonGroup"],
            [data-testid="stSegmentedControl"] {
                margin-bottom: 0.9rem;
                padding: 0.22rem;
            }
            [data-testid="stButtonGroup"] button,
            [data-testid="stSegmentedControl"] button {
                min-height: 2.2rem;
                padding-inline: 0.7rem;
                font-size: 0.82rem !important;
            }
            .section-heading h2 {
                font-size: 1.28rem;
            }
            .section-heading p {
                font-size: 0.86rem;
            }
            .stApp [data-testid="stHorizontalBlock"] {
                flex-wrap: wrap !important;
            }
            .stApp [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
                flex: 1 1 100% !important;
                width: 100% !important;
                min-width: 100% !important;
            }
            [class*="st-key-overview_metrics"] [data-testid="stHorizontalBlock"] {
                gap: 0.5rem !important;
            }
            [class*="st-key-overview_metrics"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
                flex: 0 0 calc(50% - 0.3rem) !important;
                width: calc(50% - 0.3rem) !important;
                min-width: calc(50% - 0.3rem) !important;
            }
            .st-key-kanban_desktop {
                display: none !important;
            }
            .st-key-kanban_mobile {
                display: block !important;
            }
            div[data-testid="stMetric"] {
                min-height: 86px;
                padding: 0.7rem;
            }
            .stButton > button,
            .stDownloadButton > button,
            .stFormSubmitButton > button {
                width: 100% !important;
            }
            div[data-testid="stTextInput"] input,
            div[data-testid="stTextArea"] textarea,
            div[data-testid="stSelectbox"],
            div[data-testid="stDateInput"],
            div[data-testid="stNumberInput"] {
                width: 100% !important;
            }
            div[data-testid="stDataFrame"],
            div[data-testid="stDataFrameResizable"],
            div[data-testid="stDataEditor"] {
                max-width: 100%;
                overflow-x: auto !important;
            }
            div[data-testid="stDataFrame"] > div,
            div[data-testid="stDataFrameResizable"] > div,
            div[data-testid="stDataEditor"] > div {
                min-width: 720px;
            }
            .stTabs [data-baseweb="tab"] {
                padding: 0 0.68rem;
                font-size: 0.82rem;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def get_config_value(name: str, default: str = "") -> str:
    """Read a setting from the environment, then Streamlit Secrets, then the default."""
    if not name:
        return default
    value = os.getenv(name, "").strip()
    if value:
        return value
    try:
        secret_value = str(st.secrets.get(name, "") or "").strip()
    except Exception:
        secret_value = ""
    return secret_value or default


def get_secret(name: str) -> str:
    return get_config_value(name, "")


def secret_available(provider: str) -> bool:
    key_name = PROVIDER_KEY_NAMES.get(provider, "")
    return bool(key_name and get_secret(key_name))


def default_model_for(provider: str) -> str:
    """Model shown in the sidebar for a provider before the user edits it."""
    if provider == "Ollama":
        return get_config_value("OLLAMA_MODEL", DEFAULT_OLLAMA_MODEL)
    if provider == "OpenAI":
        return ALLOWED_MODELS[0]
    return get_config_value(
        PROVIDER_MODEL_NAMES.get(provider, ""),
        DEFAULT_CLOUD_MODELS.get(provider, ""),
    )


def bounded_response_tokens(value: Any) -> int:
    """Limit every model response to the configured ceiling."""
    try:
        parsed = int(value)
    except (TypeError, ValueError):
        parsed = MAX_RESPONSE_TOKENS
    return max(1, min(parsed, MAX_RESPONSE_TOKENS))


def reserve_ai_call() -> int:
    """Reserve one provider call in the current Streamlit session."""
    used = 0
    try:
        used = max(0, int(st.session_state.get(AI_CALL_COUNT_KEY, 0) or 0))
    except (AttributeError, TypeError, ValueError):
        used = 0
    if used >= MAX_AI_CALLS_PER_SESSION:
        raise LLMError(
            f"Достигнут лимит ИИ-вызовов: не более {MAX_AI_CALLS_PER_SESSION} за сессию."
        )
    try:
        st.session_state[AI_CALL_COUNT_KEY] = used + 1
    except (AttributeError, TypeError):
        pass
    return used + 1


def api_key_issue(api_key: str) -> str:
    """Validate only the shape of a cloud key. Never returns the key itself."""
    api_key = api_key.strip()
    if not api_key:
        return (
            "Для облачного режима нужен API-ключ. Добавьте его в Streamlit Secrets "
            "или введите в поле «API-ключ»."
        )
    if not api_key.isascii() or any(character.isspace() for character in api_key):
        return (
            "API-ключ содержит кириллицу, пробелы или другие недопустимые символы. "
            "В Streamlit Cloud откройте Manage app → Settings → Secrets и замените "
            "значение OPENAI_API_KEY или ANTHROPIC_API_KEY на настоящий ключ провайдера. "
            'Используйте формат: OPENAI_API_KEY = "sk-..."'
        )
    if not api_key.startswith("sk-"):
        return (
            "Значение API-ключа не похоже на ключ OpenAI или Anthropic: оно должно "
            "начинаться с «sk-». Проверьте секрет в Streamlit Cloud."
        )
    return ""


def configured_cloud_keys() -> dict[str, str]:
    return {provider: get_secret(name) for provider, name in PROVIDER_KEY_NAMES.items()}


def first_valid_cloud_provider(keys: dict[str, str]) -> str | None:
    for provider in CLOUD_PROVIDERS:
        key = keys.get(provider, "")
        if key and not api_key_issue(key):
            return provider
    return None


def initial_runtime_defaults(keys: dict[str, str]) -> tuple[str, str]:
    """Return (runtime mode, provider label) for a fresh session. No network calls."""
    provider = first_valid_cloud_provider(keys)
    if provider:
        return RUNTIME_MODE_CLOUD, CLOUD_PROVIDER_LABELS[provider]
    return RUNTIME_MODE_LOCAL, CLOUD_PROVIDER_LABELS["OpenAI"]


def apply_runtime_defaults(state: Any, keys: dict[str, str]) -> None:
    """Seed sidebar defaults once; an explicit choice in the session is never overridden."""
    mode, provider_label = initial_runtime_defaults(keys)
    if "ai_mode" not in state:
        legacy_mode = state.get("runtime_mode")
        if legacy_mode in (RUNTIME_MODE_LOCAL, RUNTIME_MODE_CLOUD):
            state["ai_mode"] = legacy_mode
        else:
            state["ai_mode"] = mode
    if "runtime_mode" not in state:
        state["runtime_mode"] = state["ai_mode"]
    if "cloud_provider" not in state:
        state["cloud_provider"] = provider_label


def ollama_reachable(endpoint: str | None = None) -> bool:
    """Return True only when a local Ollama server answers its tags endpoint."""
    base_url = (
        endpoint
        if endpoint is not None
        else get_config_value("OLLAMA_ENDPOINT", DEFAULT_OLLAMA_ENDPOINT)
    ).rstrip("/")
    try:
        response = requests.get(f"{base_url}/api/tags", timeout=(0.35, 0.5))
    except Exception:
        return False
    status_code = getattr(response, "status_code", None)
    if isinstance(status_code, int):
        return 200 <= status_code < 300
    return bool(getattr(response, "ok", False))


def _model_id(model: str) -> str:
    return model.strip().lower()


def anthropic_model_family(model: str) -> str:
    """"adaptive" (no sampling params), "legacy" (accepts temperature) or "unknown"."""
    model_id = _model_id(model)
    if model_id.startswith(ANTHROPIC_ADAPTIVE_PREFIXES):
        return "adaptive"
    if model_id.startswith(ANTHROPIC_LEGACY_PREFIXES):
        return "legacy"
    return "unknown"


def openai_model_family(model: str) -> str:
    """"reasoning" (no temperature), "legacy" (accepts temperature) or "unknown"."""
    model_id = _model_id(model)
    if model_id.startswith(OPENAI_LEGACY_PREFIXES):
        return "legacy"
    if model_id.startswith(OPENAI_REASONING_PREFIXES):
        return "reasoning"
    return "unknown"


def supports_temperature(provider: str, model: str) -> bool:
    if provider == "Anthropic":
        return anthropic_model_family(model) == "legacy"
    if provider == "OpenAI":
        return openai_model_family(model) == "legacy"
    return True


def build_anthropic_request(
    model: str,
    system_prompt: str,
    messages: list[dict[str, Any]],
    max_tokens: int,
    temperature: float,
    effort: str | None = None,
) -> dict[str, Any]:
    """Messages API kwargs compatible with the selected Claude model."""
    family = anthropic_model_family(model)
    request: dict[str, Any] = {
        "model": model,
        "system": system_prompt,
        "messages": messages,
        "max_tokens": max_tokens,
    }
    if family == "legacy":
        request["temperature"] = temperature
    else:
        # Omitting sampling parameters is valid for every Claude model.
        request["max_tokens"] = max(max_tokens, REASONING_MIN_TOKENS)
        if effort and _model_id(model).startswith(ANTHROPIC_EFFORT_PREFIXES):
            request["output_config"] = {"effort": effort}
    return request


def build_openai_request(
    model: str,
    messages: list[dict[str, Any]],
    max_tokens: int,
    temperature: float,
    json_mode: bool = False,
    effort: str | None = None,
) -> dict[str, Any]:
    """Chat Completions kwargs compatible with the selected OpenAI model."""
    family = openai_model_family(model)
    request: dict[str, Any] = {"model": model, "messages": messages}
    if family == "legacy":
        request["temperature"] = temperature
        request["max_tokens"] = max_tokens
    else:
        request["max_completion_tokens"] = max(max_tokens, REASONING_MIN_TOKENS)
        if effort and family == "reasoning":
            request["reasoning_effort"] = effort
    if json_mode:
        request["response_format"] = {"type": "json_object"}
    return request


def llm_config_issue(config: LLMConfig) -> str:
    """Return a safe, actionable configuration error for the selected provider."""
    if not config.model.strip():
        return "Укажите название модели."
    if config.mode == "local":
        if not config.endpoint.strip():
            return "Укажите адрес локального сервера Ollama."
        return ""

    return api_key_issue(config.api_key)


def render_sidebar_navigation() -> None:
    active = st.session_state.get("active_section", HOME_SECTION)
    if active not in SECTION_OPTIONS:
        active = HOME_SECTION
    with st.container(key="sidebar_section_nav"):
        st.caption("РАЗДЕЛЫ ПРОЕКТА")
        for section in SECTION_OPTIONS:
            st.button(
                section,
                icon=f":material/{SECTION_ICON_NAMES[section]}:",
                key=f"sidebar_section_{SECTION_ICON_NAMES[section]}",
                type="primary" if section == active else "secondary",
                width="stretch",
                on_click=navigate_to_section,
                args=(section,),
            )


def render_sidebar() -> LLMConfig:
    with st.sidebar:
        st.markdown(
            """
            <div class="brand-card">
                <strong>ProjectPilot AI</strong>
                <span>Аудит, чертежи, задачи и ИИ-помощник</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        render_sidebar_navigation()

        with st.container(key="sidebar_bottom_tools"):
            status_placeholder = st.empty()
            with st.expander("Как запустить"):
                st.code(
                    "pip install -r requirements.txt\n"
                    "ollama pull qwen2.5vl:3b\n"
                    "ollama serve\n"
                    "streamlit run app.py",
                    language="bash",
                )

            st.caption(
                "MVP работает в памяти текущей сессии. "
                "Для постоянного хранения подключите БД."
            )
            config = render_ai_settings()
            status_placeholder.markdown(
                ai_status_markup(config),
                unsafe_allow_html=True,
            )

    st.markdown(
        '<div class="sidebar-hover-zone" aria-hidden="true"></div>',
        unsafe_allow_html=True,
    )
    sidebar_script = """
        <script>
        (function () {
            const parentWindow = window.parent;
            const doc = parentWindow.document;
            if (!doc.querySelector('[data-testid="stApp"]')) return;
            if (parentWindow.__projectpilotSidebarGuard) return;
            parentWindow.__projectpilotSidebarGuard = true;
            let collapsedAfterSelection = false;
            let pointerX = null;
            let pointerY = null;
            const setCollapsed = (value) => {
                collapsedAfterSelection = value;
                const app = doc.querySelector('.stApp');
                if (!app) return;
                app.classList.toggle('sidebar-collapse-after-select', value);
            };
            doc.addEventListener('click', (event) => {
                const target = event.target && event.target.closest ? event.target : null;
                if (!target) return;
                if (target.closest('[data-testid="stSidebar"] .st-key-sidebar_section_nav button')) {
                    pointerX = event.clientX;
                    pointerY = event.clientY;
                    setCollapsed(true);
                }
            }, false);
            doc.addEventListener('mousemove', (event) => {
                pointerX = event.clientX;
                pointerY = event.clientY;
                if (!collapsedAfterSelection) return;
                const sidebar = doc.querySelector('[data-testid="stSidebar"]');
                if (!sidebar) return;
                const rect = sidebar.getBoundingClientRect();
                const inside = pointerX >= rect.left && pointerX <= rect.right
                    && pointerY >= rect.top && pointerY <= rect.bottom;
                if (!inside) setCollapsed(false);
            }, true);
            new parentWindow.MutationObserver(() => {
                if (!collapsedAfterSelection) return;
                const app = doc.querySelector('.stApp');
                if (app && !app.classList.contains('sidebar-collapse-after-select')) {
                    app.classList.add('sidebar-collapse-after-select');
                }
            }).observe(doc.body, { childList: true, subtree: true });
        })();
        </script>
        """
    if hasattr(st, "iframe"):
        st.iframe(sidebar_script, width=1, height=1)
    else:
        components_html(sidebar_script, height=0, width=0)
    return config


def navigate_to_section(section: str) -> None:
    st.session_state.active_section = section
    st.rerun()


def render_navigation() -> str:
    selected = st.session_state.get("active_section") or HOME_SECTION
    if selected not in SECTION_OPTIONS:
        selected = HOME_SECTION

    with st.container(key="mobile_bottom_nav"):
        nav_columns = st.columns(len(SECTION_OPTIONS), gap="small")
        for column, section in zip(nav_columns, SECTION_OPTIONS):
            with column:
                st.button(
                    "ИИ" if section == AI_ASSISTANT_SECTION else section,
                    icon=f":material/{SECTION_ICON_NAMES[section]}:",
                    key=f"mobile_section_{SECTION_ICON_NAMES[section]}",
                    type="primary" if section == selected else "secondary",
                    width="stretch",
                    on_click=navigate_to_section,
                    args=(section,),
                )
    return selected


def open_assistant_mode(mode: str) -> None:
    st.session_state.ai_assistant_mode = mode
    st.session_state.active_section = AI_ASSISTANT_SECTION
    st.rerun()


def render_quick_ai_access(config: LLMConfig, active_section: str) -> None:
    if active_section == AI_ASSISTANT_SECTION:
        return
    with st.container(
        key="quick_ai_access",
        horizontal=True,
        horizontal_alignment="right",
    ):
        with st.popover(
            "Быстрый ИИ",
            icon=":material/auto_awesome:",
            width="content",
        ):
            st.caption(
                "ИИ подключён"
                if llm_ready(config)
                else "ИИ не настроен. Доступны справка и команды по задачам."
            )
            if st.button(
                "Спросить по базе знаний",
                width="stretch",
                key="quick_ai_knowledge",
                on_click=open_assistant_mode,
                args=("База знаний",),
            ):
                pass
            if st.button(
                "Открыть Smart Commands",
                width="stretch",
                key="quick_ai_commands",
                on_click=open_assistant_mode,
                args=("Smart Commands",),
            ):
                pass
            if st.button(
                "Оценить проект",
                width="stretch",
                key="quick_ai_mentor",
                on_click=open_assistant_mode,
                args=("Оценка проекта",),
            ):
                pass
            if st.button(
                "Завершить задачу",
                width="stretch",
                key="quick_ai_close_task",
                on_click=open_assistant_mode,
                args=("Завершение задачи",),
            ):
                pass


def render_section_header(title: str, description: str) -> None:
    st.markdown(
        f"""
        <div class="section-heading">
            <h2>{html.escape(title)}</h2>
            <p>{html.escape(description)}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_step(step: str, title: str) -> None:
    st.markdown(
        f'<div class="step-label">{html.escape(step)} · {html.escape(title)}</div>',
        unsafe_allow_html=True,
    )


def render_empty_state(icon: str, text: str) -> None:
    st.markdown(
        f"""
        <div class="empty-state">
            <span class="material-symbols-rounded">{html.escape(icon)}</span>
            <span>{html.escape(text)}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )


def llm_ready(config: LLMConfig) -> bool:
    return not llm_config_issue(config)


def ai_status_markup(config: LLMConfig) -> str:
    if not llm_ready(config):
        label = "ИИ не настроен"
        state_class = "missing"
    elif config.mode == "local":
        label = "Локальный режим (Ollama)"
        state_class = "local"
    else:
        label = f"ИИ подключён · {config.provider} · {config.model}"
        state_class = "connected"
    return (
        f'<div class="ai-status {state_class}">'
        f'<span class="ai-status-dot" aria-hidden="true"></span>'
        f"{html.escape(label)}</div>"
    )


def render_ai_status(config: LLMConfig) -> None:
    st.markdown(
        ai_status_markup(config),
        unsafe_allow_html=True,
    )


def render_ai_settings() -> LLMConfig:
    configured_keys = configured_cloud_keys()
    apply_runtime_defaults(st.session_state, configured_keys)
    settings = (
        st.popover(
            "Настройки ИИ",
            icon=":material/settings:",
            width="stretch",
        )
        if hasattr(st, "popover")
        else st.expander("Настройки ИИ", expanded=not any(configured_keys.values()))
    )
    with settings:
        mode_options = [RUNTIME_MODE_CLOUD]
        if ollama_reachable():
            mode_options.append(RUNTIME_MODE_LOCAL)
        if st.session_state.get("ai_mode") not in mode_options:
            st.session_state["ai_mode"] = RUNTIME_MODE_CLOUD
        mode = st.radio(
            "Режим работы",
            mode_options,
            key="ai_mode",
            help="Локальный режим не отправляет данные внешнему провайдеру.",
        )
        st.session_state["runtime_mode"] = mode
        temperature = st.slider(
            "Температура",
            min_value=0.0,
            max_value=1.0,
            value=0.25,
            step=0.05,
            key="temperature",
            help="Ниже — стабильнее и точнее, выше — креативнее.",
        )
        if "max_tokens" in st.session_state:
            current_limit = max(600, bounded_response_tokens(st.session_state["max_tokens"]))
            if st.session_state["max_tokens"] != current_limit:
                st.session_state["max_tokens"] = current_limit
        max_tokens = st.slider(
            "Лимит ответа",
            min_value=600,
            max_value=MAX_RESPONSE_TOKENS,
            value=MAX_RESPONSE_TOKENS,
            step=100,
            key="max_tokens",
        )

        if mode == RUNTIME_MODE_LOCAL:
            endpoint = st.text_input(
                "Адрес Ollama",
                value=get_config_value("OLLAMA_ENDPOINT", DEFAULT_OLLAMA_ENDPOINT),
                key="ollama_endpoint",
            )
            local_model = st.text_input(
                "Модель Ollama",
                value=default_model_for("Ollama"),
                key="ollama_model",
                help="Сначала выполните: ollama pull qwen2.5vl:3b",
            )
            config = LLMConfig(
                mode="local",
                provider="Ollama",
                model=local_model.strip(),
                api_key="",
                endpoint=endpoint.strip(),
                temperature=temperature,
                max_tokens=max_tokens,
            )
            st.caption(
                "Для работы нужен Ollama и vision-модель, например qwen2.5vl:3b."
            )
        else:
            provider = st.selectbox(
                "Облачный провайдер",
                [CLOUD_PROVIDER_LABELS[name] for name in CLOUD_PROVIDERS],
                key="cloud_provider",
            )
            provider_name = "Anthropic" if provider.startswith("Anthropic") else "OpenAI"
            key_env = PROVIDER_KEY_NAMES[provider_name]
            model_key = f"model_{provider_name}"
            if provider_name == "OpenAI":
                if st.session_state.get(model_key) not in ALLOWED_MODELS:
                    st.session_state[model_key] = ALLOWED_MODELS[0]
                cloud_model = st.selectbox(
                    "Модель API",
                    ALLOWED_MODELS,
                    key=model_key,
                )
            else:
                cloud_model = st.text_input(
                    "Модель API",
                    value=default_model_for(provider_name),
                    key=model_key,
                )
            if cloud_model.strip() and not supports_temperature(
                provider_name, cloud_model
            ):
                st.caption(
                    "Эта модель не принимает «Температуру» — параметр не отправляется."
                )
            api_key = st.text_input(
                "API-ключ",
                type="password",
                key=f"api_key_{provider_name}",
                help=(
                    "Ключ хранится только в текущей сессии и не записывается "
                    "в проект."
                ),
            )
            if not api_key and secret_available(provider_name):
                st.caption(f"{key_env} найден в окружении или secrets.")
            config = LLMConfig(
                mode="cloud",
                provider=provider_name,
                model=cloud_model.strip(),
                api_key=api_key.strip() or get_secret(key_env),
                endpoint="",
                temperature=temperature,
                max_tokens=max_tokens,
            )
            config_issue = llm_config_issue(config)
            if config.api_key and config_issue:
                st.error(config_issue)
            st.caption(
                "В облачном режиме содержимое запросов отправляется выбранному API."
            )

        if st.button("Проверить подключение", width="stretch"):
            config_issue = llm_config_issue(config)
            if config_issue:
                st.error(config_issue)
            else:
                with st.spinner("Проверяю модель…"):
                    try:
                        answer = call_llm(
                            "Ответь одним словом: ОК",
                            config,
                            system_prompt="Ты проверяешь доступность языковой модели.",
                            max_tokens=20,
                            effort="low",
                        )
                        st.success(f"Подключение работает: {answer[:40]}")
                    except LLMError as exc:
                        st.error(str(exc))
    return config


def render_header() -> None:
    st.markdown(
        """
        <div class="page-header-copy">
            <h1>ProjectPilot AI</h1>
            <p>Аудит документов, проверка чертежей, задачи и ИИ-помощник в одном месте</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def call_llm(
    prompt: str,
    config: LLMConfig,
    system_prompt: str = "Ты полезный и точный ИИ-ассистент.",
    max_tokens: int | None = None,
    json_mode: bool = False,
    effort: str | None = None,
) -> str:
    config_issue = llm_config_issue(config)
    if config_issue:
        raise LLMError(config_issue)

    token_limit = bounded_response_tokens(
        config.max_tokens if max_tokens is None else max_tokens
    )
    reserve_ai_call()
    try:
        if config.mode == "local":
            response = requests.post(
                f"{config.endpoint.rstrip('/')}/api/chat",
                json={
                    "model": config.model,
                    "stream": False,
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": prompt},
                    ],
                    "options": {
                        "temperature": config.temperature,
                        "num_predict": token_limit,
                    },
                    **({"format": "json"} if json_mode else {}),
                },
                timeout=(5, 180),
            )
            response.raise_for_status()
            data = response.json()
            content = data.get("message", {}).get("content", "")
            if not content:
                raise LLMError("Ollama вернул пустой ответ.")
            return str(content).strip()

        if config.provider == "OpenAI":
            if OpenAI is None:
                raise LLMError("Пакет openai не установлен.")
            client = OpenAI(api_key=config.api_key)
            kwargs = build_openai_request(
                model=config.model,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": prompt},
                ],
                max_tokens=token_limit,
                temperature=config.temperature,
                json_mode=json_mode,
                effort=effort,
            )
            response = client.chat.completions.create(**kwargs)
            content = response.choices[0].message.content
            if not content:
                raise LLMError("OpenAI вернул пустой ответ.")
            return content.strip()

        if config.provider == "Anthropic":
            if Anthropic is None:
                raise LLMError("Пакет anthropic не установлен.")
            client = Anthropic(api_key=config.api_key)
            response = client.messages.create(
                **build_anthropic_request(
                    model=config.model,
                    system_prompt=system_prompt,
                    messages=[{"role": "user", "content": prompt}],
                    max_tokens=token_limit,
                    temperature=config.temperature,
                    effort=effort,
                )
            )
            content = "\n".join(
                block.text for block in response.content if getattr(block, "type", "") == "text"
            )
            if not content:
                raise LLMError("Anthropic вернул пустой ответ.")
            return content.strip()

        raise LLMError("Выбран неизвестный провайдер.")
    except requests.exceptions.ConnectionError as exc:
        raise LLMError(
            "Не удалось подключиться к Ollama. Проверьте, что `ollama serve` запущен."
        ) from exc
    except requests.exceptions.Timeout as exc:
        raise LLMError("Модель не ответила вовремя. Попробуйте меньший документ.") from exc
    except requests.exceptions.HTTPError as exc:
        message = exc.response.text[:300] if exc.response is not None else str(exc)
        raise LLMError(f"Ollama вернул ошибку: {message}") from exc
    except LLMError:
        raise
    except Exception as exc:
        safe_message = str(exc)
        if config.api_key:
            safe_message = safe_message.replace(config.api_key, "***")
        raise LLMError(f"Ошибка обращения к модели: {safe_message[:500]}") from exc


def call_vision_llm(
    prompt: str,
    image_bytes: bytes,
    mime_type: str,
    config: LLMConfig,
    system_prompt: str = "Ты анализируешь архитектурные чертежи и возвращаешь только JSON.",
    max_tokens: int | None = None,
) -> str:
    config_issue = llm_config_issue(config)
    if config_issue:
        raise LLMError(config_issue)
    token_limit = bounded_response_tokens(
        config.max_tokens if max_tokens is None else max_tokens
    )
    reserve_ai_call()
    image_b64 = base64.b64encode(image_bytes).decode("ascii")

    try:
        if config.mode == "local":
            response = requests.post(
                f"{config.endpoint.rstrip('/')}/api/chat",
                json={
                    "model": config.model,
                    "stream": False,
                    "format": "json",
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {
                            "role": "user",
                            "content": prompt,
                            "images": [image_b64],
                        },
                    ],
                    "options": {
                        "temperature": config.temperature,
                        "num_predict": token_limit,
                    },
                },
                timeout=(5, 240),
            )
            response.raise_for_status()
            content = response.json().get("message", {}).get("content", "")
            if not content:
                raise LLMError("Ollama вернул пустой ответ по чертежу.")
            return str(content).strip()

        if config.provider == "OpenAI":
            if OpenAI is None:
                raise LLMError("Пакет openai не установлен.")
            data_url = f"data:{mime_type};base64,{image_b64}"
            response = OpenAI(api_key=config.api_key).chat.completions.create(
                **build_openai_request(
                    model=config.model,
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {
                            "role": "user",
                            "content": [
                                {"type": "text", "text": prompt},
                                {
                                    "type": "image_url",
                                    "image_url": {"url": data_url, "detail": "high"},
                                },
                            ],
                        },
                    ],
                    max_tokens=token_limit,
                    temperature=config.temperature,
                    json_mode=True,
                )
            )
            content = response.choices[0].message.content
            if not content:
                raise LLMError("OpenAI вернул пустой ответ по чертежу.")
            return content.strip()

        if config.provider == "Anthropic":
            if Anthropic is None:
                raise LLMError("Пакет anthropic не установлен.")
            response = Anthropic(api_key=config.api_key).messages.create(
                **build_anthropic_request(
                    model=config.model,
                    system_prompt=system_prompt,
                    messages=[
                        {
                            "role": "user",
                            "content": [
                                {
                                    "type": "image",
                                    "source": {
                                        "type": "base64",
                                        "media_type": mime_type,
                                        "data": image_b64,
                                    },
                                },
                                {"type": "text", "text": prompt},
                            ],
                        }
                    ],
                    max_tokens=token_limit,
                    temperature=config.temperature,
                )
            )
            content = "\n".join(
                block.text for block in response.content if getattr(block, "type", "") == "text"
            )
            if not content:
                raise LLMError("Anthropic вернул пустой ответ по чертежу.")
            return content.strip()

        raise LLMError("Выбран неизвестный провайдер.")
    except requests.exceptions.ConnectionError as exc:
        raise LLMError(
            "Нет подключения к Ollama. Запустите `ollama serve` и используйте vision-модель."
        ) from exc
    except requests.exceptions.Timeout as exc:
        raise LLMError("Vision-модель не ответила вовремя. Уменьшите разрешение чертежа.") from exc
    except requests.exceptions.HTTPError as exc:
        message = exc.response.text[:300] if exc.response is not None else str(exc)
        raise LLMError(f"Ollama не принял изображение: {message}") from exc
    except LLMError:
        raise
    except Exception as exc:
        safe_message = str(exc)
        if config.api_key:
            safe_message = safe_message.replace(config.api_key, "***")
        raise LLMError(f"Ошибка vision-модели: {safe_message[:500]}") from exc


def parse_json_object(raw: str) -> dict[str, Any] | None:
    text = raw.strip()
    text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*```$", "", text)
    candidates = [text]
    first_brace = text.find("{")
    last_brace = text.rfind("}")
    if first_brace >= 0 and last_brace > first_brace:
        candidates.append(text[first_brace : last_brace + 1])
    for candidate in candidates:
        try:
            parsed = json.loads(candidate)
            if isinstance(parsed, dict):
                return parsed
        except json.JSONDecodeError:
            continue
    return None


def trim_document(text: str) -> tuple[str, bool]:
    if len(text) <= MAX_DOCUMENT_CHARS:
        return text, False
    half = MAX_DOCUMENT_CHARS // 2
    return (
        text[:half]
        + "\n\n[... СЕРЕДИНА ДОКУМЕНТА СОКРАЩЕНА ДЛЯ АНАЛИЗА ...]\n\n"
        + text[-half:],
        True,
    )


@st.cache_data(show_spinner=False)
def extract_document_bytes(file_bytes: bytes, filename: str) -> dict[str, Any]:
    if len(file_bytes) > MAX_UPLOAD_BYTES:
        raise ValueError("Файл больше 20 МБ.")
    if not file_bytes:
        raise ValueError("Файл пустой.")

    extension = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    if extension in {"txt", "md"}:
        text = ""
        for encoding in ("utf-8-sig", "utf-8", "cp1251"):
            try:
                text = file_bytes.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        if not text.strip():
            raise ValueError("Не удалось извлечь текст: файл пустой.")
        return {
            "name": filename,
            "text": text.strip(),
            "pages": 1,
            "extension": extension,
        }

    if extension == "pdf":
        try:
            document = pymupdf.open(stream=file_bytes, filetype="pdf")
            try:
                if document.needs_pass:
                    raise ValueError("PDF защищён паролем.")
                parts: list[str] = []
                for number, page in enumerate(document, start=1):
                    page_text = page.get_text("text") or ""
                    if page_text.strip():
                        parts.append(
                            f"\n\n[Страница {number}]\n{page_text.strip()}"
                        )
                text = "\n".join(parts).strip()
                if not text:
                    raise ValueError(
                        "В PDF нет извлекаемого текста. Вероятно, документ "
                        "отсканирован; требуется PDF с текстовым слоем."
                    )
                return {
                    "name": filename,
                    "text": text,
                    "pages": document.page_count,
                    "extension": extension,
                }
            finally:
                document.close()
        except ValueError:
            raise
        except Exception as exc:
            raise ValueError(f"Не удалось обработать PDF через PyMuPDF: {exc}") from exc

    if extension == "docx":
        if DocxDocument is None or DocxTable is None:
            raise ValueError(
                "Для чтения DOCX установите зависимость python-docx из requirements.txt."
            )
        try:
            document = DocxDocument(io.BytesIO(file_bytes))
            parts: list[str] = []
            content_blocks = (
                document.iter_inner_content()
                if hasattr(document, "iter_inner_content")
                else [*document.paragraphs, *document.tables]
            )
            for block in content_blocks:
                if isinstance(block, DocxTable):
                    for row in block.rows:
                        cells: list[str] = []
                        seen_cells: set[int] = set()
                        for cell in row.cells:
                            cell_id = id(cell._tc)
                            if cell_id in seen_cells:
                                continue
                            seen_cells.add(cell_id)
                            value = " ".join(cell.text.split())
                            if value:
                                cells.append(value)
                        if cells:
                            parts.append(" | ".join(cells))
                else:
                    value = block.text.strip()
                    if value:
                        parts.append(value)
            text = "\n".join(parts).strip()
            if not text:
                raise ValueError("В DOCX не найден извлекаемый текст.")
            return {
                "name": filename,
                "text": text,
                "pages": 1,
                "extension": extension,
            }
        except ValueError:
            raise
        except Exception as exc:
            raise ValueError(f"Не удалось обработать DOCX: {exc}") from exc

    raise ValueError("Поддерживаются только файлы .txt, .md, .pdf и .docx.")


def process_uploaded_files(files: list[Any] | None) -> tuple[list[dict[str, Any]], list[str]]:
    documents: list[dict[str, Any]] = []
    errors: list[str] = []
    for uploaded in files or []:
        try:
            file_bytes = uploaded.getvalue()
            if not file_bytes:
                raise ValueError("Файл не загрузился или имеет нулевой размер.")
            documents.append(extract_document_bytes(file_bytes, uploaded.name))
        except Exception as exc:
            errors.append(f"{uploaded.name}: {exc}")
    return documents, errors


SECTION_CHECKS = [
    ("Цель и ожидаемый результат", r"\b(цель|задач[аи]|результат|назначение)\b"),
    ("Целевая аудитория", r"\b(аудитор|пользовател|заказчик|потребител)\w*"),
    ("Функциональные требования", r"\b(функци|требован|сценари|возможност)\w*"),
    ("Сроки и этапы", r"\b(срок|этап|дедлайн|недел|дат[аы])\w*"),
    ("Ответственные", r"\b(ответствен|исполнител|роль|команда)\w*"),
    ("Критерии приёмки", r"\b(критери|приемк|приёмк|тест|проверк)\w*"),
    ("Риски и ограничения", r"\b(риск|ограничен|допущен|зависимост)\w*"),
    ("Ресурсы и бюджет", r"\b(бюджет|стоимост|ресурс|затрат|расход)\w*"),
]


def matching_sentence(text: str, pattern: str) -> str:
    sentences = re.split(r"(?<=[.!?])\s+|\n+", text)
    regex = re.compile(pattern, flags=re.IGNORECASE)
    for sentence in sentences:
        cleaned = sentence.strip()
        if cleaned and regex.search(cleaned):
            return cleaned[:260]
    return ""


def heuristic_document_audit(text: str, documents: list[dict[str, Any]]) -> dict[str, Any]:
    normalized = re.sub(r"\s+", " ", text)
    completeness: list[dict[str, str]] = []
    missing: list[str] = []
    for label, pattern in SECTION_CHECKS:
        present = bool(re.search(pattern, normalized, flags=re.IGNORECASE))
        completeness.append(
            {
                "section": label,
                "status": "present" if present else "missing",
                "comment": "Раздел или значимые маркеры найдены."
                if present
                else "Раздел не найден по ключевым словам.",
            }
        )
        if not present:
            missing.append(label)

    risks: list[dict[str, str]] = []
    if len(text.strip()) < 220:
        risks.append(
            {
                "level": "high",
                "title": "Документ слишком короткий для содержательного аудита",
                "evidence": f"Объём текста — {len(text.strip())} символов.",
                "impact": "Ключевые ограничения и требования могут отсутствовать.",
                "recommendation": "Добавьте полное ТЗ или используйте более подробный документ.",
            }
        )

    vague_pattern = r"\b(возможно|желательно|по возможности|при необходимости|уточнить|tbd|tba|и т\.д\.|и т\.п\.)\b"
    vague_sentence = matching_sentence(text, vague_pattern)
    if vague_sentence:
        risks.append(
            {
                "level": "medium",
                "title": "Неоднозначные требования",
                "evidence": vague_sentence,
                "impact": "Разные участники могут по-разному понять ожидаемый результат.",
                "recommendation": "Замените формулировки измеримыми критериями и однозначными условиями.",
            }
        )

    deadline_pattern = r"\b(срочно|как можно скорее|до конца|в кратчайшие сроки)\b"
    deadline_sentence = matching_sentence(text, deadline_pattern)
    has_exact_date = bool(
        re.search(r"\b\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\b|\b\d{4}-\d{2}-\d{2}\b", text)
    )
    if deadline_sentence and not has_exact_date:
        risks.append(
            {
                "level": "high",
                "title": "Срок обозначен неоднозначно",
                "evidence": deadline_sentence,
                "impact": "Высок риск сорвать контрольную дату.",
                "recommendation": "Укажите конкретную дату, время и ответственного за результат.",
            }
        )

    if re.search(r"персональн\w*\s+данн", text, flags=re.IGNORECASE):
        has_privacy = bool(
            re.search(
                r"(согласи|политик\w*\s+конфиденциальност|защит\w*\s+данн|152-фз|gdpr)",
                text,
                flags=re.IGNORECASE,
            )
        )
        if not has_privacy:
            risks.append(
                {
                    "level": "high",
                    "title": "Не описан режим обработки персональных данных",
                    "evidence": matching_sentence(text, r"персональн\w*\s+данн"),
                    "impact": "Возможны правовые и репутационные последствия.",
                    "recommendation": "Опишите основание обработки, срок хранения и меры защиты данных.",
                }
            )

    if re.search(r"\b(должен|обязан|необходимо)\b", text, flags=re.IGNORECASE):
        if "Ответственные" in missing:
            risks.append(
                {
                    "level": "medium",
                    "title": "Есть обязательные действия без ответственных",
                    "evidence": matching_sentence(text, r"\b(должен|обязан|необходимо)\b"),
                    "impact": "Требования могут остаться без владельца и срока.",
                    "recommendation": "Для каждого обязательного пункта назначьте роль и контрольную дату.",
                }
            )

    present_count = len(SECTION_CHECKS) - len(missing)
    completeness_score = round(100 * present_count / len(SECTION_CHECKS))
    file_names = ", ".join(doc["name"] for doc in documents)
    recommendations = [
        f"Добавьте раздел «{section}»." for section in missing[:4]
    ]
    if risks:
        recommendations.append("Проверьте требования с высоким риском вместе с преподавателем.")
    if not recommendations:
        recommendations.append("Структура выглядит полной; проверьте измеримость критериев приёмки.")

    return {
        "executive_summary": (
            f"Проверено файлов: {len(documents)} ({file_names}). "
            f"Найдено заполненных смысловых блоков: {present_count} из {len(SECTION_CHECKS)}."
        ),
        "completeness_score": completeness_score,
        "completeness": completeness,
        "risks": risks,
        "recommendations": recommendations,
        "questions_to_author": [
            "Какой результат считается успешным и как он измеряется?",
            "Кто принимает финальное решение по каждому этапу?",
            "Какие ограничения по срокам и ресурсам являются критичными?",
        ],
    }


def normalize_document_analysis(
    ai_result: dict[str, Any] | None,
    fallback: dict[str, Any],
) -> dict[str, Any]:
    if not ai_result:
        return fallback
    result = dict(fallback)
    if isinstance(ai_result.get("executive_summary"), str):
        result["executive_summary"] = ai_result["executive_summary"]
    try:
        result["completeness_score"] = max(
            0, min(100, int(ai_result.get("completeness_score", fallback["completeness_score"])))
        )
    except (TypeError, ValueError):
        pass
    for field in ("completeness", "risks", "recommendations", "questions_to_author"):
        if isinstance(ai_result.get(field), list) and ai_result[field]:
            result[field] = ai_result[field]
    return result


def document_prompt(text: str, file_names: list[str]) -> str:
    return f"""
Проведи аудит проектного документа или технического задания.

Файлы: {", ".join(file_names)}

Нужно:
1. Оценить комплектность документа.
2. Найти ключевые риски, противоречия и неопределённости.
3. Дать конкретные рекомендации без выдуманных фактов.
4. Отделить отсутствующие сведения от явных ошибок.

Верни ТОЛЬКО валидный JSON без markdown:
{{
  "executive_summary": "краткий вывод",
  "completeness_score": 0,
  "completeness": [
    {{"section": "название", "status": "present|partial|missing", "comment": "пояснение"}}
  ],
  "risks": [
    {{
      "level": "high|medium|low",
      "title": "краткое название",
      "evidence": "цитата или точное указание на фрагмент",
      "impact": "последствие",
      "recommendation": "конкретное действие"
    }}
  ],
  "recommendations": ["действие"],
  "questions_to_author": ["что необходимо уточнить"]
}}

Если evidence отсутствует в тексте, не выдумывай его. В completeness_score используй шкалу 0–100.

ДОКУМЕНТ:
---НАЧАЛО---
{text}
---КОНЕЦ---
""".strip()


def risk_card(risk: dict[str, Any]) -> None:
    level = str(risk.get("level", "medium")).lower()
    if level not in {"high", "medium", "low"}:
        level = "medium"
    labels = {"high": "Высокий риск", "medium": "Средний риск", "low": "Низкий риск"}
    title = html.escape(str(risk.get("title", "Риск")))
    evidence = html.escape(str(risk.get("evidence", "—")))
    impact = html.escape(str(risk.get("impact", "—")))
    recommendation = html.escape(str(risk.get("recommendation", "—")))
    st.markdown(
        f"""
        <div class="risk-card {level}">
            <div class="mini-kicker">{labels[level]}</div>
            <b>{title}</b>
            <p><strong>Основание:</strong> {evidence}</p>
            <p><strong>Влияние:</strong> {impact}</p>
            <p><strong>Что сделать:</strong> {recommendation}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def document_markdown_report(
    analysis: dict[str, Any],
    documents: list[dict[str, Any]],
    truncated: bool,
) -> str:
    lines = [
        "# Отчёт об аудите документов",
        "",
        analysis.get("executive_summary", ""),
        "",
        f"**Комплектность:** {analysis.get('completeness_score', 0)}/100",
    ]
    if truncated:
        lines.append("\n> Длинный текст был сокращён для отправки модели.")
    lines.extend(["", "## Файлы", ""])
    for document in documents:
        lines.append(
            f"- {document['name']} — {document['pages']} стр., {len(document['text'])} символов"
        )
    lines.extend(["", "## Риски", ""])
    risks = analysis.get("risks", [])
    if not risks:
        lines.append("Явных рисков не обнаружено.")
    for risk in risks:
        lines.extend(
            [
                f"### [{risk.get('level', 'medium')}] {risk.get('title', 'Риск')}",
                f"- Основание: {risk.get('evidence', '—')}",
                f"- Влияние: {risk.get('impact', '—')}",
                f"- Рекомендация: {risk.get('recommendation', '—')}",
                "",
            ]
        )
    lines.extend(["## Рекомендации", ""])
    for item in analysis.get("recommendations", []):
        lines.append(f"- {item}")
    lines.extend(["", "## Вопросы автору", ""])
    for item in analysis.get("questions_to_author", []):
        lines.append(f"- {item}")
    return "\n".join(lines)


def normalize_task_status(status: Any) -> str:
    normalized = TASK_STATUS_ALIASES.get(str(status), str(status))
    return normalized if normalized in TASK_STATUSES else "К выполнению"


def add_task(
    title: str,
    owner: str = "Команда",
    module: str = "Общая работа",
    priority: str = "Средний",
    status: str = "К выполнению",
    due_days: int = 7,
    source: str = "Вручную",
) -> bool:
    title = title.strip()
    if not title:
        return False
    if any(task["title"].casefold() == title.casefold() for task in st.session_state.tasks):
        return False
    st.session_state.task_counter += 1
    st.session_state.tasks.append(
        {
            "id": f"T-{st.session_state.task_counter:03d}",
            "title": title,
            "owner": owner,
            "module": module,
            "status": normalize_task_status(status),
            "priority": priority if priority in TASK_PRIORITIES else "Средний",
            "due_date": (date.today() + timedelta(days=due_days)).isoformat(),
            "estimate_hours": 2.0,
            "source": source,
        }
    )
    return True


def set_task_status(
    tasks: list[dict[str, Any]],
    task_id: str,
    status: str,
) -> list[dict[str, Any]]:
    """Return a new task list with one task status updated."""
    if status not in TASK_STATUSES:
        return [dict(task) for task in tasks]
    return [
        {**task, "status": status} if task.get("id") == task_id else dict(task)
        for task in tasks
    ]


def starter_tasks() -> list[dict[str, Any]]:
    today = date.today()
    rows = [
        (
            "Провести 5 интервью с пользователями",
            "Аналитик",
            "Исследование",
            "В работе",
            "Высокий",
            2,
        ),
        (
            "Собрать корпус документов и тестовые сценарии",
            "ИИ-инженер",
            "ИИ-помощник",
            "В работе",
            "Критический",
            4,
        ),
        (
            "Реализовать загрузку и извлечение текста",
            "Разработчик",
            "Документы",
            "Готово",
            "Высокий",
            -1,
        ),
        (
            "Описать архитектуру и промпты",
            "Руководитель",
            "Документация",
            "Проверка",
            "Высокий",
            3,
        ),
        (
            "Подготовить презентацию на 10–12 слайдов",
            "Дизайнер/спикер",
            "Защита",
            "К выполнению",
            "Средний",
            10,
        ),
        (
            "Записать демо-видео на 2–3 минуты",
            "Дизайнер/спикер",
            "Защита",
            "К выполнению",
            "Средний",
            12,
        ),
    ]
    tasks = []
    for index, row in enumerate(rows, start=1):
        title, owner, module, status, priority, due_offset = row
        tasks.append(
            {
                "id": f"T-{index:03d}",
                "title": title,
                "owner": owner,
                "module": module,
                "status": status,
                "priority": priority,
                "due_date": (today + timedelta(days=due_offset)).isoformat(),
                "estimate_hours": 3.0,
                "source": "Стартовый план",
            }
        )
    return tasks


def starter_knowledge() -> list[dict[str, Any]]:
    return [
        {
            "id": "builtin-1",
            "title": "Документация экзаменационного проекта",
            "tags": "документация разделы страницы регламент",
            "content": (
                "Согласно вводным данным пользователя, итоговый документ должен иметь объём "
                "10–20 страниц и 11 обязательных разделов: аннотация, проблема и пользователь, "
                "аналоги, сценарий, ИИ-модели и промпты, архитектура, тестирование на пяти "
                "пользователях, экономика, риски и этика, а также итоговые материалы."
            ),
            "builtin": True,
        },
        {
            "id": "builtin-2",
            "title": "Контрольная точка КТ1",
            "tags": "кт1 заявка паспорт команда 11 неделя",
            "content": (
                "Согласно вводным данным пользователя, КТ1 запланирована на 11-й неделе "
                "и включает заявку и паспорт команды по Приложению В. Точные дату, формат "
                "отправки и перечень полей нужно сверять с актуальным официальным положением "
                "университета. Ассистент не должен придумывать дедлайны."
            ),
            "builtin": True,
        },
        {
            "id": "builtin-3",
            "title": "Защита и демонстрация",
            "tags": "защита презентация слайды видео демо доклад",
            "content": (
                "Рекомендуемый формат защиты: презентация на 10–12 слайдов, доклад около "
                "7 минут и демонстрационное видео на 2–3 минуты. Видео должно показывать "
                "полный сценарий: запрос пользователя, работу ИИ, результат и проверку качества."
            ),
            "builtin": True,
        },
        {
            "id": "builtin-4",
            "title": "Как работает ИИ в этом прототипе",
            "tags": "ии модель ollama openai claude промпт архитектура",
            "content": (
                "Прототип поддерживает локальную модель через Ollama и облачные API OpenAI "
                "или Anthropic. Для документов используются структурированный JSON и "
                "эвристики; для проекта — оценка по критериям; для чата — поиск по базе "
                "знаний и языковая модель. Ответы о правилах должны ссылаться на источник."
            ),
            "builtin": True,
        },
    ]


def file_extension(name: str) -> str:
    return name.rsplit(".", 1)[-1].casefold() if "." in name else ""


def russian_file_word(value: int) -> str:
    value = abs(int(value))
    if value % 10 == 1 and value % 100 != 11:
        return "файла"
    return "файлов"


def russian_task_word(value: int) -> str:
    value = abs(int(value))
    if value % 10 == 1 and value % 100 != 11:
        return "задача"
    if value % 10 in {2, 3, 4} and value % 100 not in {12, 13, 14}:
        return "задачи"
    return "задач"


def infer_material_category(name: str) -> str:
    """Suggest the working section for a newly uploaded project material."""
    lower_name = name.casefold()
    extension = file_extension(name)
    if extension in {"png", "jpg", "jpeg"}:
        return DRAWING_SECTION
    if any(
        token in lower_name
        for token in ("чертеж", "чертёж", "план", "план-", "plan", "drawing", "схема")
    ):
        return DRAWING_SECTION
    if any(
        token in lower_name
        for token in (
            "регламент",
            "инструкц",
            "положен",
            "методич",
            "расписан",
            "правил",
            "regulation",
            "guide",
        )
    ):
        return KNOWLEDGE_CATEGORY
    return DOCUMENT_SECTION


def material_route_reason(name: str, category: str) -> str:
    extension = file_extension(name)
    if category == DRAWING_SECTION and extension in {"png", "jpg", "jpeg"}:
        return "Загружено растровое изображение плана."
    if category == DRAWING_SECTION:
        return "Название файла указывает на чертёж или планировку."
    if category == KNOWLEDGE_CATEGORY:
        return "Название файла похоже на регламент или учебную инструкцию."
    return "Файл похож на проектный документ или техническое задание."


def register_project_material(
    name: str,
    category: str | None = None,
    source: str = "Загрузка",
    status: str = "Доступен",
) -> dict[str, Any]:
    category = category if category in MATERIAL_CATEGORIES else infer_material_category(name)
    digest = hashlib.sha1(name.casefold().encode("utf-8")).hexdigest()[:10]
    material = {
        "id": f"M-{digest}",
        "name": name,
        "extension": file_extension(name).upper() or "—",
        "category": category,
        "uploaded_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
        "status": status,
        "source": source,
        "suggested_category": infer_material_category(name),
    }
    existing = next(
        (
            item
            for item in st.session_state.project_materials
            if item.get("name", "").casefold() == name.casefold()
            and item.get("category") == category
        ),
        None,
    )
    if existing:
        existing.update(
            {
                "uploaded_at": material["uploaded_at"],
                "status": status,
                "source": source,
            }
        )
    else:
        st.session_state.project_materials.append(material)
    return material


def next_weekday(day_index: int, today: date) -> date:
    offset = (day_index - today.weekday()) % 7
    return today + timedelta(days=offset or 7)


def parse_due_date_phrase(text: str, today: date | None = None) -> date | None:
    today = today or date.today()
    normalized = text.casefold().replace("ё", "е")
    if "послезавтра" in normalized:
        return today + timedelta(days=2)
    if re.search(r"\bзавтра\b", normalized):
        return today + timedelta(days=1)
    if re.search(r"\bсегодня\b", normalized):
        return today
    relative = re.search(r"через\s+(\d{1,2})\s+(?:день|дня|дней)", normalized)
    if relative:
        return today + timedelta(days=max(0, int(relative.group(1))))
    weekday_map = {
        "понедельник": 0,
        "вторник": 1,
        "сред": 2,
        "четверг": 3,
        "пятниц": 4,
        "суббот": 5,
        "воскрес": 6,
    }
    for token, day_index in weekday_map.items():
        if token in normalized:
            return next_weekday(day_index, today)
    iso_match = re.search(r"\b(20\d{2})-(\d{1,2})-(\d{1,2})\b", normalized)
    if iso_match:
        try:
            return date(
                int(iso_match.group(1)),
                int(iso_match.group(2)),
                int(iso_match.group(3)),
            )
        except ValueError:
            return None
    dotted_match = re.search(r"\b(\d{1,2})[./](\d{1,2})[./](20\d{2})\b", normalized)
    if dotted_match:
        try:
            return date(
                int(dotted_match.group(3)),
                int(dotted_match.group(2)),
                int(dotted_match.group(1)),
            )
        except ValueError:
            return None
    return None


def find_task_for_command(
    command_text: str,
    tasks: list[dict[str, Any]],
) -> dict[str, Any] | None:
    id_match = re.search(r"\bT-\d{3,}\b", command_text, flags=re.IGNORECASE)
    if id_match:
        task_id = id_match.group(0).upper()
        return next((task for task in tasks if task.get("id") == task_id), None)
    normalized = command_text.casefold()
    exact = next(
        (
            task
            for task in tasks
            if task.get("title", "").casefold() in normalized
            and len(task.get("title", "")) >= 8
        ),
        None,
    )
    if exact:
        return exact
    command_tokens = tokenize(command_text)
    candidates = []
    for task in tasks:
        title_tokens = tokenize(str(task.get("title", "")))
        overlap = command_tokens & title_tokens
        if overlap:
            candidates.append((len(overlap), len(title_tokens), task))
    candidates.sort(key=lambda item: (item[0], -item[1]), reverse=True)
    return candidates[0][2] if candidates and candidates[0][0] >= 2 else None


def task_priority_from_command(command_text: str) -> str:
    normalized = command_text.casefold()
    for priority, markers in {
        "Критический": ("критич",),
        "Высокий": ("высок", "важн"),
        "Низкий": ("низк", "неважн"),
        "Средний": ("средн",),
    }.items():
        if any(marker in normalized for marker in markers):
            return priority
    return "Средний"


def task_status_from_command(command_text: str) -> str | None:
    normalized = command_text.casefold().replace("ё", "е")
    if re.search(r"\bготово\b", normalized):
        return "Готово"
    if "проверк" in normalized:
        return "Проверка"
    if "в работ" in normalized or "работу" in normalized:
        return "В работе"
    if "в задач" in normalized or "бэклог" in normalized:
        return "К выполнению"
    return None


def task_title_from_command(command_text: str) -> str:
    text = re.sub(
        r"^\s*(?:пожалуйста,\s*)?(?:создай|добавь|заведи|новая)\s+задачу\s*[:\-]?\s*",
        "",
        command_text.strip(),
        flags=re.IGNORECASE,
    )
    text = re.split(
        r"\s+(?:срок|дедлайн|приоритет|ответственный)\b",
        text,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    text = text.strip(" .,:;—-")
    return text[:180]


def subtasks_from_command(command_text: str) -> list[str]:
    tail = command_text
    if ":" in tail:
        tail = tail.split(":", 1)[1]
    else:
        tail = re.sub(r"^.*?разбей\s+задачу[^,]*,?", "", tail, flags=re.IGNORECASE)
    parts = re.split(r"\s*;\s*|\s*,\s*|\s+и\s+", tail)
    cleaned = []
    for part in parts:
        value = re.sub(r"^на\s+подзадачи\s*", "", part.strip(), flags=re.IGNORECASE)
        value = value.strip(" .")
        if value and "T-" not in value.upper():
            cleaned.append(value[:100])
    if len(cleaned) < 2:
        cleaned = [
            "Подготовить материалы",
            "Выполнить основную работу",
            "Проверить результат",
        ]
    return cleaned[:6]


def parse_smart_command(
    command_text: str,
    tasks: list[dict[str, Any]],
    today: date | None = None,
) -> dict[str, Any]:
    command = command_text.strip()
    normalized = command.casefold().replace("ё", "е")
    today = today or date.today()
    if not command:
        return {"action": "unknown", "message": "Введите команду"}
    if "план" in normalized and "недел" in normalized:
        return {"action": "plan_week", "needs_confirmation": False}
    if (
        "что" in normalized
        and ("сегодня" in normalized or "сделать" in normalized)
    ) or normalized.startswith("план на сегодня"):
        return {"action": "plan_today", "needs_confirmation": False}
    if "прогресс" in normalized or "готовност" in normalized:
        return {"action": "progress", "needs_confirmation": False}
    if "что осталось" in normalized or "осталось сделать" in normalized:
        return {"action": "remaining", "needs_confirmation": False}
    if "найди ошиб" in normalized or "покажи ошиб" in normalized:
        return {"action": "find_errors", "needs_confirmation": False}
    if "изучи" in normalized and "документ" in normalized:
        return {"action": "study_document", "needs_confirmation": False}
    if "напомн" in normalized or "просроч" in normalized:
        return {"action": "reminders", "needs_confirmation": False}
    if normalized.startswith("объясни "):
        topic = re.sub(r"^объясни\s+", "", command, flags=re.IGNORECASE).strip()
        return {
            "action": "explain_topic",
            "needs_confirmation": False,
            "topic": topic,
        }

    if re.search(r"\b(создай|добавь|заведи|новая)\s+задачу\b", normalized):
        title = task_title_from_command(command)
        if not title:
            return {"action": "unknown", "message": "Не удалось определить название задачи."}
        due = parse_due_date_phrase(command, today)
        return {
            "action": "create_task",
            "needs_confirmation": False,
            "title": title,
            "priority": task_priority_from_command(command),
            "due_date": due.isoformat() if due else None,
            "owner": "Команда",
        }

    task = find_task_for_command(command, tasks)
    if task is None:
        return {
            "action": "unknown",
            "message": (
                "Не нашёл задачу. Укажите ID, например T-001, или название задачи."
            ),
        }

    if "удали" in normalized:
        return {
            "action": "delete_task",
            "needs_confirmation": True,
            "task_id": task["id"],
        }

    if "разб" in normalized and ("задач" in normalized or "подзадач" in normalized):
        return {
            "action": "split_task",
            "needs_confirmation": True,
            "task_id": task["id"],
            "subtasks": subtasks_from_command(command),
        }

    if "переимен" in normalized:
        rename_match = re.search(r"\bв\s+(.{3,180})$", command, flags=re.IGNORECASE)
        if rename_match:
            return {
                "action": "rename_task",
                "needs_confirmation": True,
                "task_id": task["id"],
                "title": rename_match.group(1).strip(" ."),
            }

    if "ответствен" in normalized:
        owner_match = re.search(
            r"(?:назначь\s+)?ответственн\w*\s*[:\-]?\s*(.+)$",
            command,
            flags=re.IGNORECASE,
        )
        if owner_match:
            owner = owner_match.group(1)
            owner = re.sub(r"\bT-\d{3,}\b", "", owner, flags=re.IGNORECASE)
            owner = owner.strip(" :,-")
            if owner:
                return {
                    "action": "change_owner",
                    "needs_confirmation": True,
                    "task_id": task["id"],
                    "owner": owner[:80],
                }

    target_status = task_status_from_command(command)
    if target_status and (
        "статус" in normalized
        or "переведи" in normalized
        or "перенеси в" in normalized
        or "отметь" in normalized
    ):
        return {
            "action": "change_status",
            "needs_confirmation": True,
            "task_id": task["id"],
            "status": target_status,
        }

    due = parse_due_date_phrase(command, today)
    if due and (
        "перен" in normalized
        or "срок" in normalized
        or "дедлайн" in normalized
    ):
        return {
            "action": "reschedule_task",
            "needs_confirmation": True,
            "task_id": task["id"],
            "due_date": due.isoformat(),
        }

    if "приоритет" in normalized:
        return {
            "action": "change_priority",
            "needs_confirmation": True,
            "task_id": task["id"],
            "priority": task_priority_from_command(command),
        }

    return {
        "action": "unknown",
        "message": (
            "Не понял команду. Попробуйте: «Что мне нужно сделать сегодня?», "
            "«Создай задачу: проверить ТЗ, срок завтра, приоритет высокий» "
            "или «Разбей T-002 на подзадачи: собрать данные; проверить результат»."
        ),
    }


def smart_command_preview(parsed: dict[str, Any], tasks: list[dict[str, Any]]) -> str:
    action = parsed.get("action")
    task = next(
        (item for item in tasks if item.get("id") == parsed.get("task_id")),
        None,
    )
    if action == "reschedule_task" and task:
        return (
            f"Перенести «{task.get('title')}» на "
            f"{date.fromisoformat(parsed['due_date']).strftime('%d.%m.%Y')}?"
        )
    if action == "change_priority" and task:
        return (
            f"Изменить приоритет «{task.get('title')}» "
            f"на «{parsed.get('priority')}»?"
        )
    if action == "split_task" and task:
        children = "\n".join(f"- {item}" for item in parsed.get("subtasks", []))
        return f"Создать подзадачи для «{task.get('title')}»?\n\n{children}"
    if action == "delete_task" and task:
        return f"Удалить задачу «{task.get('title')}»? Это действие можно отменить."
    if action == "rename_task" and task:
        return f"Переименовать «{task.get('title')}» в «{parsed.get('title')}»?"
    if action == "change_owner" and task:
        return f"Назначить ответственным за «{task.get('title')}»: {parsed.get('owner')}?"
    if action == "change_status" and task:
        return f"Изменить статус «{task.get('title')}» на «{parsed.get('status')}»?"
    return "Подтвердить выполнение команды?"


def execute_smart_command(
    parsed: dict[str, Any],
    config: LLMConfig | None = None,
) -> tuple[str, bool]:
    action = parsed.get("action")
    tasks = st.session_state.tasks
    if action == "plan_today":
        today = date.today()
        due_items: list[tuple[date, dict[str, Any]]] = []
        upcoming_items: list[tuple[date, dict[str, Any]]] = []
        for task in tasks:
            if task.get("status") == "Готово":
                continue
            try:
                due_date = date.fromisoformat(str(task.get("due_date", "")))
            except (TypeError, ValueError):
                continue
            if due_date <= today:
                due_items.append((due_date, task))
            else:
                upcoming_items.append((due_date, task))
        due_items.sort(
            key=lambda item: (
                task_urgency(item[1])["rank"],
                item[0],
                str(item[1].get("id", "")),
            )
        )
        items = [task for _, task in due_items[:7]]
        if not items:
            if upcoming_items:
                nearest_date, nearest = min(
                    upcoming_items,
                    key=lambda item: (item[0], str(item[1].get("id", ""))),
                )
                nearest_label = f"{nearest.get('id', '')} · {nearest.get('title', 'Задача')}"
                return (
                    "На сегодня задач нет. Ближайшая: "
                    f"{nearest_label.strip(' ·')} — {nearest_date.strftime('%d.%m.%Y')}.",
                    False,
                )
            return "На сегодня задач нет. Ближайшая: не запланирована.", False
        plan = "\n".join(
            f"{index}. **{task['id']} · {task['title']}** — "
            f"{task_urgency(task)['label']}, {task.get('owner', 'Команда')}"
            for index, task in enumerate(items, start=1)
        )
        return f"### План на сегодня\n\n{plan}", False
    if action == "plan_week":
        limit = date.today() + timedelta(days=7)
        items = [
            task
            for task in tasks
            if task.get("status") != "Готово"
            and task.get("due_date")
            and str(task.get("due_date")) <= limit.isoformat()
        ]
        items.sort(key=lambda task: (task.get("due_date", ""), task_urgency(task)["rank"]))
        if not items:
            return "На ближайшую неделю задач со сроком нет.", False
        groups: dict[str, list[dict[str, Any]]] = {}
        for task in items:
            groups.setdefault(str(task.get("due_date")), []).append(task)
        lines = ["### План на неделю", ""]
        for due_date, group in groups.items():
            lines.append(f"**{date.fromisoformat(due_date).strftime('%d.%m.%Y')}**")
            lines.extend(
                f"- {task['id']} · {task['title']} · {task.get('priority', 'Средний')}"
                for task in group
            )
            lines.append("")
        return "\n".join(lines).strip(), False
    if action == "progress":
        readiness, done, overdue = readiness_metrics(tasks)
        open_count = sum(1 for task in tasks if task.get("status") != "Готово")
        return (
            f"**Готовность MVP:** {readiness:.0f}%\n\n"
            f"- Открытых задач: {open_count}\n"
            f"- Завершено: {done}\n"
            f"- Просрочено: {overdue}",
            False,
        )
    if action == "find_errors":
        issues = []
        if st.session_state.doc_analysis:
            for risk in st.session_state.doc_analysis.get("risks", [])[:8]:
                issues.append(
                    f"- **Документы:** {risk.get('title', 'Риск')} · "
                    f"{risk.get('level', 'medium')}"
                )
        if st.session_state.drawing_analysis:
            for finding in st.session_state.drawing_analysis.get("findings", []):
                if finding.get("severity") in {"error", "warning"}:
                    issues.append(
                        f"- **Чертежи:** {finding.get('title', 'Замечание')} · "
                        f"{finding.get('severity')}"
                    )
        if st.session_state.mentor_result:
            for weakness in st.session_state.mentor_result.get("weaknesses", [])[:5]:
                issues.append(f"- **Проект:** {weakness}")
        if not issues:
            return (
                "Пока нет результатов проверки. Сначала запустите аудит документов, "
                "проверку чертежа или оценку проекта.",
                False,
            )
        return "### Найденные проблемы\n\n" + "\n".join(issues[:20]), False
    if action == "study_document":
        analysis = st.session_state.doc_analysis
        if not analysis and st.session_state.document_text:
            analysis = heuristic_document_audit(
                st.session_state.document_text,
                st.session_state.documents,
            )
        if not analysis:
            return (
                "В текущей сессии нет загруженного документа. Откройте «Документы», "
                "загрузите файл и запустите проверку.",
                False,
            )
        risks = analysis.get("risks", [])
        missing = [
            item.get("section", "Раздел")
            for item in analysis.get("completeness", [])
            if str(item.get("status", "")).lower() == "missing"
        ]
        return (
            f"### Краткий разбор документа\n\n"
            f"- Комплектность: **{analysis.get('completeness_score', 0)}/100**\n"
            f"- Рисков: **{len(risks)}**\n"
            f"- Отсутствующих разделов: **{len(missing)}**\n\n"
            f"{analysis.get('executive_summary', 'Краткий вывод не сформирован.')}",
            False,
        )
    if action == "explain_topic":
        topic = str(parsed.get("topic", "")).strip()
        sources = retrieve_knowledge(topic)
        if not sources:
            return (
                "В базе знаний нет подходящего источника. Добавьте материал по теме "
                "и повторите команду.",
                False,
            )
        if config and llm_ready(config):
            try:
                answer = call_llm(
                    student_prompt(
                        f"Объясни простым языком: {topic}",
                        sources,
                    ),
                    config,
                    system_prompt=(
                        "Ты объясняешь материал простым языком только по источнику."
                    ),
                )
                return answer, False
            except LLMError as exc:
                return (
                    f"Модель недоступна: {exc}\n\n"
                    + "\n\n".join(
                        f"**{document['title']}**\n{document['content'][:900]}"
                        for document in sources[:2]
                    ),
                    False,
                )
        return (
            "\n\n".join(
                f"**{document['title']}**\n{document['content'][:900]}"
                for document in sources[:2]
            ),
            False,
        )
    if action == "remaining":
        items = sorted(
            [task for task in tasks if task.get("status") != "Готово"],
            key=lambda task: (task_urgency(task)["rank"], task.get("due_date", "")),
        )
        if not items:
            return "Все задачи завершены.", False
        lines = "\n".join(
            f"- {task['id']} · {task['title']} · {task.get('status', 'К выполнению')}"
            for task in items[:12]
        )
        return f"Осталось выполнить: {len(items)}.\n\n{lines}", False
    if action == "reminders":
        items = [
            task
            for task in tasks
            if task.get("status") != "Готово"
            and task_urgency(task)["level"] in {"overdue", "today", "urgent"}
        ]
        items.sort(key=lambda task: (task_urgency(task)["rank"], task.get("due_date", "")))
        if not items:
            return "Срочных и просроченных задач сейчас нет.", False
        lines = "\n".join(
            f"- **{task['id']} · {task['title']}** — {task_urgency(task)['label']}"
            for task in items
        )
        return f"### Напоминания\n\n{lines}", False
    if action == "create_task":
        due_date = (
            date.fromisoformat(parsed["due_date"])
            if parsed.get("due_date")
            else date.today() + timedelta(days=7)
        )
        due_days = max(0, (due_date - date.today()).days)
        if not add_task(
            title=parsed.get("title", ""),
            owner=parsed.get("owner", "Команда"),
            module="Smart Commands",
            priority=parsed.get("priority", "Средний"),
            due_days=due_days,
            source="Smart Commands",
        ):
            return "Такая задача уже существует или название пустое.", False
        created = st.session_state.tasks[-1]
        st.session_state.smart_command_undo = {
            "tasks": copy.deepcopy(tasks[:-1]),
            "task_counter": st.session_state.task_counter - 1,
            "label": f"создание задачи {created['id']}",
        }
        return (
            f"Создана задача **{created['id']} · {created['title']}**.\n\n"
            f"Приоритет: {created['priority']}. Срок: {created['due_date']}.",
            True,
        )

    task = next(
        (item for item in tasks if item.get("id") == parsed.get("task_id")),
        None,
    )
    if task is None:
        return "Задача не найдена.", False
    snapshot = {
        "tasks": copy.deepcopy(tasks),
        "task_counter": st.session_state.task_counter,
        "label": SMART_COMMAND_ACTION_LABELS.get(action, "изменение данных"),
    }
    if action == "reschedule_task":
        task["due_date"] = parsed["due_date"]
        st.session_state.smart_command_undo = snapshot
        return (
            f"Задача **{task['id']} · {task['title']}** перенесена на "
            f"{date.fromisoformat(task['due_date']).strftime('%d.%m.%Y')}.",
            True,
        )
    if action == "rename_task":
        new_title = str(parsed.get("title", "")).strip()
        if not new_title:
            return "Не удалось определить новое название.", False
        if any(
            item.get("id") != task["id"]
            and item.get("title", "").casefold() == new_title.casefold()
            for item in tasks
        ):
            return "Задача с таким названием уже существует.", False
        task["title"] = new_title
        st.session_state.smart_command_undo = snapshot
        return f"Задача **{task['id']}** переименована в «{new_title}».", True
    if action == "change_owner":
        task["owner"] = str(parsed.get("owner", "Команда")).strip() or "Команда"
        st.session_state.smart_command_undo = snapshot
        return (
            f"Ответственный за **{task['id']} · {task['title']}**: {task['owner']}.",
            True,
        )
    if action == "change_status":
        target_status = normalize_task_status(parsed.get("status"))
        task["status"] = target_status
        st.session_state.smart_command_undo = snapshot
        return (
            f"Статус **{task['id']} · {task['title']}** изменён на «{target_status}».",
            True,
        )
    if action == "delete_task":
        st.session_state.tasks = [
            item for item in tasks if item.get("id") != task["id"]
        ]
        st.session_state.smart_command_undo = snapshot
        return f"Задача **{task['id']} · {task['title']}** удалена.", True
    if action == "change_priority":
        task["priority"] = parsed["priority"]
        st.session_state.smart_command_undo = snapshot
        return (
            f"Приоритет задачи **{task['id']} · {task['title']}** "
            f"изменён на «{task['priority']}».",
            True,
        )
    if action == "split_task":
        added = 0
        original_due = task.get("due_date", "")
        try:
            due_days = max(0, (date.fromisoformat(original_due) - date.today()).days)
        except (TypeError, ValueError):
            due_days = 5
        for index, title in enumerate(parsed.get("subtasks", []), start=1):
            if add_task(
                title=f"{task['title']}: {index}. {title}",
                owner=task.get("owner", "Команда"),
                module=task.get("module", "Общая работа"),
                priority=task.get("priority", "Средний"),
                status=task.get("status", "К выполнению"),
                due_days=due_days,
                source="Smart Commands",
            ):
                added += 1
        if added:
            st.session_state.smart_command_undo = snapshot
            return f"Для задачи **{task['id']}** создано подзадач: {added}.", True
        return "Подзадачи уже существуют.", False
    return str(parsed.get("message", "Команда не выполнена.")), False


def initialize_state() -> None:
    defaults: dict[str, Any] = {
        "active_section": HOME_SECTION,
        "documents": [],
        "doc_analysis": None,
        "document_text": "",
        "doc_truncated": False,
        "doc_source_files": [],
        "project_profile": {
            "name": "ProjectPilot AI",
            "goal": (
                "Сократить время первичной проверки проектной документации и заранее "
                "находить пропущенные требования."
            ),
            "audience": "Молодые архитекторы, инженеры и небольшие проектные бюро.",
            "functions": (
                "Загрузка документов\n"
                "Извлечение параметров объекта\n"
                "Поиск применимых норм\n"
                "Формирование отчёта о рисках\n"
                "Экспорт рекомендаций"
            ),
            "stage": "MVP",
            "constraints": "2–3 недели, команда из 3–4 студентов, локальная модель",
        },
        "mentor_result": None,
        "mentor_error": "",
        "mentor_mode": "",
        "tasks": starter_tasks(),
        "task_counter": 6,
        "knowledge_docs": starter_knowledge(),
        "drawing_norms_text": DEFAULT_DRAWING_NORMS,
        "drawing_analysis": None,
        "drawing_overlay_bytes": None,
        "drawing_source_hash": "",
        "drawing_source_name": "",
        "drawing_checker": "",
        "project_materials": [],
        "project_material_upload_seen": [],
        "smart_command_history": [],
        "smart_command_pending": None,
        "smart_command_undo": None,
        "smart_command_last_result": "",
        "chat_messages": [
            {
                "role": "assistant",
                "content": (
                    "Здравствуйте! Я помогу найти ответ в загруженной базе знаний. "
                    "Для вопросов о сроках сначала добавьте актуальный регламент или расписание."
                ),
                "sources": [],
            }
        ],
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value
    for task in st.session_state.tasks:
        task["status"] = normalize_task_status(task.get("status"))
    if st.session_state.active_section not in SECTION_OPTIONS:
        st.session_state.active_section = LEGACY_SECTION_MAP.get(
            st.session_state.active_section,
            HOME_SECTION,
        )


def render_document_module(config: LLMConfig) -> None:
    render_section_header(
        "Анализ документов и ТЗ",
        "Проверяет комплектность, риски и неоднозначные требования в проектных материалах.",
    )

    render_step("Шаг 1", "Загрузка")
    files = st.file_uploader(
        "Перетащите файл или выберите",
        type=["txt", "md", "pdf", "docx"],
        accept_multiple_files=True,
        key="document_uploader",
        help=(
            "До 20 МБ на файл. PDF должен содержать текстовый слой; "
            "из DOCX извлекаются абзацы и таблицы."
        ),
    )
    st.caption("до 20 МБ · TXT, MD, PDF, DOCX")

    if files:
        documents, errors = process_uploaded_files(files)
        if errors:
            for error in errors:
                st.error(error)
        if documents:
            st.session_state.documents = documents
            st.session_state.doc_source_files = [doc["name"] for doc in documents]
            st.session_state.document_text = "\n\n".join(
                f"=== {doc['name']} ===\n{doc['text']}" for doc in documents
            )
            for document in documents:
                register_project_material(
                    document["name"],
                    DOCUMENT_SECTION,
                    source="Раздел «Документы»",
                    status="Текст извлечён",
                )
            st.success(
                f"Извлечён текст из {len(documents)} "
                f"{russian_file_word(len(documents))}."
            )
            stat_columns = st.columns(3)
            total_pages = sum(doc["pages"] for doc in documents)
            stat_columns[0].metric("Файлов", len(documents))
            stat_columns[1].metric("Страниц", total_pages)
            stat_columns[2].metric(
                "Символов", f"{len(st.session_state.document_text):,}".replace(",", " ")
            )
            with st.expander("Предпросмотр извлечённого текста"):
                selected_name = st.selectbox(
                    "Файл",
                    [doc["name"] for doc in documents],
                    key="preview_document",
                )
                selected = next(doc for doc in documents if doc["name"] == selected_name)
                st.text_area(
                    "Текст",
                    value=selected["text"][:12_000],
                    height=260,
                    disabled=True,
                    key=f"preview_{hashlib.md5(selected_name.encode()).hexdigest()}",
                )

    documents = st.session_state.documents
    text = st.session_state.document_text
    if not text:
        render_empty_state(
            "upload_file",
            "Загрузите документ, чтобы проверить комплектность, риски и рекомендации.",
        )
        return

    render_step("Шаг 2", "Параметры")
    with st.expander("Параметры проверки", expanded=False):
        analysis_mode = st.radio(
            "Способ проверки",
            ["Структурная проверка", "ИИ-аудит"],
            index=1 if llm_ready(config) else 0,
            horizontal=True,
            key="document_analysis_mode",
        )
        if not llm_ready(config):
            st.caption(
                "ИИ-аудит недоступен без настроенной модели. "
                "Структурная проверка работает без ключа."
            )

    with st.container(
        key="document_check_action",
        horizontal=True,
        horizontal_alignment="right",
    ):
        run_analysis = st.button(
            (
                "Запустить ИИ-аудит"
                if analysis_mode == "ИИ-аудит"
                else "Запустить структурную проверку"
            ),
            type="primary",
            width="content",
            disabled=analysis_mode == "ИИ-аудит" and not llm_ready(config),
        )

    if run_analysis:
        if analysis_mode == "Структурная проверка":
            fallback = heuristic_document_audit(text, documents)
            st.session_state.doc_analysis = fallback
            st.toast("Структурная проверка завершена.")
        else:
            prompt_text, truncated = trim_document(text)
            fallback = heuristic_document_audit(text, documents)
            st.session_state.doc_truncated = truncated
            with st.spinner("Модель проверяет комплектность, требования и риски…"):
                try:
                    raw = call_llm(
                        document_prompt(prompt_text, st.session_state.doc_source_files),
                        config,
                        system_prompt=(
                            "Ты строгий, но полезный аналитик проектной документации. "
                            "Не выдумывай факты и всегда возвращай валидный JSON."
                        ),
                        max_tokens=config.max_tokens,
                        json_mode=True,
                    )
                    ai_result = parse_json_object(raw)
                    if ai_result is None:
                        st.warning(
                            "Модель вернула ответ не в JSON. Показана структурная проверка "
                            "с кратким ответом модели."
                        )
                        fallback["executive_summary"] = raw[:1200]
                        ai_result = fallback
                    st.session_state.doc_analysis = normalize_document_analysis(
                        ai_result, fallback
                    )
                except LLMError as exc:
                    st.error(str(exc))
                    st.session_state.doc_analysis = fallback

    analysis = st.session_state.doc_analysis
    if not analysis:
        return

    score = analysis.get("completeness_score", 0)
    risks = analysis.get("risks", [])
    high_risks = sum(
        1 for risk in risks if str(risk.get("level", "")).lower() == "high"
    )
    metric_cols = st.columns(3)
    metric_cols[0].metric("Комплектность", f"{score}/100")
    metric_cols[1].metric("Рисков", len(risks))
    metric_cols[2].metric("Критичных", high_risks)
    st.progress(
        max(0, min(100, int(score))) / 100,
        text="Полнота проектной документации",
    )
    st.info(analysis.get("executive_summary", "Краткий вывод не сформирован."))

    detail_tabs = st.tabs(["Риски", "Рекомендации", "Вопросы", "Комплектность"])
    with detail_tabs[0]:
        if risks:
            for risk in risks:
                risk_card(risk)
        else:
            st.success("Явных рисков по заданным правилам не найдено.")
    with detail_tabs[1]:
        recommendations = analysis.get("recommendations", [])
        if recommendations:
            for recommendation in recommendations:
                st.markdown(f"- {recommendation}")
        else:
            st.caption("Рекомендации не сформированы.")
    with detail_tabs[2]:
        questions = analysis.get("questions_to_author", [])
        if questions:
            for question in questions:
                st.markdown(f"- {question}")
        else:
            st.caption("Дополнительные вопросы не сформированы.")
    with detail_tabs[3]:
        completeness = analysis.get("completeness", [])
        if completeness:
            missing = [
                item.get("section", "Раздел")
                for item in completeness
                if str(item.get("status", "")).lower() == "missing"
            ]
            if missing:
                badges = "".join(
                    f'<span class="completeness-badge">{html.escape(str(item))}</span>'
                    for item in missing
                )
                st.markdown("**Отсутствующие разделы**")
                st.markdown(
                    f'<div class="completeness-badges">{badges}</div>',
                    unsafe_allow_html=True,
                )
            completeness_df = pd.DataFrame(completeness)
            rename_map = {
                "section": "Раздел",
                "status": "Статус",
                "comment": "Комментарий",
            }
            completeness_df = completeness_df.rename(columns=rename_map)
            if "Статус" in completeness_df:
                labels = {
                    "present": "Найден",
                    "partial": "Частично",
                    "missing": "Отсутствует",
                }
                completeness_df["Статус"] = completeness_df["Статус"].map(
                    lambda value: labels.get(str(value).lower(), value)
                )
            st.dataframe(completeness_df, hide_index=True, width="stretch")
        else:
            st.caption("Карта комплектности не сформирована.")

    report_md = document_markdown_report(
        analysis,
        documents,
        st.session_state.get("doc_truncated", False),
    )
    download_col_1, download_col_2, add_tasks_col = st.columns(
        [0.9, 0.9, 1.2]
    )
    download_col_1.download_button(
        "Скачать MD",
        data=report_md.encode("utf-8"),
        file_name="document_audit.md",
        mime="text/markdown",
        width="stretch",
    )
    download_col_2.download_button(
        "Скачать JSON",
        data=json.dumps(analysis, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name="document_audit.json",
        mime="application/json",
        width="stretch",
    )
    with add_tasks_col:
        if st.button(
            "Добавить в задачи",
            icon=":material/add_task:",
            key="document_risks_to_tasks",
            width="stretch",
        ):
            added = 0
            for risk in risks:
                if str(risk.get("level", "")).lower() not in {"high", "medium"}:
                    continue
                title = f"Устранить риск: {risk.get('title', 'проблема документа')}"
                if add_task(
                    title=title,
                    owner="Аналитик",
                    module="Документы",
                    priority="Высокий" if risk.get("level") == "high" else "Средний",
                    due_days=4 if risk.get("level") == "high" else 7,
                    source="Аудит документа",
                ):
                    added += 1
            st.toast(
                f"Добавлено {added} {russian_task_word(added)}"
                if added
                else "Новые задачи не появились."
            )


MENTOR_CRITERIA = {
    "problem": "Проблема",
    "audience": "Пользователь",
    "ai_value": "Ценность ИИ",
    "feasibility": "Реализуемость",
    "measurability": "Измеримость",
    "demo": "Демонстрационность",
}
MENTOR_CRITERIA_HELP = {
    "problem": "Насколько конкретна проблема и понятно, что именно вы улучшаете.",
    "audience": "Насколько точно определён пользователь, для которого создаётся продукт.",
    "ai_value": "Почему задачу действительно нужно решать с помощью ИИ.",
    "feasibility": "Можно ли реализовать выбранный MVP силами команды и в заданные сроки.",
    "measurability": "Есть ли числа, по которым до и после можно доказать пользу.",
    "demo": "Можно ли показать полный сценарий на защите за 2–3 минуты.",
}


def mentor_score_band(score: int) -> dict[str, str]:
    if score < 50:
        return {
            "label": "Требует доработки",
            "description": (
                "Основа идеи есть, но пока не хватает конкретики. Сначала уточните "
                "пользователя, проблему, измеримый результат и границы MVP."
            ),
        }
    if score < 70:
        return {
            "label": "Рабочая основа",
            "description": (
                "Идея понятна и реализуема, но некоторые решения пока основаны на "
                "предположениях. Сфокусируйтесь на метрике и проверке с пользователями."
            ),
        }
    if score < 85:
        return {
            "label": "Хорошая готовность",
            "description": (
                "Продуктовая логика в основном сформирована. Перед защитой проверьте "
                "сценарий демонстрации и зафиксируйте измеримый эффект."
            ),
        }
    return {
        "label": "Высокая готовность",
        "description": (
            "Идея хорошо описана. Теперь важны реальные тесты, подтверждённые метрики "
            "и стабильная демонстрация полного сценария."
        ),
    }


def mentor_action_plan(result: dict[str, Any], limit: int = 3) -> list[str]:
    candidates = [
        str(item).strip()
        for item in [*result.get("next_steps", []), *result.get("weaknesses", [])]
        if str(item).strip()
    ]
    unique: list[str] = []
    seen: set[str] = set()
    for item in candidates:
        normalized = item.casefold()
        if normalized in seen:
            continue
        seen.add(normalized)
        unique.append(item)
        if len(unique) >= limit:
            break
    return unique


def heuristic_project_review(profile: dict[str, str]) -> dict[str, Any]:
    functions = [
        line.strip("-• ").strip()
        for line in re.split(r"[\n;]+", profile.get("functions", ""))
        if line.strip()
    ]
    problem_len = len(profile.get("goal", ""))
    audience_len = len(profile.get("audience", ""))
    scores = {
        "problem": min(10, 3 + problem_len // 30),
        "audience": min(10, 3 + audience_len // 18),
        "ai_value": min(10, 3 + len(functions)),
        "feasibility": 8 if profile.get("stage") in {"MVP", "Идея"} else 6,
        "measurability": 7 if re.search(r"\d|%|минут|час|раз", profile.get("goal", "")) else 4,
        "demo": min(10, 4 + len(functions) // 2),
    }
    overall = round(sum(scores.values()) / len(scores) * 10)
    strengths = []
    if len(functions) >= 3:
        strengths.append("Есть несколько связанных пользовательских функций.")
    if audience_len >= 30:
        strengths.append("Целевая аудитория описана достаточно конкретно.")
    if scores["measurability"] >= 7:
        strengths.append("В цели присутствует измеримый эффект.")
    if not strengths:
        strengths.append("Идея имеет понятное предметное направление.")

    weaknesses = []
    if len(functions) < 3:
        weaknesses.append("Для комплексного MVP нужно минимум три связанные функции.")
    if "пользовател" not in profile.get("audience", "").lower() and audience_len < 25:
        weaknesses.append("Портрет пользователя описан слишком широко.")
    if scores["measurability"] < 7:
        weaknesses.append("Не хватает метрики результата до/после использования ИИ.")
    if not weaknesses:
        weaknesses.append("Нужно проверить, что базовый сценарий проходится без подсказок.")

    risks = [
        {
            "title": "Слишком широкий MVP",
            "mitigation": "Ограничьте демонстрацию одним пользователем, одним типом данных и одним результатом.",
        },
        {
            "title": "Переоценка точности ИИ",
            "mitigation": "Добавьте ручную проверку, источники и набор из 10–20 тестовых примеров.",
        },
    ]
    return {
        "overall_score": overall,
        "verdict": "Сильная основа MVP, если сузить сценарий и зафиксировать метрику.",
        "scores": scores,
        "strengths": strengths,
        "weaknesses": weaknesses,
        "risks": risks,
        "mvp_scope": [
            "Один пользователь и один основной сценарий от входа до результата.",
            "База из 10–20 проверенных примеров и эталонных ответов.",
            "Экспорт итогового результата и журнал действий.",
        ],
        "next_steps": [
            "Сформулировать измеримый эффект в минутах или проценте ошибок.",
            "Провести 5 интервью и заменить предположения фактами.",
            "Подготовить тестовый пример для live-демонстрации.",
        ],
        "experiment": (
            "Сравните время и полноту выполнения задачи вручную и с прототипом "
            "на одинаковом наборе из пяти сценариев."
        ),
    }


def project_prompt(profile: dict[str, str], doc_summary: str) -> str:
    return f"""
Оцени студенческий MVP как строгий, но доброжелательный продуктовый ментор.
Не выдумывай факты. Задача должна реально требовать ИИ, а не быть обычным чатом.

Параметры проекта:
{json.dumps(profile, ensure_ascii=False, indent=2)}

Контекст последнего аудита документов:
{doc_summary or "Аудит ещё не выполнялся."}

Верни ТОЛЬКО валидный JSON:
{{
  "overall_score": 0,
  "verdict": "краткий вывод",
  "scores": {{
    "problem": 0,
    "audience": 0,
    "ai_value": 0,
    "feasibility": 0,
    "measurability": 0,
    "demo": 0
  }},
  "strengths": ["..."],
  "weaknesses": ["..."],
  "risks": [{{"title": "...", "mitigation": "..."}}],
  "mvp_scope": ["..."],
  "next_steps": ["..."],
  "experiment": "одно практическое исследование для проверки"
}}

Все оценки от 1 до 10. overall_score — от 0 до 100.
""".strip()


def normalize_mentor_result(
    ai_result: dict[str, Any] | None,
    fallback: dict[str, Any],
) -> dict[str, Any]:
    if not ai_result:
        return fallback
    result = dict(fallback)
    try:
        result["overall_score"] = max(0, min(100, int(ai_result.get("overall_score", 0))))
    except (TypeError, ValueError):
        pass
    if isinstance(ai_result.get("verdict"), str):
        result["verdict"] = ai_result["verdict"]
    if isinstance(ai_result.get("scores"), dict):
        scores = dict(fallback["scores"])
        for key in MENTOR_CRITERIA:
            try:
                scores[key] = max(1, min(10, int(ai_result["scores"].get(key, scores[key]))))
            except (TypeError, ValueError):
                pass
        result["scores"] = scores
    for key in (
        "strengths",
        "weaknesses",
        "risks",
        "mvp_scope",
        "next_steps",
    ):
        if isinstance(ai_result.get(key), list) and ai_result[key]:
            result[key] = ai_result[key]
    if isinstance(ai_result.get("experiment"), str):
        result["experiment"] = ai_result["experiment"]
    return result


def render_mentor_module(config: LLMConfig, show_header: bool = True) -> None:
    if show_header:
        render_section_header(
            "Ментор проекта",
            "Оценивает идею, пользователя, ценность ИИ и готовность MVP к защите.",
        )
    st.info(
        "Сейчас в форме заполнен демонстрационный проект **ProjectPilot AI**. "
        "Это не результаты ваших документов и не оценка университета. Замените поля "
        "данными своего проекта и нажмите «Оценить проект»."
    )
    profile = st.session_state.project_profile

    with st.form("project_review_form"):
        render_step("Шаг 1", "Данные проекта")
        col_a, col_b = st.columns(2)
        with col_a:
            name = st.text_input(
                "Название проекта",
                value=profile.get("name", ""),
                help="Это просто название идеи или MVP; его можно изменить.",
            )
            audience = st.text_area(
                "Целевая аудитория",
                value=profile.get("audience", ""),
                height=105,
                help="Укажите конкретных пользователей, а не «все люди».",
            )
        with col_b:
            goal = st.text_area(
                "Цель и измеримый эффект",
                value=profile.get("goal", ""),
                height=105,
                help="Например: сократить проверку с 60 до 20 минут.",
            )
        functions = st.text_area(
            "Функции MVP — по одной на строку",
            value=profile.get("functions", ""),
            height=150,
        )
        with st.expander("Шаг 2 · Параметры оценки", expanded=False):
            stage = st.selectbox(
                "Стадия проекта",
                ["Идея", "MVP", "Тестирование", "Готов к защите"],
                index=(
                    ["Идея", "MVP", "Тестирование", "Готов к защите"].index(
                        profile.get("stage", "MVP")
                    )
                    if profile.get("stage", "MVP")
                    in ["Идея", "MVP", "Тестирование", "Готов к защите"]
                    else 1
                ),
            )
            constraints = st.text_area(
                "Ограничения",
                value=profile.get("constraints", ""),
                height=95,
                help="Сроки, состав команды, бюджет и технические ограничения.",
            )
            use_model = st.checkbox(
                "Дополнить оценку языковой моделью",
                value=config.mode == RUNTIME_MODE_CLOUD and llm_ready(config),
                disabled=not llm_ready(config),
                help=(
                    "Быстрая оценка по правилам выполняется сразу. Модель может дать "
                    "более подробный текст, но локальный запуск способен занять время."
                ),
            )
            if config.mode == RUNTIME_MODE_LOCAL and llm_ready(config):
                st.caption(
                    "Для быстрой работы оставьте модель выключенной. Локальная "
                    "vision-модель может загружать ноутбук и выполняться дольше."
                )
            st.caption(
                "0–49 — нужна конкретизация; 50–69 — рабочая основа; "
                "70–84 — хорошая готовность; 85–100 — сильная логика."
            )
            criterion_rows = [
                {"Критерий": label, "Что проверяется": MENTOR_CRITERIA_HELP[key]}
                for key, label in MENTOR_CRITERIA.items()
            ]
            st.dataframe(
                pd.DataFrame(criterion_rows),
                hide_index=True,
                width="stretch",
            )
        submitted = st.form_submit_button(
            "Получить оценку проекта",
            type="primary",
            width="stretch",
        )

    if submitted:
        new_profile = {
            "name": name.strip(),
            "goal": goal.strip(),
            "audience": audience.strip(),
            "functions": functions.strip(),
            "stage": stage,
            "constraints": constraints.strip(),
        }
        st.session_state.project_profile = new_profile
        fallback = heuristic_project_review(new_profile)
        doc_summary = ""
        if st.session_state.doc_analysis:
            doc_summary = (
                f"Комплектность: {st.session_state.doc_analysis.get('completeness_score', 0)}; "
                f"рисков: {len(st.session_state.doc_analysis.get('risks', []))}."
            )
        if not use_model:
            st.session_state.mentor_result = fallback
            st.session_state.mentor_error = ""
            st.session_state.mentor_mode = "Быстрая оценка по правилам"
        elif not llm_ready(config):
            st.session_state.mentor_result = fallback
            st.session_state.mentor_error = "Языковая модель не настроена."
            st.session_state.mentor_mode = "Быстрая оценка по правилам"
        else:
            with st.spinner("Ментор дополняет быструю оценку анализом модели…"):
                try:
                    raw = call_llm(
                        project_prompt(new_profile, doc_summary),
                        config,
                        system_prompt=(
                            "Ты ментор студенческих ИИ-проектов. Давай конкретные, "
                            "проверяемые советы и возвращай только JSON."
                        ),
                        json_mode=True,
                    )
                    parsed = parse_json_object(raw)
                    if parsed is None:
                        fallback["verdict"] = raw[:800]
                        parsed = fallback
                    st.session_state.mentor_result = normalize_mentor_result(parsed, fallback)
                    st.session_state.mentor_error = ""
                    st.session_state.mentor_mode = "Оценка по правилам + анализ модели"
                except LLMError as exc:
                    st.session_state.mentor_result = fallback
                    st.session_state.mentor_error = str(exc)
                    st.session_state.mentor_mode = "Быстрая оценка после ошибки модели"

    result = st.session_state.mentor_result
    if not result:
        st.info("Заполните форму и нажмите «Получить оценку проекта».")
        return

    if st.session_state.mentor_error:
        st.warning(st.session_state.mentor_error)
    if st.session_state.mentor_mode:
        st.caption(f"Источник результата: {st.session_state.mentor_mode}.")
    score = max(0, min(100, int(result.get("overall_score", 0))))
    band = mentor_score_band(score)
    score_col, verdict_col = st.columns([1, 3])
    with score_col:
        st.metric("Готовность идеи", f"{score}/100")
        st.caption(band["label"])
    with verdict_col:
        st.markdown("### Итоговый вывод")
        st.write(result.get("verdict", "Краткий вывод не сформирован."))
        st.progress(
            score / 100,
            text="Интегральная оценка",
        )
    st.info(f"**Что означает {score}/100:** {band['description']}")

    action_plan = mentor_action_plan(result)
    if action_plan:
        st.markdown("### Что сделать в первую очередь")
        for index, item in enumerate(action_plan, start=1):
            st.markdown(f"**{index}.** {item}")
        st.caption(
            "Это рекомендации по текущему описанию проекта, а не окончательная "
            "оценка преподавателя или заказчика."
        )

    with st.expander("Подробная оценка", expanded=False):
        scores = result.get("scores", {})
        score_columns = st.columns(3)
        for index, (key, label) in enumerate(MENTOR_CRITERIA.items()):
            value = int(scores.get(key, 0))
            with score_columns[index % 3]:
                st.metric(label, f"{value}/10", help=MENTOR_CRITERIA_HELP[key])
                st.progress(value / 10)

        strength_col, weakness_col = st.columns(2)
        with strength_col:
            st.markdown("### Сильные стороны")
            for item in result.get("strengths", []):
                st.markdown(f"- {item}")
            st.markdown("### Границы MVP")
            for item in result.get("mvp_scope", []):
                st.markdown(f"- {item}")
        with weakness_col:
            st.markdown("### Слабые места")
            for item in result.get("weaknesses", []):
                st.markdown(f"- {item}")
            st.markdown("### Риски")
            for risk in result.get("risks", []):
                if isinstance(risk, dict):
                    st.markdown(
                        f"- **{risk.get('title', 'Риск')}** — "
                        f"{risk.get('mitigation', '—')}"
                    )
                else:
                    st.markdown(f"- {risk}")

    if result.get("experiment"):
        st.info(f"Проверочный эксперимент: {result['experiment']}")

    if st.button(
        "Добавить следующие шаги в CRM",
        width="stretch",
        key="mentor_to_crm",
    ):
        added = 0
        for item in result.get("next_steps", []):
            if add_task(
                title=str(item),
                owner="Руководитель",
                module="ИИ-помощник",
                priority="Высокий",
                due_days=5,
                source="Оценка проекта",
            ):
                added += 1
        st.toast(
            f"Добавлено {added} {russian_task_word(added)}"
            if added
            else "Новые задачи не появились."
        )


RU_STOPWORDS = {
    "для",
    "или",
    "как",
    "что",
    "где",
    "когда",
    "это",
    "при",
    "над",
    "под",
    "без",
    "если",
    "есть",
    "мне",
    "нас",
    "вам",
    "вас",
    "они",
    "она",
    "оно",
    "его",
    "еще",
    "уже",
    "можно",
    "нужно",
    "надо",
    "быть",
    "были",
    "будет",
    "этот",
    "эта",
    "эти",
    "который",
    "которая",
    "которые",
    "проект",
    "проекта",
}


def stem_token(token: str) -> str:
    suffixes = (
        "иями",
        "ями",
        "ами",
        "иях",
        "ах",
        "ях",
        "ого",
        "ему",
        "ыми",
        "ими",
        "ение",
        "ения",
        "ению",
        "ить",
        "ать",
        "ять",
        "ость",
        "ости",
        "ный",
        "ная",
        "ное",
        "ные",
        "ий",
        "ия",
        "ию",
        "ый",
        "ая",
        "ое",
        "ые",
        "ов",
        "ев",
        "ой",
        "ам",
        "ям",
        "ы",
        "и",
        "а",
        "о",
        "е",
        "у",
        "ю",
    )
    for suffix in suffixes:
        if token.endswith(suffix) and len(token) - len(suffix) >= 4:
            return token[: -len(suffix)]
    return token


def tokenize(text: str) -> set[str]:
    raw_tokens = re.findall(r"[а-яёa-z0-9]{3,}", text.lower())
    return {
        stem_token(token)
        for token in raw_tokens
        if token not in RU_STOPWORDS
    }


def retrieve_knowledge(query: str, limit: int = 4) -> list[dict[str, Any]]:
    query_tokens = tokenize(query)
    scored: list[tuple[float, dict[str, Any]]] = []
    for document in st.session_state.knowledge_docs:
        title_tokens = tokenize(document.get("title", ""))
        tag_tokens = tokenize(document.get("tags", ""))
        content_tokens = tokenize(document.get("content", ""))
        score = (
            len(query_tokens & title_tokens) * 4.0
            + len(query_tokens & tag_tokens) * 2.0
            + len(query_tokens & content_tokens)
        )
        if score > 0:
            scored.append((score, document))
    scored.sort(key=lambda item: item[0], reverse=True)
    return [document for _, document in scored[:limit]]


def knowledge_source_page(content: str, query: str) -> int | None:
    """Return the first marked PDF page containing a query token when available."""
    query_tokens = tokenize(query)
    if not query_tokens:
        return None
    current_page = None
    for line in content.splitlines():
        page_match = re.search(r"\[Страница\s+(\d+)\]", line, flags=re.IGNORECASE)
        if page_match:
            current_page = int(page_match.group(1))
        if query_tokens & tokenize(line):
            return current_page
    return None


def knowledge_source_labels(sources: list[dict[str, Any]], query: str) -> list[str]:
    labels = []
    for document in sources:
        label = str(document.get("title", "Источник"))
        page = knowledge_source_page(str(document.get("content", "")), query)
        if page:
            label = f"{label} · страница {page}"
        labels.append(label)
    return labels


def save_answer_as_note(content: str) -> bool:
    content = content.strip()
    if not content:
        return False
    digest = hashlib.sha256(content.encode("utf-8")).hexdigest()
    if any(document.get("hash") == digest for document in st.session_state.knowledge_docs):
        return False
    st.session_state.knowledge_docs.append(
        {
            "id": f"saved-{digest[:10]}",
            "hash": digest,
            "title": f"Сохранённый ответ · {datetime.now().strftime('%d.%m.%Y %H:%M')}",
            "tags": "сохранённый ответ проект решение",
            "content": content,
            "extension": "md",
            "builtin": False,
        }
    )
    register_project_material(
        f"Сохранённый ответ · {datetime.now().strftime('%d.%m.%Y %H:%M')}",
        KNOWLEDGE_CATEGORY,
        source="ИИ-помощник",
        status="Сохранён в проекте",
    )
    return True


def student_prompt(question: str, sources: list[dict[str, Any]]) -> str:
    if sources:
        context = "\n\n".join(
            f"[{index}. {document['title']}]\n{document['content']}"
            for index, document in enumerate(sources, start=1)
        )
    else:
        context = "В базе знаний не найдено релевантных фрагментов."
    return f"""
Ответь студенту только на основании контекста ниже.
Если данных нет, прямо скажи, что в базе знаний нет ответа, и предложи загрузить
актуальный регламент, расписание или инструкцию. Не придумывай даты, аудитории,
преподавателей и способы отправки работ.

ВОПРОС:
{question}

КОНТЕКСТ:
{context}

Дай короткий ответ на русском и, где уместно, пошаговый план.
""".strip()


def render_student_module(config: LLMConfig, show_header: bool = True) -> None:
    if show_header:
        render_section_header(
            "База знаний",
            "Отвечает на вопросы только по встроенным и добавленным материалам.",
        )

    render_step("Шаг 1", "Ввод вопроса")
    question = st.text_area(
        "Вопрос",
        placeholder="Например: что входит в паспорт команды или как подготовить демо?",
        height=92,
        key="student_question",
    )

    render_step("Шаг 2", "Источники и параметры")
    with st.expander("Источники и материалы", expanded=False):
        custom_count = sum(
            1 for document in st.session_state.knowledge_docs if not document.get("builtin")
        )
        st.caption(
            f"Доступно источников: {len(st.session_state.knowledge_docs)} · "
            f"пользовательских: {custom_count}"
        )
        source_action = st.radio(
            "Действие",
            ["Добавить файлы", "Добавить заметку", "Управление источниками"],
            horizontal=True,
            key="knowledge_source_action",
        )
        if source_action == "Добавить файлы":
            kb_files = st.file_uploader(
                "Перетащите файл или выберите",
                type=["txt", "md", "pdf", "docx"],
                accept_multiple_files=True,
                key="kb_uploader",
            )
            st.caption("до 20 МБ · TXT, MD, PDF, DOCX")
            if st.button("Добавить в базу", width="stretch"):
                documents, errors = process_uploaded_files(kb_files)
                for error in errors:
                    st.error(error)
                added = 0
                for document in documents:
                    digest = hashlib.sha256(document["text"].encode("utf-8")).hexdigest()
                    if any(item.get("hash") == digest for item in st.session_state.knowledge_docs):
                        continue
                    st.session_state.knowledge_docs.append(
                        {
                            "id": f"upload-{digest[:10]}",
                            "hash": digest,
                            "title": document["name"],
                            "tags": "загруженный источник регламент расписание",
                            "content": document["text"],
                            "extension": file_extension(document["name"]),
                            "builtin": False,
                        }
                    )
                    register_project_material(
                        document["name"],
                        KNOWLEDGE_CATEGORY,
                        source="Раздел «База знаний»",
                        status="Добавлен в базу",
                    )
                    added += 1
                st.toast(f"Добавлено источников: {added}" if added else "Дубликатов не добавлено.")

        elif source_action == "Добавить заметку":
            note_title = st.text_input("Название", key="kb_note_title")
            note_tags = st.text_input(
                "Теги",
                value="регламент",
                key="kb_note_tags",
            )
            note_text = st.text_area("Текст", height=120, key="kb_note_text")
            if st.button("Сохранить заметку", width="stretch"):
                if not note_title.strip() or not note_text.strip():
                    st.error("Укажите название и текст заметки.")
                else:
                    digest = hashlib.sha256(note_text.encode("utf-8")).hexdigest()[:10]
                    note_title_value = note_title.strip()
                    st.session_state.knowledge_docs.append(
                        {
                            "id": f"note-{digest}",
                            "title": note_title_value,
                            "tags": note_tags.strip(),
                            "content": note_text.strip(),
                            "extension": "md",
                            "builtin": False,
                        }
                    )
                    register_project_material(
                        note_title_value,
                        KNOWLEDGE_CATEGORY,
                        source="Заметка базы знаний",
                        status="Сохранён в базе",
                    )
                    st.toast("Заметка добавлена.")

        else:
            for document in st.session_state.knowledge_docs:
                badge = "встроенный" if document.get("builtin") else "пользовательский"
                st.markdown(f"- **{document['title']}** · {badge}")
            if st.button("Удалить добавленные материалы", width="stretch"):
                st.session_state.knowledge_docs = [
                    document
                    for document in st.session_state.knowledge_docs
                    if document.get("builtin")
                ]
                st.toast("Пользовательские материалы удалены.")

    ask_column, summary_column, terms_column = st.columns(3, gap="small")
    with ask_column:
        ask = st.button(
            "Найти ответ",
            type="primary",
            width="stretch",
        )
    with summary_column:
        make_summary = st.button(
            "Сделать конспект",
            width="stretch",
            disabled=not st.session_state.knowledge_docs,
        )
    with terms_column:
        extract_terms = st.button(
            "Ключевые термины",
            width="stretch",
            disabled=not st.session_state.knowledge_docs,
        )
    if not question.strip():
        st.info(
            "Введите вопрос или используйте кнопки конспекта и ключевых терминов."
        )

    effective_question = question.strip()
    if make_summary:
        effective_question = (
            question.strip()
            or "Составь краткий конспект загруженных материалов, выдели основные "
            "тезисы и практические выводы."
        )
    elif extract_terms:
        effective_question = (
            question.strip()
            or "Выдели ключевые термины из загруженных материалов и кратко объясни "
            "каждый простым языком."
        )

    if (ask or make_summary or extract_terms) and effective_question:
        st.session_state.chat_messages.append(
            {"role": "user", "content": effective_question, "sources": []}
        )
        sources = retrieve_knowledge(effective_question)
        source_titles = knowledge_source_labels(sources, effective_question)
        if not llm_ready(config):
            if sources:
                excerpts = "\n\n".join(
                    f"**{document['title']}**\n\n{document['content'][:900]}"
                    for document in sources[:2]
                )
                answer = (
                    "Модель не настроена, поэтому показываю релевантные фрагменты "
                    f"из базы знаний:\n\n{excerpts}"
                )
            else:
                answer = (
                    "В базе знаний нет подходящего фрагмента. Добавьте актуальный "
                    "регламент, расписание или инструкцию."
                )
        else:
            with st.spinner("Ищу ответ в источниках…"):
                try:
                    answer = call_llm(
                        student_prompt(effective_question, sources),
                        config,
                        system_prompt=(
                            "Ты студенческий ассистент. Никогда не выдумывай официальные "
                            "правила, даты и имена. Опирайся только на переданный контекст."
                        ),
                    )
                except LLMError as exc:
                    if sources:
                        excerpts = "\n\n".join(
                            f"**{document['title']}**\n\n{document['content'][:900]}"
                            for document in sources[:2]
                        )
                        answer = (
                            f"Модель недоступна: {exc}\n\n"
                            f"Показываю найденные фрагменты базы знаний:\n\n{excerpts}"
                        )
                    else:
                        answer = (
                            f"Модель недоступна: {exc}\n\n"
                            "Подходящих источников в базе знаний также не найдено."
                        )
        st.session_state.chat_messages.append(
            {
                "role": "assistant",
                "content": answer,
                "sources": source_titles,
            }
        )
        st.rerun()

    header_col, clear_col = st.columns([3, 1])
    header_col.markdown("### Диалог")
    if clear_col.button("Очистить чат", width="stretch"):
        st.session_state.chat_messages = [
            {
                "role": "assistant",
                "content": "Диалог очищен. Задайте новый вопрос по базе знаний.",
                "sources": [],
            }
        ]
        st.rerun()

    for message_index, message in enumerate(st.session_state.chat_messages):
        with st.chat_message(message["role"]):
            st.markdown(message["content"])
            if message.get("sources"):
                tags = "".join(
                    f'<span class="source-tag">{html.escape(source)}</span>'
                    for source in message["sources"]
                )
                st.markdown(tags, unsafe_allow_html=True)
            if message["role"] == "assistant" and len(message.get("content", "")) >= 80:
                message_digest = hashlib.sha1(
                    message.get("content", "").encode("utf-8")
                ).hexdigest()[:8]
                if st.button(
                    "Сохранить ответ в проекте",
                    key=f"save_answer_{message_index}_{message_digest}",
                    width="content",
                ):
                    if save_answer_as_note(str(message.get("content", ""))):
                        st.toast("Ответ сохранён как источник проекта.")
                        st.rerun()
                    else:
                        st.info("Этот ответ уже сохранён.")


def render_assistant_task_closer() -> None:
    st.markdown("### Завершение задачи")
    st.caption(
        "Выберите задачу из CRM, проверьте её результат и отметьте выполнение. "
        "Статус изменится на «Готово» после вашего подтверждения."
    )
    open_tasks = [
        task for task in st.session_state.tasks if task.get("status") != "Готово"
    ]
    if not open_tasks:
        st.success("Все задачи уже завершены.")
        return

    open_tasks.sort(
        key=lambda task: (
            task_urgency(task)["rank"],
            str(task.get("due_date", "")),
            -PRIORITY_WEIGHTS.get(task.get("priority", "Средний"), 1.5),
        )
    )
    selected_id = st.selectbox(
        "Какую задачу нужно закрыть?",
        options=[task["id"] for task in open_tasks],
        format_func=lambda task_id: next(
            (
                f"{task['id']} · {task['title']} · {task_urgency(task)['label']}"
                for task in open_tasks
                if task["id"] == task_id
            ),
            task_id,
        ),
        key="assistant_task_to_close",
    )
    selected_task = next(task for task in open_tasks if task["id"] == selected_id)
    urgency = task_urgency(selected_task)

    info_col, owner_col, due_col = st.columns(3)
    info_col.metric("Приоритет", selected_task.get("priority", "Средний"))
    owner_col.metric("Ответственный", selected_task.get("owner", "Команда"))
    due_col.metric("Срочность", urgency["label"])
    st.write(selected_task.get("title", "Задача"))
    st.caption(
        f"Модуль: {selected_task.get('module', 'Общая работа')} · "
        f"Статус: {normalize_task_status(selected_task.get('status'))} · "
        f"Срок: {selected_task.get('due_date', 'не указан')}"
    )

    confirmed = st.checkbox(
        "Я проверил результат и подтверждаю завершение задачи",
        key="assistant_task_close_confirmed",
    )
    with st.form("assistant_close_task_form"):
        submitted = st.form_submit_button(
            "Отметить задачу выполненной",
            type="primary",
            width="stretch",
            disabled=not confirmed,
        )
    if submitted:
        st.session_state.tasks = set_task_status(
            st.session_state.tasks,
            selected_task["id"],
            "Готово",
        )
        st.toast(f"Задача {selected_task['id']} завершена.")
        st.rerun()


def open_material_section(category: str) -> None:
    if category == KNOWLEDGE_CATEGORY:
        st.session_state.ai_assistant_mode = "База знаний"
        st.session_state.active_section = AI_ASSISTANT_SECTION
    else:
        st.session_state.active_section = category
    st.rerun()


def render_material_registry() -> None:
    with st.expander("Материалы проекта", expanded=False):
        st.caption(
            "Перетащите файлы. Платформа предложит раздел по формату и названию, "
            "после чего материал можно вручную переместить в другой раздел."
        )
        materials = st.file_uploader(
            "Перетащите материалы проекта или выберите",
            type=["txt", "md", "pdf", "docx", "png", "jpg", "jpeg"],
            accept_multiple_files=True,
            key="project_material_uploader",
        )
        suggestions = []
        for uploaded in materials or []:
            category = infer_material_category(uploaded.name)
            digest = hashlib.sha1(uploaded.getvalue()).hexdigest()
            suggestions.append(
                {
                    "name": uploaded.name,
                    "category": category,
                    "reason": material_route_reason(uploaded.name, category),
                    "digest": digest,
                }
            )
            st.caption(
                f"**{uploaded.name}** → {category}. "
                f"{material_route_reason(uploaded.name, category)}"
            )
            if digest not in st.session_state.project_material_upload_seen:
                register_project_material(
                    uploaded.name,
                    category,
                    source="Автоматическая сортировка",
                    status="Ожидает обработки",
                )
                st.session_state.project_material_upload_seen.append(digest)
        if suggestions:
            st.caption(
                "Файлы автоматически добавлены в структуру. Раздел можно изменить ниже."
            )

        if not st.session_state.project_materials:
            st.info("В структуре проекта пока нет зарегистрированных материалов.")
            return

        for material in st.session_state.project_materials:
            with st.container(border=True):
                info_col, category_col, action_col = st.columns(
                    [3.0, 1.5, 1.0],
                    vertical_alignment="center",
                )
                with info_col:
                    st.markdown(f"**{material.get('name', 'Материал')}**")
                    st.caption(
                        f"{material.get('extension', '—')} · "
                        f"{material.get('uploaded_at', '—')} · "
                        f"{material.get('source', '—')} · "
                        f"{material.get('status', '—')}"
                    )
                current_category = material.get("category", DOCUMENT_SECTION)
                with category_col:
                    new_category = st.selectbox(
                        "Раздел материала",
                        MATERIAL_CATEGORIES,
                        index=MATERIAL_CATEGORIES.index(current_category)
                        if current_category in MATERIAL_CATEGORIES
                        else 0,
                        key=f"material_category_{material['id']}",
                    )
                    if new_category != current_category and st.button(
                        "Переместить",
                        key=f"move_material_{material['id']}",
                        width="content",
                    ):
                        material["category"] = new_category
                        material["status"] = "Перемещён вручную"
                        st.toast("Материал перемещён между разделами.")
                        st.rerun()
                with action_col:
                    st.button(
                        "Открыть раздел",
                        key=f"open_material_{material['id']}",
                        width="content",
                        on_click=open_material_section,
                        args=(current_category,),
                    )
                    if st.button(
                        "Убрать",
                        key=f"remove_material_{material['id']}",
                        width="content",
                    ):
                        st.session_state.project_materials = [
                            item
                            for item in st.session_state.project_materials
                            if item.get("id") != material["id"]
                        ]
                        st.rerun()


def render_project_structure() -> None:
    with st.expander("Структура проекта", expanded=False):
        readiness, done_count, overdue = readiness_metrics(st.session_state.tasks)
        doc_analysis = st.session_state.doc_analysis
        drawing_analysis = st.session_state.drawing_analysis
        metric_columns = st.columns(4)
        metric_columns[0].metric("Готовность", f"{readiness:.0f}%")
        metric_columns[1].metric(
            "Документы",
            f"{doc_analysis.get('completeness_score', 0)}/100"
            if doc_analysis
            else "—",
        )
        metric_columns[2].metric(
            "Чертежи",
            f"{drawing_analysis.get('score', 0)}/100"
            if drawing_analysis
            else "—",
        )
        metric_columns[3].metric("Материалы", len(st.session_state.project_materials))

        status_counts = {
            status: sum(
                1
                for task in st.session_state.tasks
                if normalize_task_status(task.get("status")) == status
            )
            for status in TASK_STATUSES
        }
        st.markdown("**Задачи по статусам**")
        st.markdown(
            " · ".join(f"{status}: {count}" for status, count in status_counts.items())
        )
        st.caption(f"Завершено: {done_count}. Просрочено: {overdue}.")

        missing_sections = []
        if doc_analysis:
            missing_sections = [
                str(item.get("section", "Раздел"))
                for item in doc_analysis.get("completeness", [])
                if str(item.get("status", "")).lower() == "missing"
            ]
        st.markdown("**Незаполненные направления**")
        if missing_sections:
            st.markdown(
                " ".join(
                    f'<span class="completeness-badge">{html.escape(section)}</span>'
                    for section in missing_sections
                ),
                unsafe_allow_html=True,
            )
        else:
            st.caption("Аудит документов ещё не выявил отсутствующих разделов.")

        next_steps = []
        if st.session_state.mentor_result:
            next_steps = mentor_action_plan(st.session_state.mentor_result, limit=5)
        st.markdown("**Следующие действия**")
        if next_steps:
            for step in next_steps:
                st.markdown(f"- {step}")
        else:
            st.caption("Оцените проект в ИИ-помощнике, чтобы получить следующие шаги.")


def render_smart_commands(config: LLMConfig) -> None:
    st.markdown("### Smart Commands")
    st.caption(
        "Управляйте задачами обычным текстом. Перед изменением срока, приоритета "
        "или разбиением задачи платформа попросит подтверждение."
    )
    st.markdown(
        "Примеры: «Что мне нужно сделать сегодня?», «Составь план на неделю», "
        "«Создай задачу: проверить ТЗ, срок завтра, приоритет высокий», "
        "«Перенеси T-001 на пятницу», «Разбей T-002 на подзадачи: собрать данные; "
        "проверить результат», «Покажи ошибки проекта», «Изучи документ»."
    )
    command = st.text_area(
        "Команда",
        placeholder="Напишите, что нужно сделать с проектом или задачами",
        height=90,
        key="smart_command_input",
    )
    submitted = st.button(
        "Выполнить команду",
        type="primary",
        width="content",
        key="run_smart_command",
    )
    if submitted:
        st.session_state.smart_command_pending = None
        st.session_state.smart_command_last_result = ""
        if not command.strip():
            st.session_state.smart_command_last_result = "Введите команду"
        else:
            parsed = parse_smart_command(command, st.session_state.tasks)
            if parsed.get("needs_confirmation"):
                st.session_state.smart_command_pending = {
                    **parsed,
                    "command": command.strip(),
                    "preview": smart_command_preview(parsed, st.session_state.tasks),
                }
            elif parsed.get("action") == "unknown":
                st.session_state.smart_command_last_result = str(parsed.get("message", ""))
            else:
                result, changed = execute_smart_command(parsed, config)
                if changed:
                    st.session_state.smart_command_undo = st.session_state.get(
                        "smart_command_undo"
                    )
                st.session_state.smart_command_last_result = result
                st.session_state.smart_command_history.insert(
                    0,
                    {
                        "command": command.strip(),
                        "result": result,
                        "changed": changed,
                        "timestamp": datetime.now().strftime("%d.%m.%Y %H:%M"),
                    },
                )
        st.rerun()

    pending = st.session_state.smart_command_pending
    if pending:
        st.warning(pending.get("preview", "Подтвердить команду?"))
        confirm_col, cancel_col = st.columns(2)
        with confirm_col:
            if st.button(
                "Подтвердить",
                type="primary",
                width="stretch",
                key="confirm_smart_command",
            ):
                result, changed = execute_smart_command(pending, config)
                st.session_state.smart_command_last_result = result
                st.session_state.smart_command_history.insert(
                    0,
                    {
                        "command": pending.get("command", ""),
                        "result": result,
                        "changed": changed,
                        "timestamp": datetime.now().strftime("%d.%m.%Y %H:%M"),
                    },
                )
                st.session_state.smart_command_pending = None
                st.rerun()
        with cancel_col:
            if st.button(
                "Отменить команду",
                width="stretch",
                key="cancel_smart_command",
            ):
                st.session_state.smart_command_pending = None
                st.session_state.smart_command_last_result = ""
                st.rerun()

    if st.session_state.smart_command_last_result:
        st.markdown(st.session_state.smart_command_last_result)

    undo = st.session_state.smart_command_undo
    if undo:
        if st.button(
            f"Отменить последнее изменение: {undo.get('label', 'команда')}",
            width="content",
            key="undo_smart_command",
        ):
            st.session_state.tasks = copy.deepcopy(undo.get("tasks", []))
            st.session_state.task_counter = int(undo.get("task_counter", 6))
            st.session_state.smart_command_undo = None
            st.session_state.smart_command_last_result = "Последнее изменение отменено."
            st.rerun()

    with st.expander("История команд", expanded=False):
        if not st.session_state.smart_command_history:
            st.caption("Команды ещё не выполнялись.")
        else:
            for item in st.session_state.smart_command_history[:15]:
                marker = "изменено" if item.get("changed") else "без изменений"
                st.markdown(
                    f"**{item.get('timestamp', '—')} · {marker}**  \n"
                    f"`{item.get('command', '')}`"
                )
                st.caption(item.get("result", ""))

    render_material_registry()
    render_project_structure()


def render_ai_assistant_module(config: LLMConfig) -> None:
    render_section_header(
        "ИИ-помощник",
        "Задайте вопрос по источникам, оцените проект или завершите задачу.",
    )
    default_mode = "База знаний"
    assistant_options = [
        "База знаний",
        "Оценка проекта",
        "Завершение задачи",
        "Smart Commands",
    ]
    if st.session_state.get("ai_assistant_mode") not in assistant_options:
        st.session_state.ai_assistant_mode = default_mode
    assistant_mode = st.segmented_control(
        "Действие помощника",
        options=assistant_options,
        selection_mode="single",
        key="ai_assistant_mode",
        format_func=lambda value: {
            "База знаний": f":material/menu_book: {value}",
            "Оценка проекта": f":material/explore: {value}",
            "Завершение задачи": f":material/task_alt: {value}",
            "Smart Commands": f":material/terminal: {value}",
        }[value],
    ) or default_mode

    if assistant_mode == "Оценка проекта":
        render_mentor_module(config, show_header=False)
    elif assistant_mode == "Завершение задачи":
        render_assistant_task_closer()
    elif assistant_mode == "Smart Commands":
        render_smart_commands(config)
    else:
        render_student_module(config, show_header=False)


def task_dataframe(tasks: list[dict[str, Any]]) -> pd.DataFrame:
    columns = [
        "ID",
        "Задача",
        "Ответственный",
        "Модуль",
        "Статус",
        "Приоритет",
        "Срок",
        "Срочность",
        "Оценка, ч",
        "Источник",
    ]
    rows = []
    for task in tasks:
        urgency = task_urgency(task)
        rows.append(
            {
                "ID": task["id"],
                "Задача": task["title"],
                "Ответственный": task.get("owner", "Команда"),
                "Модуль": task.get("module", "Общая работа"),
                "Статус": normalize_task_status(task.get("status")),
                "Приоритет": task.get("priority", "Средний"),
                "Срок": pd.to_datetime(task.get("due_date")).date()
                if task.get("due_date")
                else date.today(),
                "Срочность": urgency["label"],
                "Оценка, ч": float(task.get("estimate_hours", 2.0)),
                "Источник": task.get("source", "Вручную"),
            }
        )
    return pd.DataFrame(rows, columns=columns)


URGENCY_ORDER = {
    "overdue": 0,
    "today": 1,
    "urgent": 2,
    "soon": 3,
    "planned": 4,
    "unknown": 5,
    "done": 6,
}


def russian_day_word(value: int) -> str:
    value = abs(value)
    if value % 10 == 1 and value % 100 != 11:
        return "день"
    if value % 10 in {2, 3, 4} and value % 100 not in {12, 13, 14}:
        return "дня"
    return "дней"


def task_urgency(task: dict[str, Any]) -> dict[str, Any]:
    """Return a stable visual urgency level based on the task due date."""
    if task.get("status") == "Готово":
        return {"level": "done", "label": "Готово", "days": None, "rank": 6}
    try:
        due_date = date.fromisoformat(str(task.get("due_date", "")))
    except (TypeError, ValueError):
        return {"level": "unknown", "label": "Без корректного срока", "days": None, "rank": 5}

    days = (due_date - date.today()).days
    if days < 0:
        elapsed = abs(days)
        label = f"Просрочено на {elapsed} {russian_day_word(elapsed)}"
        level = "overdue"
    elif days == 0:
        label = "Срок сегодня"
        level = "today"
    elif days <= 3:
        label = f"Срочно · {days} {russian_day_word(days)}"
        level = "urgent"
    elif days <= 7:
        label = f"Скоро · {days} {russian_day_word(days)}"
        level = "soon"
    else:
        label = f"В запасе · {days} {russian_day_word(days)}"
        level = "planned"
    return {"level": level, "label": label, "days": days, "rank": URGENCY_ORDER[level]}


def urgency_counts(tasks: list[dict[str, Any]]) -> dict[str, int]:
    counts = {level: 0 for level in URGENCY_ORDER}
    for task in tasks:
        level = task_urgency(task)["level"]
        counts[level] += 1
    return counts


def readiness_metrics(tasks: list[dict[str, Any]]) -> tuple[float, int, int]:
    if not tasks:
        return 0.0, 0, 0
    weighted_total = 0.0
    weight_sum = 0.0
    overdue = 0
    done = 0
    for task in tasks:
        weight = PRIORITY_WEIGHTS.get(task.get("priority", "Средний"), 1.5)
        weighted_total += STATUS_WEIGHTS.get(normalize_task_status(task.get("status")), 0.0) * weight
        weight_sum += weight
        if task.get("status") == "Готово":
            done += 1
        try:
            due = date.fromisoformat(task.get("due_date", ""))
            if due < date.today() and task.get("status") != "Готово":
                overdue += 1
        except (TypeError, ValueError):
            pass
    return (100 * weighted_total / weight_sum if weight_sum else 0.0), done, overdue


def render_kanban(tasks: list[dict[str, Any]]) -> None:
    status_summary = " · ".join(
        f"{status} · {sum(1 for task in tasks if normalize_task_status(task.get('status')) == status)}"
        for status in TASK_STATUSES
    )
    st.markdown(
        f'<span class="sr-only">Канбан. {html.escape(status_summary)}</span>',
        unsafe_allow_html=True,
    )
    payload = []
    for task in tasks:
        urgency = task_urgency(task)
        payload.append(
            {
                "id": str(task["id"]),
                "title": str(task.get("title", "Задача")),
                "owner": str(task.get("owner", "Команда")),
                "status": normalize_task_status(task.get("status")),
                "priority": str(task.get("priority", "Средний")),
                "due_date": str(task.get("due_date", "—")),
                "urgency_level": urgency["level"],
                "urgency_label": urgency["label"],
                "rank": urgency["rank"],
            }
        )

    move_event = PROJECTPILOT_KANBAN(
        tasks=payload,
        statuses=TASK_STATUSES,
        default=None,
        key="kanban_drag_component",
    )
    if isinstance(move_event, dict) and move_event.get("action") == "move":
        event_id = str(move_event.get("event_id", ""))
        task_id = str(move_event.get("task_id", ""))
        requested_status = str(move_event.get("status", ""))
        target_status = normalize_task_status(requested_status)
        if (
            event_id
            and requested_status in TASK_STATUSES
            and event_id != st.session_state.get("kanban_last_event", "")
        ):
            current_task = next(
                (task for task in tasks if str(task.get("id")) == task_id),
                None,
            )
            st.session_state.kanban_last_event = event_id
            if current_task and normalize_task_status(current_task.get("status")) != target_status:
                st.session_state.tasks = set_task_status(
                    st.session_state.tasks,
                    task_id,
                    target_status,
                )
                st.session_state.kanban_toast = (
                    f"Задача «{current_task.get('title', task_id)}» "
                    f"перемещена в «{target_status}»"
                )
                st.rerun()

    toast_message = st.session_state.pop("kanban_toast", "")
    if toast_message:
        st.toast(toast_message)


def render_task_editor(tasks: list[dict[str, Any]]) -> None:
    dataframe = task_dataframe(tasks)
    edited = st.data_editor(
        dataframe,
        hide_index=True,
        width="stretch",
        num_rows="dynamic",
        key="crm_task_editor",
        column_config={
            "ID": st.column_config.TextColumn("ID", disabled=True, width="small"),
            "Задача": st.column_config.TextColumn("Задача", required=True, width="large"),
            "Ответственный": st.column_config.TextColumn("Ответственный"),
            "Модуль": st.column_config.TextColumn("Модуль"),
            "Статус": st.column_config.SelectboxColumn(
                "Статус",
                options=TASK_STATUSES,
                required=True,
            ),
            "Приоритет": st.column_config.SelectboxColumn(
                "Приоритет",
                options=TASK_PRIORITIES,
                required=True,
            ),
            "Срок": st.column_config.DateColumn("Срок", format="DD.MM.YYYY"),
            "Срочность": st.column_config.TextColumn(
                "Срочность",
                disabled=True,
                width="medium",
            ),
            "Оценка, ч": st.column_config.NumberColumn(
                "Оценка, ч",
                min_value=0.0,
                max_value=200.0,
                step=0.5,
            ),
            "Источник": st.column_config.TextColumn("Источник"),
        },
    )
    if st.button("Сохранить изменения в таблице", width="stretch"):
        existing = {task["id"]: task for task in tasks}
        updated_tasks: list[dict[str, Any]] = []
        counter = st.session_state.task_counter
        for _, row in edited.iterrows():
            title = str(row.get("Задача", "")).strip()
            if not title or title.lower() == "nan":
                continue
            task_id = str(row.get("ID", "")).strip()
            if not task_id or task_id.lower() == "nan" or task_id not in existing:
                counter += 1
                task_id = f"T-{counter:03d}"
            due_value = row.get("Срок")
            if isinstance(due_value, date):
                due_date = due_value.isoformat()
            else:
                try:
                    due_date = pd.to_datetime(due_value).date().isoformat()
                except Exception:
                    due_date = (date.today() + timedelta(days=7)).isoformat()
            status = normalize_task_status(row.get("Статус", "К выполнению"))
            priority = str(row.get("Приоритет", "Средний"))
            updated_tasks.append(
                {
                    "id": task_id,
                    "title": title,
                    "owner": str(row.get("Ответственный", "Команда")).strip(),
                    "module": str(row.get("Модуль", "Общая работа")).strip(),
                    "status": normalize_task_status(status),
                    "priority": priority if priority in TASK_PRIORITIES else "Средний",
                    "due_date": due_date,
                    "estimate_hours": float(row.get("Оценка, ч", 2.0) or 0),
                    "source": str(row.get("Источник", "Вручную")).strip(),
                }
            )
        st.session_state.tasks = updated_tasks
        st.session_state.task_counter = counter
        st.toast("Таблица задач сохранена.")
        st.rerun()


@st.dialog("Новая задача")
def render_new_task_dialog() -> None:
    with st.form("new_task_form", clear_on_submit=True):
        new_title = st.text_input("Задача")
        new_owner = st.text_input("Ответственный", value="Команда")
        new_module = st.selectbox(
            "Модуль",
            [
                "Общая работа",
                "Документы",
                "Проверка чертежей",
                "ИИ-помощник",
                "Интерфейс",
                "Тестирование",
                "Защита",
            ],
        )
        new_status = st.selectbox("Статус", TASK_STATUSES)
        new_priority = st.selectbox("Приоритет", TASK_PRIORITIES, index=1)
        new_due = st.date_input("Срок", value=date.today() + timedelta(days=7))
        new_estimate = st.number_input(
            "Оценка, часов",
            min_value=0.0,
            max_value=200.0,
            value=2.0,
            step=0.5,
        )
        submitted = st.form_submit_button(
            "Добавить задачу",
            type="primary",
            width="stretch",
        )

    if submitted:
        if not new_title.strip():
            st.error("Название задачи не может быть пустым.")
        elif add_task(
            title=new_title,
            owner=new_owner,
            module=new_module,
            priority=new_priority,
            status=new_status,
            due_days=max(0, (new_due - date.today()).days),
            source="Вручную",
        ):
            st.session_state.tasks[-1]["estimate_hours"] = float(new_estimate)
            st.toast("Задача добавлена.")
            st.rerun()
        else:
            st.warning("Такая задача уже существует.")


def render_crm_module() -> None:
    tasks = st.session_state.tasks

    with st.container(key="task_header"):
        heading_column, create_column, view_column = st.columns(
            [4.1, 1.15, 2.75],
            gap="small",
            vertical_alignment="center",
        )
        with heading_column:
            render_section_header(
                "Задачи",
                "Собирает работу из проверок и рекомендаций в единый план проекта.",
            )
        with create_column:
            create_task = st.button(
                "Задача",
                icon=":material/add:",
                type="primary",
                width="stretch",
                key="open_new_task_dialog",
            )
        with view_column:
            view = st.segmented_control(
                "Представление",
                ["Канбан", "Таблица"],
                selection_mode="single",
                default="Канбан",
                key="crm_view",
                label_visibility="collapsed",
                width="stretch",
                wrap=False,
                format_func=lambda value: (
                    f":material/view_kanban: {value}"
                    if value == "Канбан"
                    else f":material/table_rows: {value}"
                ),
            ) or "Канбан"

    if create_task:
        render_new_task_dialog()

    readiness, _, _ = readiness_metrics(tasks)
    urgency = urgency_counts(tasks)
    st.markdown(
        f"""
        <div style="display:flex;gap:0.45rem;flex-wrap:wrap;margin:0.15rem 0 0.9rem;">
            <span class="task-urgency overdue">Просрочено · {urgency['overdue']}</span>
            <span class="task-urgency today">Сегодня · {urgency['today']}</span>
            <span class="task-urgency urgent">1–3 дня · {urgency['urgent']}</span>
            <span class="task-urgency soon">4–7 дней · {urgency['soon']}</span>
            <span class="task-urgency planned">Позже · {urgency['planned']}</span>
            <span class="task-urgency done">Готово · {urgency['done']}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.progress(readiness / 100, text="Взвешенный прогресс проекта")

    if view == "Канбан":
        render_kanban(tasks)
    else:
        render_task_editor(tasks)

def parse_drawing_norms(raw_text: str) -> list[dict[str, Any]]:
    norms: list[dict[str, Any]] = []
    for index, line in enumerate(raw_text.splitlines(), start=1):
        if not line.strip() or "|" not in line:
            continue
        parts = [part.strip() for part in line.split("|", 3)]
        if len(parts) < 3:
            continue
        scopes = {
            item.strip()
            for item in (parts[3] if len(parts) == 4 else "dimensions,layout,doors_windows").split(",")
            if item.strip()
        }
        norms.append(
            {
                "id": f"KZ-{len(norms) + 1:02d}",
                "line": index,
                "source": parts[0],
                "clause": parts[1],
                "requirement": parts[2],
                "scopes": scopes,
            }
        )
    return norms


@st.cache_data(show_spinner=False)
def drawing_page_count(file_bytes: bytes, filename: str) -> int:
    if filename.lower().endswith(".pdf"):
        try:
            document = pymupdf.open(stream=file_bytes, filetype="pdf")
            try:
                if document.needs_pass:
                    raise ValueError("PDF защищён паролем.")
                return document.page_count
            finally:
                document.close()
        except ValueError:
            raise
        except Exception as exc:
            raise ValueError(f"Не удалось открыть PDF через PyMuPDF: {exc}") from exc
    return 1


@st.cache_data(show_spinner=False)
def extract_drawing_page(
    file_bytes: bytes,
    filename: str,
    page_index: int = 0,
) -> dict[str, Any]:
    if not file_bytes:
        raise ValueError("Файл пустой или не загрузился.")
    if len(file_bytes) > MAX_UPLOAD_BYTES:
        raise ValueError("Файл больше 20 МБ.")

    extension = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    extraction_mode = "исходное изображение"
    page_count = 1
    try:
        if extension == "pdf":
            document = pymupdf.open(stream=file_bytes, filetype="pdf")
            try:
                if document.needs_pass:
                    raise ValueError("PDF защищён паролем.")
                page_count = document.page_count
                if not page_count:
                    raise ValueError("PDF не содержит страниц.")
                page_index = max(0, min(page_index, page_count - 1))
                page = document.load_page(page_index)
                pixmap = page.get_pixmap(
                    matrix=pymupdf.Matrix(2, 2),
                    alpha=False,
                )
                image = Image.frombytes(
                    "RGB",
                    (pixmap.width, pixmap.height),
                    pixmap.samples,
                )
                source_size = (
                    round(page.rect.width),
                    round(page.rect.height),
                )
                extraction_mode = (
                    f"страница {page_index + 1} PDF, рендер PyMuPDF"
                )
            finally:
                document.close()
        elif extension in {"png", "jpg", "jpeg"}:
            image = Image.open(io.BytesIO(file_bytes))
            image.load()
            source_size = image.size
        else:
            raise ValueError("Поддерживаются только PNG, JPG и PDF.")

        image = ImageOps.exif_transpose(image)
        if extension in {"png", "jpg", "jpeg"}:
            source_size = image.size
        if image.mode not in {"RGB", "RGBA"}:
            image = image.convert("RGB")
        if max(image.size) > 4096:
            image.thumbnail((4096, 4096), Image.Resampling.LANCZOS)
        output = io.BytesIO()
        image.save(output, format="PNG", optimize=True)
        return {
            "png_bytes": output.getvalue(),
            "width": image.width,
            "height": image.height,
            "source_width": source_size[0],
            "source_height": source_size[1],
            "page_count": page_count,
            "page_index": page_index,
            "extraction_mode": extraction_mode,
        }
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Не удалось открыть чертёж: {exc}") from exc


def prepare_drawing_for_vision(image: Image.Image) -> tuple[bytes, str]:
    vision_image = image.convert("RGB")
    vision_image.thumbnail((1800, 1800), Image.Resampling.LANCZOS)
    output = io.BytesIO()
    vision_image.save(output, format="JPEG", quality=90, optimize=True)
    return output.getvalue(), "image/jpeg"


def drawing_prompt(
    check_type: str,
    context: str,
    scale_confirmed: bool,
    image_width: int,
    image_height: int,
    norms: list[dict[str, Any]],
) -> str:
    norm_payload = [
        {
            "id": norm["id"],
            "source": norm["source"],
            "clause": norm["clause"],
            "requirement": norm["requirement"],
            "scopes": sorted(norm["scopes"]),
        }
        for norm in norms
    ]
    return f"""
Проверь архитектурный чертёж как инженер-эксперт. Не выдумывай линии, размеры,
помещения, подписи или нормативные пункты, которых нет на изображении.

Тип проверки: {DRAWING_CHECK_TYPES[check_type]}
Что проверять: {DRAWING_CHECK_SCOPES[check_type]}
Контекст пользователя: {context or "не указан"}
Масштаб подтверждён пользователем: {"да" if scale_confirmed else "нет"}
Размер изображения: {image_width}×{image_height} px.

Нормативная база, использовать только эти записи:
{json.dumps(norm_payload, ensure_ascii=False, indent=2)}

Правила:
- Для найденного несоответствия используй severity="error".
- Для сомнительного или неполного решения используй severity="warning".
- Используй severity="ok" только если evidence содержит конкретный размер, маркировку
  или видимый параметр с числом, а вывод действительно можно проверить.
- Запрещены общие фразы без конкретного подтверждения, например «размеры читаемы»
  или «планировка соответствует». В таком случае используй severity="warning".
- Если норма не подтверждает вывод, используй severity="warning", norm_id="GENERAL".
- Confidence — целое число 0–100, отражающее только уверенность визуального вывода.
- Для каждого замечания обязательно поле "bbox": нормализованные координаты
  [x1, y1, x2, y2], где 0 — край, 1 — противоположный край, либо null.
- Bbox должен охватывать реальную проблемную область. Если локализация невозможна,
  верни "bbox": null; такое замечание показывается с меткой «Без привязки к месту».
- Не используй один и тот же bbox для разных замечаний.
- Не называй размер в мм/м, если он не читается на чертеже или не подтверждён масштабом.
- Если элемент не читается или не показан на изображении, пиши «не обозначены»
  и не утверждай, что элемента нет в проекте.
- Итог должен относиться только к выбранному типу проверки.
- severity="error" допустим только при confidence не ниже 60 и конкретном evidence
  с числом, размером или маркировкой. Иначе используй severity="warning".
- Не возвращай замечание с confidence=0. Если проверить нельзя — верни warning с причиной.
- Если не удаётся проверить ни одного пункта, верни одно warning-замечание с причиной;
  не возвращай пустой список findings и не ставь оценку 100.

Верни ТОЛЬКО валидный JSON:
{{
  "summary": "краткий инженерный вывод",
  "scale_detected": true,
  "drawing_type": "план/разрез/фасад/не определён",
  "score": 0,
  "findings": [
    {{
      "checker": "dimensions|layout|doors_windows",
      "severity": "error|warning|ok",
      "title": "краткое название",
      "observation": "что именно видно",
      "evidence": "подпись, размер или визуальный признак",
      "norm_id": "KZ-01 или GENERAL",
      "confidence": 0,
      "recommendation": "конкретное исправление",
      "bbox": [0.1, 0.1, 0.4, 0.4]
    }}
  ],
  "limitations": ["что нельзя достоверно проверить по изображению"]
}}
""".strip()


def normalize_bbox(value: Any) -> list[float] | None:
    if isinstance(value, dict):
        value = [
            value.get("x1"),
            value.get("y1"),
            value.get("x2"),
            value.get("y2"),
        ]
    if not isinstance(value, (list, tuple)) or len(value) != 4:
        return None
    try:
        coordinates = [float(item) for item in value]
    except (TypeError, ValueError):
        return None
    if any(item > 1.0 for item in coordinates) and all(item <= 100.0 for item in coordinates):
        coordinates = [item / 100.0 for item in coordinates]
    x1, y1, x2, y2 = [max(0.0, min(1.0, item)) for item in coordinates]
    if x2 - x1 < 0.005 or y2 - y1 < 0.005:
        return None
    return [round(x1, 4), round(y1, 4), round(x2, 4), round(y2, 4)]


def format_bbox(value: Any) -> str:
    bbox = normalize_bbox(value)
    if bbox is None:
        return "Без привязки к месту"
    x1, y1, x2, y2 = bbox
    return f"x {x1:.2f}–{x2:.2f}, y {y1:.2f}–{y2:.2f}"


def normalize_drawing_analysis(
    raw_result: dict[str, Any] | None,
    norms: list[dict[str, Any]],
    check_type: str,
    provider: str | None = None,
) -> dict[str, Any]:
    if not raw_result:
        raise ValueError("Модель не вернула структурированный результат проверки.")
    if provider is None:
        try:
            runtime_mode = st.session_state.get(
                "ai_mode",
                st.session_state.get("runtime_mode", RUNTIME_MODE_LOCAL),
            )
        except Exception:
            runtime_mode = RUNTIME_MODE_LOCAL
        is_local_model = str(runtime_mode) == RUNTIME_MODE_LOCAL
    else:
        is_local_model = provider.strip().lower() in {"ollama", "local"}

    norm_map = {item["id"]: item for item in norms}
    raw_findings = raw_result.get("findings") or raw_result.get("issues") or []
    if not isinstance(raw_findings, list):
        raise ValueError("Поле findings должно быть списком.")

    findings: list[dict[str, Any]] = []
    severity_aliases = {
        "error": "error",
        "ошибка": "error",
        "critical": "error",
        "warning": "warning",
        "предупреждение": "warning",
        "ok": "ok",
        "pass": "ok",
        "проверено": "ok",
    }
    checker_aliases = {
        "dimensions": "dimensions",
        "dimension": "dimensions",
        "размеры": "dimensions",
        "layout": "layout",
        "планировка": "layout",
        "doors_windows": "doors_windows",
        "doors": "doors_windows",
        "windows": "doors_windows",
        "двери": "doors_windows",
        "окна": "doors_windows",
    }

    def has_specific_evidence(value: str) -> bool:
        normalized = value.strip()
        if len(normalized.split()) < 4:
            return False
        measurement = re.search(r"\d{3,}", normalized)
        marking = re.search(
            r"\b(?:[A-Za-zА-Яа-я]{1,5}\s*-?\s*\d{1,4}|\d{1,4}\s*(?:мм|см|м))\b",
            normalized,
            flags=re.IGNORECASE,
        )
        return bool(measurement or marking)

    for raw in raw_findings:
        if not isinstance(raw, dict):
            continue
        raw_checker = str(raw.get("checker", raw.get("category", ""))).strip().lower()
        checker = checker_aliases.get(raw_checker)
        if checker is None:
            checker = check_type if check_type != "full" else "layout"
        if check_type != "full" and checker != check_type:
            continue
        severity = severity_aliases.get(str(raw.get("severity", "warning")).lower(), "warning")
        norm_id = str(raw.get("norm_id", "GENERAL")).strip().upper()
        norm = norm_map.get(norm_id)
        if norm:
            source = norm["source"]
            clause = norm["clause"]
            requirement = norm["requirement"]
        else:
            source = "Нормативный источник не подтверждён"
            clause = "GENERAL — требуется выписка из действующей редакции"
            requirement = str(raw.get("normative_basis", "")).strip()
        try:
            confidence = int(float(str(raw.get("confidence", 0)).replace("%", "").strip()))
        except (TypeError, ValueError):
            confidence = 0
        observation = str(raw.get("observation", ""))
        evidence = str(raw.get("evidence", ""))
        recommendation = str(raw.get("recommendation", ""))
        bbox = normalize_bbox(raw.get("bbox"))
        specific_evidence = has_specific_evidence(evidence)
        if confidence < 25:
            continue
        if severity in {"error", "ok"} and (
            not specific_evidence or (severity == "error" and confidence < 60)
        ):
            severity = "warning"
            confidence = min(confidence, 35)
            recommendation = (
                "Подтвердить решение вручную по конкретному размеру, маркировке "
                "или действующему нормативному пункту."
            )
            bbox = None
        findings.append(
            {
                "id": f"H-{len(findings) + 1:02d}",
                "checker": checker,
                "severity": severity,
                "title": str(raw.get("title", "Замечание")),
                "observation": observation,
                "evidence": evidence,
                "norm_id": norm["id"] if norm else "GENERAL",
                "source": source,
                "clause": clause,
                "requirement": requirement,
                "confidence": max(0, min(100, confidence)),
                "recommendation": recommendation,
                "bbox": bbox,
            }
        )

    fallback_used = False
    if not findings and is_local_model:
        fallback_specs = [
            {
                "checker": "layout",
                "severity": "error",
                "title": "Зона санузлов и мокрых точек",
                "observation": (
                    "Автоматически выделена зона для проверки гидроизоляции "
                    "и смежности с жилыми комнатами."
                ),
                "evidence": "Детерминированная fallback-зона архитектурного плана.",
                "source": "СН РК 3.02-01",
                "clause": "Проверка гидроизоляции и смежности с жилыми комнатами",
                "requirement": (
                    "Проверить гидроизоляцию санузлов и мокрых точек, "
                    "а также их смежность с жилыми комнатами."
                ),
                "recommendation": (
                    "Уточнить гидроизоляцию мокрых зон и исключить недопустимую "
                    "смежность с жилыми помещениями."
                ),
                "confidence": 55,
                "bbox_1000": [120, 140, 420, 350],
            },
            {
                "checker": "layout",
                "severity": "warning",
                "title": "Коридор и пути эвакуации",
                "observation": (
                    "Автоматически выделена зона коридора и путей эвакуации."
                ),
                "evidence": "Детерминированная fallback-зона архитектурного плана.",
                "source": "СП РК 2.02-101",
                "clause": "Проверка ширины прохода и направления открывания дверей",
                "requirement": (
                    "Проверить ширину пути эвакуации не менее 1,2 м "
                    "и направление открывания дверей."
                ),
                "recommendation": (
                    "Измерить ширину прохода и проверить, что двери не уменьшают "
                    "эвакуационный путь."
                ),
                "confidence": 50,
                "bbox_1000": [120, 360, 450, 620],
            },
            {
                "checker": "layout",
                "severity": "ok",
                "title": "Жилая комната и световые проёмы",
                "observation": (
                    "Автоматически выделена зона жилой комнаты и световых проёмов."
                ),
                "evidence": "Детерминированная fallback-зона архитектурного плана.",
                "source": "СН РК 3.02-01",
                "clause": "Проверка площади жилого помещения и естественного освещения",
                "requirement": (
                    "Проверить площадь жилого помещения и наличие естественного "
                    "освещения через световые проёмы."
                ),
                "recommendation": (
                    "Сверить площадь помещения и параметры световых проёмов "
                    "с актуальной редакцией норматива."
                ),
                "confidence": 50,
                "bbox_1000": [480, 140, 880, 780],
            },
        ]
        findings = []
        for index, spec in enumerate(fallback_specs, start=1):
            x1, y1, x2, y2 = spec.pop("bbox_1000")
            findings.append(
                {
                    "id": f"H-{index:02d}",
                    **spec,
                    "norm_id": f"KZ-F{index:02d}",
                    "bbox": [x1 / 1000, y1 / 1000, x2 / 1000, y2 / 1000],
                    "bbox_1000": [x1, y1, x2, y2],
                }
            )
        fallback_used = True

    analysis_failed = not findings
    if not findings:
        findings.append(
            {
                "id": "H-01",
                "checker": "layout" if check_type == "full" else check_type,
                "severity": "warning",
                "title": "Проверка не выполнена: модель не вернула проверяемые решения",
                "observation": "Модель не вернула замечаний для выбранного режима.",
                "evidence": "Пустой массив findings; результат не является оценкой чертежа.",
                "norm_id": "GENERAL",
                "source": "Техническое предупреждение",
                "clause": "GENERAL",
                "requirement": "",
                "confidence": 0,
                "recommendation": (
                    "Разделите лист на отдельные этажи, выберите полную проверку "
                    "или используйте более сильную vision-модель."
                ),
                "bbox": None,
            }
        )

    counts = {
        severity: (
            0
            if analysis_failed
            else sum(1 for finding in findings if finding["severity"] == severity)
        )
        for severity in ("error", "warning", "ok")
    }
    calculated_score = round(
        100
        * (counts["ok"] + counts["warning"] * 0.5)
        / max(1, len(findings))
    )
    return {
        "summary": (
            "Локальная vision-модель не вернула структурированные замечания. "
            "Применены три базовые зоны проверки архитектурного плана; "
            "их необходимо подтвердить вручную."
            if fallback_used
            else
            "Модель не вернула проверяемых замечаний. Это не оценка 0/100, "
            "а отсутствие результата анализа."
            if analysis_failed
            else str(raw_result.get("summary", "Проверка завершена."))
        ),
        "scale_detected": bool(raw_result.get("scale_detected", False)),
        "drawing_type": str(raw_result.get("drawing_type", "не определён")),
        "score": None if analysis_failed else max(0, min(100, calculated_score)),
        "analysis_failed": analysis_failed,
        "fallback_used": fallback_used,
        "analysis_mode": "deterministic_fallback" if fallback_used else "vision_model",
        "findings": findings,
        "counts": counts,
        "limitations": [
            str(item)
            for item in raw_result.get("limitations", [])
            if str(item).strip()
        ]
        + (
            [
                "Fallback-зоны являются базовыми областями проверки, а не "
                "подтверждёнными нарушениями.",
                "Для точного вывода требуется проверить размеры, узлы и "
                "актуальные редакции СН РК/СП РК.",
            ]
            if fallback_used
            else []
        ),
        "check_type": check_type,
        "norm_base": [
            {
                "id": norm["id"],
                "source": norm["source"],
                "clause": norm["clause"],
            }
            for norm in norms
        ],
    }


def drawing_font(size: int) -> ImageFont.ImageFont:
    font_paths = [
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/Library/Fonts/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
    ]
    for path in font_paths:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except OSError:
                continue
    return ImageFont.load_default()


def build_drawing_overlay(image: Image.Image, findings: list[dict[str, Any]]) -> bytes:
    base = image.convert("RGBA")
    overlay = Image.new("RGBA", base.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    width, height = base.size
    line_width = max(3, round(min(width, height) * 0.004))
    font_size = max(14, round(min(width, height) * 0.018))
    font = drawing_font(font_size)
    for index, finding in enumerate(findings, start=1):
        bbox = finding.get("bbox")
        if not bbox:
            continue
        x1, y1, x2, y2 = bbox
        left, top = round(x1 * width), round(y1 * height)
        right, bottom = round(x2 * width), round(y2 * height)
        severity = finding.get("severity", "warning")
        label, hex_color = DRAWING_SEVERITIES.get(severity, DRAWING_SEVERITIES["warning"])
        rgb = tuple(int(hex_color[position : position + 2], 16) for position in (1, 3, 5))
        draw.rectangle(
            (left, top, right, bottom),
            outline=(*rgb, 255),
            width=line_width,
            fill=(*rgb, 32),
        )
        code = {"error": "E", "warning": "W", "ok": "OK"}.get(severity, "W")
        label_text = f"{code}{index:02d}"
        text_bbox = draw.textbbox((0, 0), label_text, font=font)
        text_width = text_bbox[2] - text_bbox[0]
        text_height = text_bbox[3] - text_bbox[1]
        padding = max(4, line_width)
        label_left = max(0, min(left, width - text_width - padding * 2))
        label_top = max(0, top - text_height - padding * 2)
        draw.rounded_rectangle(
            (
                label_left,
                label_top,
                label_left + text_width + padding * 2,
                label_top + text_height + padding * 2,
            ),
            radius=max(3, padding),
            fill=(*rgb, 235),
        )
        text_color = (20, 25, 30, 255) if severity == "warning" else (255, 255, 255, 255)
        draw.text(
            (label_left + padding, label_top + padding - text_bbox[1]),
            label_text,
            font=font,
            fill=text_color,
        )
    output = io.BytesIO()
    Image.alpha_composite(base, overlay).convert("RGB").save(output, format="PNG")
    return output.getvalue()


def drawing_report_markdown(
    analysis: dict[str, Any],
    filename: str,
    page_index: int,
    config: LLMConfig,
) -> str:
    check_type = analysis.get("check_type", "")
    score_text = (
        "Проверка не выполнена"
        if analysis.get("analysis_failed")
        else f"{analysis.get('score', 0)}/100"
    )
    lines = [
        "# AI Drawing Checker — отчёт о проверке",
        "",
        f"- **Файл:** {filename}",
        f"- **Страница:** {page_index + 1}",
        f"- **Проверка:** {DRAWING_CHECK_TYPES.get(check_type, check_type)}",
        f"- **Модель:** {config.provider} / {config.model}",
        f"- **Общая оценка:** {score_text}",
        f"- **Тип чертежа:** {analysis.get('drawing_type', 'не определён')}",
        f"- **Масштаб определён:** {'да' if analysis.get('scale_detected') else 'нет'}",
        "",
        "## Заключение",
        "",
        analysis.get("summary", ""),
        "",
        "## Замечания",
        "",
    ]
    for finding in analysis.get("findings", []):
        severity = DRAWING_SEVERITIES.get(
            finding.get("severity"), DRAWING_SEVERITIES["warning"]
        )[0]
        lines.extend(
            [
                f"### {finding.get('id')} · {severity} · {finding.get('title')}",
                "",
                f"**Наблюдение:** {finding.get('observation') or '—'}",
                "",
                f"**Визуальное подтверждение:** {finding.get('evidence') or '—'}",
                "",
                f"**Норма:** {finding.get('norm_id')} · {finding.get('source')} — "
                f"{finding.get('clause')}",
                "",
                f"**Требование:** {finding.get('requirement') or '—'}",
                "",
                f"**Уверенность ИИ:** {finding.get('confidence', 0)}%",
                "",
                f"**Рекомендация:** {finding.get('recommendation') or '—'}",
                "",
                f"**Привязка к месту:** {format_bbox(finding.get('bbox'))}",
                "",
            ]
        )
    if analysis.get("limitations"):
        lines.extend(["## Ограничения проверки", ""])
        lines.extend(f"- {item}" for item in analysis["limitations"])
    lines.extend(
        [
            "",
            "> Результат является вспомогательным. Финальное решение принимает "
            "квалифицированный специалист по актуальной редакции СН РК/СП РК.",
        ]
    )
    return "\n".join(lines)


def build_drawing_pdf(
    analysis: dict[str, Any],
    filename: str,
    page_index: int,
    config: LLMConfig,
    overlay_image: bytes | Image.Image | None,
    checked_at: date | None = None,
) -> bytes:
    bundled_font = Path(__file__).resolve().parent / "fonts" / "DejaVuSans.ttf"
    regular_font = str(bundled_font) if bundled_font.is_file() else next(
        (
            path
            for path in [
                "/System/Library/Fonts/Supplemental/Arial.ttf",
                "/Library/Fonts/Arial.ttf",
                "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
                "C:/Windows/Fonts/arial.ttf",
            ]
            if os.path.exists(path)
        ),
        None,
    )
    bold_font = next(
        (
            path
            for path in [
                "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
                "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf",
                "C:/Windows/Fonts/arialbd.ttf",
            ]
            if os.path.exists(path)
        ),
        regular_font,
    )
    if not regular_font:
        raise RuntimeError("Не найден TTF-шрифт с поддержкой кириллицы.")

    regular_name = "ProjectPilotRegular"
    bold_name = "ProjectPilotBold"
    pdfmetrics.registerFont(TTFont(regular_name, regular_font))
    pdfmetrics.registerFont(TTFont(bold_name, bold_font))

    buffer = io.BytesIO()
    document = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=15 * mm,
        rightMargin=15 * mm,
        topMargin=15 * mm,
        bottomMargin=17 * mm,
        title="Отчёт проверки архитектурного чертежа (AI Drawing Checker)",
        author=APP_NAME,
    )

    def clean(value: Any, fallback: str = "—") -> str:
        text = str(value if value is not None and value != "" else fallback)
        return (
            text.replace("\r", " ")
            .replace("\t", " ")
            .replace("\u200b", "")
            .strip()
        )

    def paragraph(value: Any, style: ParagraphStyle) -> Paragraph:
        text = xml_escape(clean(value)).replace("\n", "<br/>")
        return Paragraph(text, style)

    title_style = ParagraphStyle(
        "DrawingTitle",
        fontName=bold_name,
        fontSize=16,
        leading=20,
        textColor=colors.HexColor("#0F2D41"),
        spaceAfter=12,
    )
    section_style = ParagraphStyle(
        "DrawingSection",
        fontName=bold_name,
        fontSize=13,
        leading=16,
        textColor=colors.HexColor("#176B87"),
        spaceBefore=10,
        spaceAfter=5,
    )
    body_style = ParagraphStyle(
        "DrawingBody",
        fontName=regular_name,
        fontSize=9,
        leading=12,
        textColor=colors.HexColor("#465264"),
        spaceAfter=4,
    )
    label_style = ParagraphStyle(
        "DrawingLabel",
        parent=body_style,
        fontName=bold_name,
        textColor=colors.HexColor("#1E2D41"),
    )
    detail_style = ParagraphStyle(
        "DrawingDetail",
        parent=body_style,
        fontSize=8.6,
        leading=11,
        spaceAfter=0,
    )
    caption_style = ParagraphStyle(
        "DrawingCaption",
        parent=body_style,
        fontSize=8,
        leading=10,
        alignment=TA_CENTER,
        textColor=colors.HexColor("#697385"),
    )

    check_date = checked_at or date.today()
    counts = analysis.get("counts", {})
    score_text = (
        "Не оценено"
        if analysis.get("analysis_failed")
        else f"{analysis.get('score', 0)}/100"
    )
    mode_text = (
        "Детерминированный fallback"
        if analysis.get("analysis_mode") == "deterministic_fallback"
        else "Анализ vision-моделью"
    )
    check_type = DRAWING_CHECK_TYPES.get(
        analysis.get("check_type", ""),
        analysis.get("check_type", "—"),
    )

    story: list[Any] = [
        paragraph(
            "Отчёт проверки архитектурного чертежа "
            "(AI Drawing Checker)",
            title_style,
        )
    ]
    summary_rows = [
        ("Дата проверки", check_date.strftime("%d.%m.%Y")),
        ("Файл", filename),
        ("Страница", page_index + 1),
        ("Тип проверки", check_type),
        ("Режим анализа", mode_text),
        ("Модель", f"{config.provider} / {config.model}"),
        ("Итоговая оценка", score_text),
        ("Ошибки", counts.get("error", 0)),
        ("Предупреждения", counts.get("warning", 0)),
        ("Проверенные элементы", counts.get("ok", 0)),
    ]
    summary_table = Table(
        [
            [paragraph(label, label_style), paragraph(value, body_style)]
            for label, value in summary_rows
        ],
        colWidths=[45 * mm, None],
        hAlign="LEFT",
    )
    summary_table.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#D9DFE7")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F1F5F8")),
                ("BACKGROUND", (1, 0), (1, -1), colors.white),
            ]
        )
    )
    story.extend(
        [
            Paragraph("Сводка проверки", section_style),
            summary_table,
            Spacer(1, 7),
            paragraph("Заключение", label_style),
            paragraph(analysis.get("summary", "—"), body_style),
            Spacer(1, 5),
            paragraph("Ограничения анализа", label_style),
        ]
    )
    limitations = analysis.get("limitations") or ["Ограничения не указаны."]
    for limitation in limitations:
        story.append(paragraph(f"• {clean(limitation)}", body_style))

    image_source: Image.Image | None = None
    if isinstance(overlay_image, (bytes, bytearray)):
        image_source = Image.open(io.BytesIO(bytes(overlay_image))).copy()
    elif isinstance(overlay_image, Image.Image):
        image_source = overlay_image.copy()

    overlay_story: list[Any] = [
        Paragraph("Чертёж с цветовым overlay", section_style)
    ]
    if image_source:
        if image_source.mode not in {"RGB", "RGBA"}:
            image_source = image_source.convert("RGB")
        image_stream = io.BytesIO()
        image_source.save(image_stream, format="PNG")
        image_stream.seek(0)
        max_width = A4[0] - 30 * mm
        max_height = 105 * mm
        scale = min(
            max_width / max(1, image_source.width),
            max_height / max(1, image_source.height),
        )
        overlay_story.extend(
            [
                ReportLabImage(
                    image_stream,
                    width=image_source.width * scale,
                    height=image_source.height * scale,
                ),
                Spacer(1, 4),
                paragraph(
                    "Красный — ошибка; жёлтый — предупреждение; "
                    "зелёный — проверенный элемент.",
                    caption_style,
                ),
            ]
        )
    else:
        overlay_story.append(
            paragraph("Overlay не сформирован для текущего результата.", body_style)
        )
    story.extend([Spacer(1, 6), KeepTogether(overlay_story), PageBreak()])

    story.append(Paragraph("Детализированные замечания", section_style))
    status_labels = {
        "error": ("Ошибка", "#B8324B"),
        "warning": ("Предупреждение", "#A97400"),
        "ok": ("Проверено", "#087657"),
    }
    for finding in analysis.get("findings", []):
        status, status_color = status_labels.get(
            finding.get("severity", "warning"),
            status_labels["warning"],
        )
        heading = (
            f"{xml_escape(clean(finding.get('id')))} · "
            f'<font color="{status_color}">{xml_escape(status)}</font> · '
            f"{xml_escape(clean(finding.get('title'), 'Замечание'))}"
        )
        detail_rows = [
            ("Наблюдение", finding.get("observation")),
            ("Подтверждение", finding.get("evidence")),
            (
                "Норма СН РК / СП РК",
                (
                    f"{clean(finding.get('norm_id'))} · "
                    f"{clean(finding.get('source'))} · "
                    f"{clean(finding.get('clause'))}"
                ),
            ),
            ("Требование", finding.get("requirement")),
            ("Рекомендация", finding.get("recommendation")),
            ("Уверенность ИИ", f"{finding.get('confidence', 0)}%"),
            ("Привязка к месту", format_bbox(finding.get("bbox"))),
        ]
        detail_table = Table(
            [
                [paragraph(label, label_style), paragraph(value, detail_style)]
                for label, value in detail_rows
            ],
            colWidths=[38 * mm, None],
        )
        detail_table.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#D9DFE7")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 3),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                    ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F4F7FA")),
                    ("BACKGROUND", (1, 0), (1, -1), colors.white),
                ]
            )
        )
        story.append(
            KeepTogether(
                [
                    Paragraph(heading, section_style),
                    detail_table,
                    Spacer(1, 8),
                ]
            )
        )

    def draw_footer(canvas, doc) -> None:
        canvas.saveState()
        canvas.setFont(regular_name, 8)
        canvas.setFillColor(colors.HexColor("#687385"))
        canvas.drawCentredString(
            A4[0] / 2,
            8 * mm,
            f"AI Drawing Checker · страница {doc.page}",
        )
        canvas.restoreState()

    document.build(story, onFirstPage=draw_footer, onLaterPages=draw_footer)
    return buffer.getvalue()

def render_drawing_card(finding: dict[str, Any]) -> None:
    severity = finding.get("severity", "warning")
    label, color = DRAWING_SEVERITIES.get(severity, DRAWING_SEVERITIES["warning"])
    location = format_bbox(finding.get("bbox"))
    st.markdown(
        f"""
        <div class="drawing-card {html.escape(severity)}">
            <div class="mini-kicker" style="color:{color}">
                {html.escape(label)} · {html.escape(finding.get("id", ""))}
            </div>
            <b>{html.escape(str(finding.get("title", "Замечание")))}</b>
            <p><strong>Наблюдение:</strong>
                {html.escape(str(finding.get("observation", "—")))}
            </p>
            <p><strong>Подтверждение:</strong>
                {html.escape(str(finding.get("evidence", "—")))}
            </p>
            <p><strong>Норма:</strong>
                {html.escape(str(finding.get("norm_id", "GENERAL")))}
                ·
                {html.escape(str(finding.get("source", "—")))}
                · {html.escape(str(finding.get("clause", "—")))}
            </p>
            <p><strong>Требование:</strong>
                {html.escape(str(finding.get("requirement") or "Уточните по выписке."))}
            </p>
            <p><strong>Рекомендация:</strong>
                {html.escape(str(finding.get("recommendation", "—")))}
            </p>
            <p><strong>Привязка к месту:</strong>
                {html.escape(str(location))}
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.progress(
        max(0, min(100, int(finding.get("confidence", 0)))) / 100,
        text=f"Уверенность ИИ: {finding.get('confidence', 0)}%",
    )


def drawing_crm_candidates(findings: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return [
        finding
        for finding in findings
        if finding.get("severity") in {"error", "warning"}
    ]


def drawing_crm_priority(severity: str, selected_priority: str) -> str:
    if selected_priority in TASK_PRIORITIES:
        return selected_priority
    return "Высокий" if severity == "error" else "Средний"


def render_drawing_module(config: LLMConfig) -> None:
    render_section_header(
        "Проверка архитектурного чертежа",
        "Находит замечания на плане и показывает их поверх исходного изображения.",
    )
    norms_are_demo = (
        st.session_state.get("drawing_norms_text", DEFAULT_DRAWING_NORMS).strip()
        == DEFAULT_DRAWING_NORMS.strip()
    )
    if norms_are_demo and DEFAULT_DRAWING_NORMS_DEMO:
        st.markdown(
            '<div class="demo-note">'
            f'<span class="demo-badge">{html.escape(DEFAULT_DRAWING_NORMS_BADGE)}</span>'
            "Перед защитой замените их актуальными официальными пунктами."
            "</div>",
            unsafe_allow_html=True,
        )
    render_step("Шаг 1", "Загрузка чертежа")
    uploaded = st.file_uploader(
        "Перетащите файл или выберите",
        type=["png", "jpg", "jpeg", "pdf"],
        key="drawing_uploader",
        help="PNG, JPG или PDF. Выбранная страница PDF растрируется через PyMuPDF.",
    )
    st.caption("до 20 МБ · PNG, JPG, PDF")
    if uploaded is None:
        render_empty_state(
            "architecture",
            "Загрузите один лист планировки, чтобы проверить замечания по нормам.",
        )
        return

    file_bytes = uploaded.getvalue()
    try:
        pages = drawing_page_count(file_bytes, uploaded.name)
    except Exception as exc:
        st.error(f"Не удалось прочитать файл: {exc}")
        return
    page_index = 0
    if pages > 1:
        page_index = st.selectbox(
            "Страница PDF",
            list(range(pages)),
            format_func=lambda value: f"Страница {value + 1}",
            key=f"drawing_page_{hashlib.sha256(file_bytes[:2048]).hexdigest()[:8]}",
        )

    source_hash = hashlib.sha256(
        file_bytes + f":{uploaded.name}:{page_index}".encode("utf-8")
    ).hexdigest()
    if source_hash != st.session_state.drawing_source_hash:
        st.session_state.drawing_source_hash = source_hash
        st.session_state.drawing_source_name = uploaded.name
        st.session_state.drawing_analysis = None
        st.session_state.drawing_overlay_bytes = None

    try:
        drawing = extract_drawing_page(file_bytes, uploaded.name, page_index)
    except Exception as exc:
        st.error(str(exc))
        return
    register_project_material(
        uploaded.name,
        DRAWING_SECTION,
        source="Раздел «Чертежи»",
        status=f"Страница {page_index + 1} подготовлена",
    )
    image = Image.open(io.BytesIO(drawing["png_bytes"])).convert("RGB")

    st.image(
        image,
        caption=(
            f"{uploaded.name} · {drawing['width']}×{drawing['height']} px · "
            f"{drawing['extraction_mode']}"
        ),
        width="stretch",
    )
    if drawing["width"] > drawing["height"] * 1.25:
        st.caption(
            "Если на листе несколько планов, загрузите каждый этаж отдельным "
            "изображением — это заметно повышает точность."
        )

    render_step("Шаг 2", "Параметры")
    with st.expander("Параметры проверки", expanded=False):
        check_type_label = st.selectbox(
            "Тип проверки",
            list(DRAWING_CHECK_TYPES.values()),
            index=3,
            key="drawing_check_type",
        )
        check_type = next(
            key for key, label in DRAWING_CHECK_TYPES.items() if label == check_type_label
        )
        context = st.text_area(
            "Контекст чертежа",
            placeholder=(
                "Например: общественное здание, план 1-го этажа, "
                "требуется проверить эвакуацию."
            ),
            key="drawing_context",
            height=95,
        )
        scale_confirmed = st.checkbox(
            "На чертеже указан масштаб или единицы измерения",
            key="drawing_scale_confirmed",
        )
        st.caption(
            "Формат: ДОКУМЕНТ | ПУНКТ | ТРЕБОВАНИЕ | ТИПЫ ЧЕРЕЗ ЗАПЯТУЮ."
        )
        if st.button("Вернуть демонстрационную базу", key="reset_drawing_norms"):
            st.session_state.drawing_norms_text = DEFAULT_DRAWING_NORMS
            st.rerun()
        st.text_area(
            "Нормативные выписки",
            key="drawing_norms_text",
            height=160,
            label_visibility="collapsed",
        )

    if not llm_ready(config):
        st.warning("Для vision-проверки настройте Ollama или облачный API.")
    elif config.mode == "local":
        st.caption(
            "Для Ollama требуется vision-модель, например `qwen2.5vl:3b` или `llava`."
        )
    with st.container(
        key="drawing_check_action",
        horizontal=True,
        horizontal_alignment="right",
    ):
        run_check = st.button(
            "Проверить чертёж",
            type="primary",
            width="content",
            disabled=not llm_ready(config),
        )

    norms = parse_drawing_norms(st.session_state.drawing_norms_text)
    if not norms:
        st.warning("В нормативной базе нет валидных строк формата DOC | CLAUSE | REQUIREMENT.")

    if run_check:
        if not norms:
            st.error("Добавьте хотя бы один нормативный пункт.")
        else:
            vision_bytes, mime_type = prepare_drawing_for_vision(image)
            with st.spinner("Vision-модель изучает геометрию, подписи и нормативные признаки…"):
                try:
                    raw = call_vision_llm(
                        drawing_prompt(
                            check_type,
                            context,
                            scale_confirmed,
                            drawing["width"],
                            drawing["height"],
                            norms,
                        ),
                        vision_bytes,
                        mime_type,
                        config,
                        system_prompt=(
                            "Ты эксперт по архитектурным чертежам и строительным нормам "
                            "Республики Казахстан. Ты не выдумываешь невидимые элементы "
                            "и возвращаешь только валидный JSON."
                        ),
                        max_tokens=max(1800, config.max_tokens),
                    )
                    parsed = parse_json_object(raw)
                    if parsed is None:
                        raise ValueError(
                            "Vision-модель вернула ответ не в формате JSON. Повторите проверку."
                        )
                    analysis = normalize_drawing_analysis(parsed, norms, check_type)
                    analysis["provider"] = config.provider
                    analysis["model"] = config.model
                    st.session_state.drawing_analysis = analysis
                    st.session_state.drawing_checker = check_type
                    st.session_state.drawing_overlay_bytes = build_drawing_overlay(
                        image,
                        analysis["findings"],
                    )
                except (LLMError, ValueError) as exc:
                    st.error(str(exc))

    analysis = st.session_state.drawing_analysis
    if not analysis:
        return

    counts = analysis["counts"]
    analysis_failed = bool(analysis.get("analysis_failed"))
    score_cols = st.columns(4)
    score_cols[0].metric(
        "Соответствие",
        "Не оценено" if analysis_failed else f"{analysis['score']}/100",
    )
    score_cols[1].metric("Ошибки", counts["error"])
    score_cols[2].metric("Предупреждения", counts["warning"])
    score_cols[3].metric("Проверено", counts["ok"])
    if analysis_failed:
        st.warning(analysis["summary"])
    else:
        st.info(analysis["summary"])

    crm_findings = drawing_crm_candidates(analysis["findings"])
    drawing_col, findings_col = st.columns([1.45, 1], gap="large")
    with drawing_col:
        st.markdown("**Чертёж с наложением**")
        st.markdown(
            """
            <div class="drawing-legend">
                <span style="color:#d93f4c">■ Ошибка</span>
                <span style="color:#e8a317">■ Предупреждение</span>
                <span style="color:#12a150">■ Проверено</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if analysis_failed:
            st.info("Overlay не создан, поскольку модель не вернула проверяемых зон.")
        elif st.session_state.drawing_overlay_bytes:
            st.image(st.session_state.drawing_overlay_bytes, width="stretch")
        st.caption(
            f"Тип: {analysis.get('drawing_type', 'не определён')} · "
            f"Масштаб: {'определён' if analysis.get('scale_detected') else 'не подтверждён'}"
        )
        if analysis.get("limitations"):
            st.markdown("**Ограничения анализа**")
            for limitation in analysis["limitations"]:
                st.markdown(f"- {limitation}")

    with findings_col:
        severity_filter = st.selectbox(
            "Фильтр замечаний",
            ["Все", "Ошибки", "Предупреждения", "Проверенные"],
            key="drawing_severity_filter",
        )
        severity_map = {
            "Все": None,
            "Ошибки": "error",
            "Предупреждения": "warning",
            "Проверенные": "ok",
        }
        selected_severity = severity_map[severity_filter]
        filtered_findings = [
            finding
            for finding in analysis["findings"]
            if selected_severity is None or finding.get("severity") == selected_severity
        ]
        if filtered_findings:
            for finding in filtered_findings:
                render_drawing_card(finding)
        else:
            st.caption("Нет замечаний с выбранным уровнем.")

    report = drawing_report_markdown(
        analysis,
        uploaded.name,
        page_index,
        config,
    )
    overlay_for_pdf = None
    if st.session_state.drawing_overlay_bytes:
        overlay_for_pdf = Image.open(
            io.BytesIO(st.session_state.drawing_overlay_bytes)
        ).copy()
    try:
        pdf_report = build_drawing_pdf(
            analysis=analysis,
            filename=uploaded.name,
            page_index=page_index,
            config=config,
            overlay_image=overlay_for_pdf,
        )
    except Exception as exc:
        pdf_report = None
        st.error(f"Не удалось сформировать PDF-отчёт: {exc}")

    if pdf_report:
        download_png, download_md, download_pdf, tasks_col = st.columns(4)
    else:
        download_png, download_md, tasks_col = st.columns(3)
        download_pdf = None
    download_png.download_button(
        "Скачать PNG",
        data=st.session_state.drawing_overlay_bytes or b"",
        file_name="drawing_check_overlay.png",
        mime="image/png",
        width="stretch",
        disabled=not st.session_state.drawing_overlay_bytes,
    )
    download_md.download_button(
        "Скачать Markdown",
        data=report.encode("utf-8"),
        file_name="ai_drawing_checker_report.md",
        mime="text/markdown",
        width="stretch",
    )
    if download_pdf is not None and pdf_report:
        download_pdf.download_button(
            "Скачать PDF",
            data=pdf_report,
            file_name="ai_drawing_checker_report.pdf",
            mime="application/pdf",
            width="stretch",
        )
    with tasks_col:
        with st.popover(
            "Добавить в задачи",
            icon=":material/add_task:",
            width="stretch",
            disabled=analysis_failed or not crm_findings,
        ):
            if not crm_findings:
                st.caption("В результате нет ошибок или предупреждений для задач.")
            else:
                error_count = sum(
                    1
                    for finding in crm_findings
                    if finding["severity"] == "error"
                )
                warning_count = len(crm_findings) - error_count
                st.caption(
                    f"К отправке: {len(crm_findings)}. "
                    f"Ошибок: {error_count}, предупреждений: {warning_count}."
                )
                with st.form("drawing_to_crm_form"):
                    owner_choice = st.selectbox(
                        "Кому назначить",
                        DRAWING_CRM_OWNERS,
                        key="drawing_crm_owner",
                    )
                    custom_owner = ""
                    if owner_choice == "Другое":
                        custom_owner = st.text_input(
                            "Свой ответственный",
                            placeholder="Например: BIM-координатор",
                            key="drawing_crm_custom_owner",
                        )
                    priority_choice = st.selectbox(
                        "Приоритет",
                        [DRAWING_CRM_AUTO_PRIORITY, *TASK_PRIORITIES],
                        key="drawing_crm_priority",
                        help=(
                            "«По важности замечания» назначит высокий приоритет ошибкам "
                            "и средний предупреждениям."
                        ),
                    )
                    default_due_days = 3 if error_count else 7
                    due_date = st.date_input(
                        "Срок выполнения",
                        value=date.today() + timedelta(days=default_due_days),
                        key="drawing_crm_due_date",
                    )
                    st.caption(
                        "Будут созданы отдельные задачи в CRM с источником "
                        "«AI Drawing Checker». Одинаковые задачи повторно не добавляются."
                    )
                    submitted = st.form_submit_button(
                        "Отправить в задачи",
                        type="primary",
                        width="stretch",
                    )

                if submitted:
                    resolved_owner = (
                        custom_owner.strip()
                        if owner_choice == "Другое"
                        else owner_choice
                    )
                    if not resolved_owner:
                        st.error("Укажите ответственного за исправление замечаний.")
                    else:
                        due_days = max(0, (due_date - date.today()).days)
                        added = 0
                        for finding in crm_findings:
                            if add_task(
                                title=f"Чертёж: {finding['title']}",
                                owner=resolved_owner,
                                module="Проверка чертежей",
                                priority=drawing_crm_priority(
                                    finding["severity"],
                                    priority_choice,
                                ),
                                due_days=due_days,
                                source="AI Drawing Checker",
                            ):
                                added += 1
                        if added:
                            st.success(
                                f"В CRM отправлено задач: {added}. "
                                f"Ответственный: {resolved_owner}. "
                                f"Срок: {due_date.strftime('%d.%m.%Y')}."
                            )
                            st.toast(
                                f"Добавлено {added} {russian_task_word(added)}"
                            )
                        else:
                            st.info(
                                "Эти замечания уже есть в CRM. "
                                "Повторные задачи не создавались."
                            )
                            st.toast("Новые задачи не появились.")


def render_overview(config: LLMConfig) -> None:
    tasks = st.session_state.tasks
    readiness, _, overdue = readiness_metrics(tasks)
    doc_score = (
        st.session_state.doc_analysis.get("completeness_score", 0)
        if st.session_state.doc_analysis
        else None
    )
    drawing_score = (
        st.session_state.drawing_analysis.get("score", 0)
        if st.session_state.drawing_analysis
        else None
    )
    with st.container(key="overview_metrics"):
        columns = st.columns(4, gap="small")
        with columns[0]:
            with st.container(key="home_readiness_metric"):
                st.metric(
                    "Готовность MVP",
                    f"{readiness:.0f}%",
                    f"{overdue} просрочено" if overdue else "без просрочек",
                )
        with columns[1]:
            with st.container(key="home_documents_metric"):
                st.metric(
                    "Документы",
                    f"{doc_score}/100" if doc_score is not None else "—",
                    "ещё не запускали" if doc_score is None else None,
                    delta_color="off",
                )
        with columns[2]:
            with st.container(key="home_drawings_metric"):
                st.metric(
                    "Чертежи",
                    f"{drawing_score}/100" if drawing_score is not None else "—",
                    "ещё не запускали" if drawing_score is None else None,
                    delta_color="off",
                )
        with columns[3]:
            with st.container(key="home_sources_metric"):
                st.metric(
                    "Источники",
                    len(st.session_state.knowledge_docs),
                )


def render_home(config: LLMConfig) -> None:
    render_overview(config)

    heading_column, action_column = st.columns(
        [5.2, 1.4],
        gap="small",
        vertical_alignment="center",
    )
    with heading_column:
        st.markdown(
            """
            <div class="home-task-heading">
                <div>
                    <h2>Ближайшие задачи</h2>
                    <p>Самые срочные задачи проекта.</p>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with action_column:
        with st.container(
            key="home_tasks_action",
            horizontal=True,
            horizontal_alignment="right",
        ):
            st.button(
                "Все задачи",
                key="open_tasks_from_home",
                width="content",
                on_click=navigate_to_section,
                args=(TASKS_SECTION,),
            )

    open_tasks = sorted(
        [
            task
            for task in st.session_state.tasks
            if task.get("status") != "Готово"
        ],
        key=lambda task: (
            task_urgency(task)["rank"],
            str(task.get("due_date", "")),
            -PRIORITY_WEIGHTS.get(task.get("priority", "Средний"), 1.5),
        ),
    )[:3]
    if open_tasks:
        rows = ""
        for task in open_tasks:
            urgency = task_urgency(task)
            rows += (
                f'<div class="home-task-row {urgency["level"]}">'
                "<div>"
                f'<strong>{html.escape(str(task.get("title", "Задача")))}</strong>'
                '<span class="home-task-owner">'
                f'{html.escape(str(task.get("owner", "Команда")))} · '
                f'{html.escape(normalize_task_status(task.get("status")))}'
                "</span>"
                "</div>"
                f'<span class="home-task-urgency {urgency["level"]}">'
                f'{html.escape(str(urgency["label"]))}</span>'
                "</div>"
            )
        st.markdown(
            f'<div class="home-task-list">{rows}</div>',
            unsafe_allow_html=True,
        )
    else:
        st.success("Открытых задач нет.")


def main() -> None:
    st.set_page_config(
        page_title=APP_NAME,
        page_icon=":material/rocket_launch:",
        layout="wide",
        initial_sidebar_state="collapsed",
        menu_items={
            "About": (
                "ProjectPilot AI — учебный MVP для аудита документов и чертежей, "
                "ИИ-помощи и управления задачами."
            )
        },
    )
    inject_styles()
    initialize_state()
    config = render_sidebar()
    render_header()
    active_section = render_navigation()
    render_quick_ai_access(config, active_section)

    if active_section == HOME_SECTION:
        render_home(config)
    elif active_section == DOCUMENT_SECTION:
        render_document_module(config)
    elif active_section == DRAWING_SECTION:
        render_drawing_module(config)
    elif active_section == TASKS_SECTION:
        render_crm_module()
    elif active_section == AI_ASSISTANT_SECTION:
        render_ai_assistant_module(config)


if __name__ == "__main__":
    main()
