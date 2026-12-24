"""Shared authenticated AppTest setup for interface regression tests."""
from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from streamlit.testing.v1 import AppTest

import app


PROJECT_ROOT = Path(__file__).resolve().parents[1]
APP_PATH = PROJECT_ROOT / "app.py"
CAPTAIN_EMAIL = "captain@test.local"
CAPTAIN_PASSWORD = "CaptainPass123"


class AuthenticatedAppTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._auth_tmp = tempfile.TemporaryDirectory()
        self.auth_db_path = Path(self._auth_tmp.name) / "auth.sqlite3"
        self._auth_env = mock.patch.dict(
            os.environ,
            {app.AUTH_DB_ENV: str(self.auth_db_path)},
        )
        self._auth_env.start()
        app.create_user(
            email=CAPTAIN_EMAIL,
            password=CAPTAIN_PASSWORD,
            role=app.ROLE_CAPTAIN,
            permissions=list(app.SECTION_OPTIONS),
            db_path=self.auth_db_path,
        )

    def tearDown(self) -> None:
        self._auth_env.stop()
        self._auth_tmp.cleanup()

    def login(self, at: AppTest, email: str, password: str) -> None:
        email_input = next(
            item for item in at.text_input if item.key == "login_email"
        )
        password_input = next(
            item for item in at.text_input if item.key == "login_password"
        )
        email_input.input(email)
        password_input.input(password)
        next(item for item in at.button if item.label == "Войти").click().run()

    def new_app(self, authenticated: bool = True) -> AppTest:
        at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
        if authenticated:
            self.login(at, CAPTAIN_EMAIL, CAPTAIN_PASSWORD)
        return at
