"""Role-based access and account management tests."""
from __future__ import annotations

import os
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from streamlit.testing.v1 import AppTest

import app
from auth_support import (
    APP_PATH,
    AuthenticatedAppTestCase,
    CAPTAIN_EMAIL,
    CAPTAIN_PASSWORD,
)


class AuthStorageTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmp.name) / "auth.sqlite3"
        self._env = mock.patch.dict(
            os.environ,
            {app.AUTH_DB_ENV: str(self.db_path)},
        )
        self._env.start()

    def tearDown(self) -> None:
        self._env.stop()
        self._tmp.cleanup()

    def test_first_user_becomes_captain_with_full_access(self) -> None:
        captain = app.create_user(
            email="Captain@Example.com",
            password="CaptainPass123",
            permissions=[app.DOCUMENT_SECTION],
        )
        self.assertEqual(captain["role"], app.ROLE_CAPTAIN)
        self.assertEqual(captain["email"], "captain@example.com")
        self.assertEqual(captain["permissions"], list(app.SECTION_OPTIONS))
        self.assertTrue(app.user_can_access(app.ADMIN_SECTION, captain))
        self.assertTrue(app.user_can_access(app.DRAWING_SECTION, captain))

    def test_bundled_seed_creates_captain_once(self) -> None:
        captain = app.seed_initial_captain()
        self.assertIsNotNone(captain)
        self.assertEqual(captain["email"], "captain@projectpilot.ai")
        self.assertEqual(captain["role"], app.ROLE_CAPTAIN)
        self.assertEqual(captain["permissions"], list(app.SECTION_OPTIONS))
        self.assertIsNone(app.seed_initial_captain())
        self.assertEqual(len(app.list_users()), 1)

    def test_four_team_roles_have_expected_labels_and_can_be_assigned(self) -> None:
        self.assertEqual(
            app.ROLE_LABELS,
            {
                app.ROLE_CAPTAIN: "Жоба жетекшісі",
                app.ROLE_DESIGNER: "Дизайнер және байланымашы",
                app.ROLE_AI_ENGINEER: "ЖИ инженері және деректер талдаушысы",
                app.ROLE_PROTOTYPE_DEVELOPER: "Прототип әзірлеушісі",
            },
        )
        captain = app.create_user(
            email="lead@example.com",
            password="CaptainPass123",
            role=app.ROLE_CAPTAIN,
        )
        created: dict[str, dict] = {}
        for index, role in enumerate(app.MEMBER_ROLES, start=1):
            created[role] = app.create_user(
                email=f"member{index}@example.com",
                password="MemberPass123",
                role=role,
                permissions=[app.DOCUMENT_SECTION],
            )
        for role, user in created.items():
            self.assertEqual(user["role"], role)
            self.assertEqual(app.ROLE_LABELS[role], app.ROLE_LABELS[user["role"]])
        member = created[app.ROLE_DESIGNER]
        self.assertTrue(app.update_user_role(member["id"], app.ROLE_AI_ENGINEER))
        self.assertEqual(
            app.get_user_by_id(member["id"])["role"],
            app.ROLE_AI_ENGINEER,
        )
        self.assertFalse(app.update_user_role(captain["id"], app.ROLE_DESIGNER))
        second_lead = app.create_user(
            email="second-lead@example.com",
            password="CaptainPass123",
            role=app.ROLE_CAPTAIN,
            permissions=[app.DOCUMENT_SECTION],
        )
        self.assertEqual(second_lead["role"], app.ROLE_CAPTAIN)
        self.assertEqual(second_lead["permissions"], list(app.SECTION_OPTIONS))
        self.assertTrue(app.user_can_access(app.ADMIN_SECTION, second_lead))
        self.assertIn(app.ROLE_CAPTAIN, app.ASSIGNABLE_ROLES)

    def test_password_is_hashed_and_authentication_works(self) -> None:
        app.create_user(
            email="captain@example.com",
            password="CaptainPass123",
            role=app.ROLE_CAPTAIN,
        )
        member = app.create_user(
            email="member@example.com",
            password="MemberPass123",
            permissions=[app.DOCUMENT_SECTION, app.TASKS_SECTION],
        )
        with sqlite3.connect(self.db_path) as connection:
            row = connection.execute(
                "SELECT password_hash, password_salt FROM users WHERE id = ?",
                (member["id"],),
            ).fetchone()
        stored_hash, salt = row
        self.assertTrue(stored_hash.startswith("pbkdf2_sha256$"))
        self.assertNotIn("MemberPass123", stored_hash)
        self.assertNotIn("MemberPass123", salt)
        authenticated = app.authenticate_user("member@example.com", "MemberPass123")
        self.assertIsNotNone(authenticated)
        self.assertEqual(authenticated["permissions"], [app.DOCUMENT_SECTION, app.TASKS_SECTION])
        self.assertIsNone(app.authenticate_user("member@example.com", "wrong-password"))
        self.assertIsNone(app.authenticate_user("unknown@example.com", "MemberPass123"))

    def test_member_permissions_can_be_updated_and_enforced(self) -> None:
        captain = app.create_user(
            email="captain@example.com",
            password="CaptainPass123",
            role=app.ROLE_CAPTAIN,
        )
        member = app.create_user(
            email="member@example.com",
            password="MemberPass123",
            permissions=[app.DOCUMENT_SECTION],
        )
        self.assertTrue(
            app.update_user_permissions(member["id"], [app.DRAWING_SECTION])
        )
        updated = app.get_user_by_id(member["id"])
        self.assertEqual(updated["permissions"], [app.DRAWING_SECTION])
        self.assertTrue(app.user_can_access(app.DRAWING_SECTION, updated))
        self.assertFalse(app.user_can_access(app.DOCUMENT_SECTION, updated))
        self.assertFalse(app.user_can_access(app.ADMIN_SECTION, updated))
        self.assertFalse(app.delete_user(captain["id"]))

    def test_duplicate_email_and_invalid_credentials_are_rejected(self) -> None:
        app.create_user(
            email="captain@example.com",
            password="CaptainPass123",
            role=app.ROLE_CAPTAIN,
        )
        with self.assertRaises(ValueError):
            app.create_user(
                email="CAPTAIN@example.com",
                password="AnotherPass123",
                permissions=[app.HOME_SECTION],
            )
        with self.assertRaises(ValueError):
            app.create_user(
                email="bad-email",
                password="AnotherPass123",
                permissions=[app.HOME_SECTION],
            )
        with self.assertRaises(ValueError):
            app.create_user(
                email="short@example.com",
                password="123",
                permissions=[app.HOME_SECTION],
            )
        with self.assertRaises(ValueError):
            app.create_user(
                email="nozones@example.com",
                password="AnotherPass123",
                permissions=[],
            )

    def test_knowledge_documents_persist_and_are_deduplicated(self) -> None:
        document = {
            "id": "upload-test123",
            "title": "Паспорт_команды.md",
            "tags": "паспорт команда",
            "content": "Құрмантай Ұлдана — Прототип әзірлеушісі.",
            "extension": "md",
        }
        self.assertTrue(app.save_knowledge_document(document, created_by=1))
        self.assertFalse(app.save_knowledge_document(document, created_by=1))
        saved = app.list_persisted_knowledge_docs()
        self.assertEqual(len(saved), 1)
        self.assertEqual(saved[0]["title"], "Паспорт_команды.md")
        self.assertFalse(saved[0]["builtin"])
        all_documents = app.load_team_knowledge_docs()
        self.assertEqual(len(all_documents), len(app.starter_knowledge()) + 1)
        self.assertTrue(any(doc["title"] == "Паспорт_команды.md" for doc in all_documents))
        self.assertEqual(app.delete_custom_knowledge_docs(), 1)
        self.assertEqual(app.list_persisted_knowledge_docs(), [])


class AuthAppTests(unittest.TestCase):
    def test_first_launch_bootstraps_captain(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            db_path = Path(directory) / "auth.sqlite3"
            with mock.patch.dict(
                os.environ,
                {app.AUTH_DB_ENV: str(db_path)},
            ):
                at = AppTest.from_file(str(APP_PATH), default_timeout=30).run()
                self.assertFalse([item.message for item in at.exception])
                at.text_input(key="bootstrap_email").input("captain@example.com")
                at.text_input(key="bootstrap_password").input("CaptainPass123")
                at.text_input(key="bootstrap_password_2").input("CaptainPass123")
                next(item for item in at.button if item.label == "Создать").click().run()
                self.assertFalse([item.message for item in at.exception])
                self.assertEqual(at.session_state.active_section, app.HOME_SECTION)
                navigation = [
                    item.label
                    for item in at.sidebar.button
                    if item.label in {*app.SECTION_OPTIONS, app.ADMIN_SECTION}
                ]
                self.assertEqual(navigation, [*app.SECTION_OPTIONS, app.ADMIN_SECTION])


class MemberAccessAppTests(AuthenticatedAppTestCase):
    def test_captain_adds_member_and_member_sees_only_selected_zones(self) -> None:
        at = self.new_app()
        next(
            item for item in at.sidebar.button if item.label == app.ADMIN_SECTION
        ).click().run()
        self.assertFalse([item.message for item in at.exception])
        role_select = next(
            item for item in at.selectbox if item.key == "new_member_role"
        )
        self.assertEqual(len(role_select.options), 4)
        self.assertIn("Жоба жетекшісі", role_select.options)
        at.text_input(key="new_member_email").input("member@example.com")
        at.text_input(key="new_member_password").input("MemberPass123")
        at.checkbox(key="new_member_zone_1").check()
        at.checkbox(key="new_member_zone_3").check()
        next(item for item in at.button if item.label == "Добавить").click().run()
        self.assertFalse([item.message for item in at.exception])

        next(item for item in at.button if item.label == "Выйти").click().run()
        self.login(at, "member@example.com", "MemberPass123")
        self.assertFalse([item.message for item in at.exception])
        self.assertEqual(at.session_state.active_section, app.DOCUMENT_SECTION)
        navigation = [
            item.label
            for item in at.sidebar.button
            if item.label in {*app.SECTION_OPTIONS, app.ADMIN_SECTION}
        ]
        self.assertEqual(navigation, [app.DOCUMENT_SECTION, app.TASKS_SECTION])

        at.session_state.active_section = app.ADMIN_SECTION
        at.run()
        self.assertEqual(at.session_state.active_section, app.DOCUMENT_SECTION)
        self.assertNotIn("Добавить участника", "\n".join(item.value for item in at.markdown))
        self.assertFalse([item.message for item in at.exception])

    def test_member_cannot_access_admin_action_directly(self) -> None:
        captain = app.get_user_by_id(1, self.auth_db_path)
        member = app.create_user(
            email="member@example.com",
            password="MemberPass123",
            permissions=[app.DRAWING_SECTION],
            db_path=self.auth_db_path,
        )
        self.assertFalse(app.user_can_access(app.ADMIN_SECTION, member))
        self.assertTrue(app.user_can_access(app.ADMIN_SECTION, captain))
        self.assertTrue(app.user_can_access(app.DRAWING_SECTION, member))
        self.assertFalse(app.user_can_access(app.DOCUMENT_SECTION, member))

    def test_created_project_lead_gets_team_section(self) -> None:
        at = self.new_app()
        next(
            item for item in at.sidebar.button if item.label == app.ADMIN_SECTION
        ).click().run()
        role_select = next(
            item for item in at.selectbox if item.key == "new_member_role"
        )
        role_select.set_value(app.ROLE_CAPTAIN)
        at.text_input(key="new_member_email").input("lead2@example.com")
        at.text_input(key="new_member_password").input("SecondLead123")
        next(item for item in at.button if item.label == "Добавить").click().run()
        self.assertFalse([item.message for item in at.exception])

        next(item for item in at.button if item.label == "Выйти").click().run()
        self.login(at, "lead2@example.com", "SecondLead123")
        navigation = [
            item.label
            for item in at.sidebar.button
            if item.label in {*app.SECTION_OPTIONS, app.ADMIN_SECTION}
        ]
        self.assertIn(app.ADMIN_SECTION, navigation)
        self.assertEqual(len(navigation), len(app.SECTION_OPTIONS) + 1)

        next(
            item for item in at.sidebar.button if item.label == app.ADMIN_SECTION
        ).click().run()
        self.assertIn(
            "Добавить участника",
            "\n".join(item.value for item in at.markdown),
        )
        self.assertFalse([item.message for item in at.exception])


class KnowledgePersistenceAppTests(AuthenticatedAppTestCase):
    def test_knowledge_note_survives_logout_and_login(self) -> None:
        at = self.new_app()
        next(
            item for item in at.sidebar.button if item.label == app.AI_ASSISTANT_SECTION
        ).click().run()
        next(
            item for item in at.radio if item.key == "knowledge_source_action"
        ).set_value("Заметка").run()
        at.text_input(key="kb_note_title").input("Паспорт команды")
        at.text_area(key="kb_note_text").input(
            "Құрмантай Ұлдана — Прототип әзірлеушісі, отвечает за прототип."
        )
        next(item for item in at.button if item.key == "kb_save_note").click().run()
        self.assertFalse([item.message for item in at.exception])
        self.assertTrue(
            any(
                doc.get("title") == "Паспорт команды"
                for doc in at.session_state.knowledge_docs
            )
        )

        next(item for item in at.button if item.key == "profile_logout_button").click().run()
        self.login(at, CAPTAIN_EMAIL, CAPTAIN_PASSWORD)
        self.assertTrue(
            any(
                doc.get("title") == "Паспорт команды"
                for doc in at.session_state.knowledge_docs
            )
        )


if __name__ == "__main__":
    unittest.main()
