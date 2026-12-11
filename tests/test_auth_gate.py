"""공기산정 화면 비밀번호 잠금(auth_gate, 화면 이름 SCHEDULE) — 샘플 불필요.

비밀번호는 .env에 쓰지 않고 환경변수 SCHEDULE_PASSWORD_HASH에 시험용 해시를 넣어 확인한다.
"""
import os
import unittest

from _support import REPO  # noqa: F401  (sys.path에 저장소 추가)

import auth_gate

KEY = "SCHEDULE_PASSWORD_HASH"
LOCKED = "비밀번호가 설정되지 않아 잠겨 있습니다"


def _app():
    from streamlit.testing.v1 import AppTest
    os.environ["GONGGI_APP"] = str(REPO / "app.py")
    os.environ["GONGGI_SAMPLE"] = ""
    at = AppTest.from_file(str(REPO / "tests" / "app_wrapper.py"), default_timeout=600)
    at.run()
    return at


def _errors(at):
    return " ".join(e.value for e in at.error)


class AuthGateTest(unittest.TestCase):
    def setUp(self):
        self._saved = os.environ.pop(KEY, None)

    def tearDown(self):
        os.environ.pop(KEY, None)
        if self._saved is not None:
            os.environ[KEY] = self._saved

    def test_locked_without_password(self):
        if (REPO / ".env").exists() and KEY in (REPO / ".env").read_text(encoding="utf-8"):
            self.skipTest(".env에 비밀번호가 설정돼 있음")
        at = _app()
        self.assertIn(LOCKED, _errors(at))
        self.assertEqual(len(at.tabs), 0)          # 앱 화면은 그리지 않는다

    def test_login_wrong_and_logout(self):
        os.environ[KEY] = auth_gate.hash_password("시험용비번")
        at = _app()
        self.assertEqual(len(at.tabs), 0)
        # 틀린 비밀번호
        at.text_input[0].input("틀린비번")
        at.button[0].click().run()
        self.assertIn("비밀번호가 틀렸습니다", _errors(at))
        self.assertEqual(len(at.tabs), 0)
        # 맞는 비밀번호 → 앱 화면
        at.text_input[0].input("시험용비번")
        at.button[0].click().run()
        self.assertGreater(len(at.tabs), 0)
        self.assertTrue(at.session_state["_auth_ok_SCHEDULE"])
        # 로그아웃 → 다시 입력 화면
        [b for b in at.sidebar.button if b.label == "🔒 로그아웃"][0].click().run()
        self.assertEqual(len(at.tabs), 0)
        self.assertEqual(len(at.text_input), 1)


if __name__ == "__main__":
    unittest.main()
