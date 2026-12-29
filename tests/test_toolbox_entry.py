"""툴박스 접속키(?k=)·통행증(?t=) 입장 — 샘플 불필요. 키는 환경변수로만 넣는다."""
import os
import time
import unittest

from _support import REPO

import toolbox_entry as te

ENV, PW_ENV = "SCHEDULE_ACCESS_KEY", "SCHEDULE_PASSWORD_HASH"
KEY = "test-access-key-" + "x" * 20


def _app(**query):
    from streamlit.testing.v1 import AppTest
    os.environ["GONGGI_APP"] = str(REPO / "app.py")
    os.environ["GONGGI_SAMPLE"] = ""
    at = AppTest.from_file(str(REPO / "tests" / "app_wrapper.py"), default_timeout=600)
    for k, v in query.items():
        at.query_params[k] = v
    return at.run()


def _q(at, k):
    v = at.query_params.get(k)
    return v[0] if isinstance(v, list) else v


def _click(at, label):
    return [b for b in at.sidebar.button if b.label == label][0].click().run()


class TicketTest(unittest.TestCase):
    def test_ticket(self):
        t = te.make_ticket("SCHEDULE", KEY, now=1000)
        self.assertTrue(te.ticket_ok("SCHEDULE", KEY, t, now=1001))
        self.assertFalse(te.ticket_ok("SCHEDULE", KEY, t, now=1000 + te.TICKET_DAYS * 86400))
        self.assertFalse(te.ticket_ok("SCHEDULE", KEY + "2", t, now=1001))      # 키를 바꾸면 무효
        self.assertFalse(te.ticket_ok("OTHER", KEY, t, now=1001))
        until, sig = t.split(".")
        self.assertFalse(te.ticket_ok("SCHEDULE", KEY, f"{int(until) + 999}.{sig}", now=1001))
        for bad in ("", ".", "abc", "1.", "²." + sig, until + ".한글"):
            self.assertFalse(te.ticket_ok("SCHEDULE", KEY, bad, now=1001))


class EntryTest(unittest.TestCase):
    def setUp(self):
        self._saved = {k: os.environ.pop(k, None) for k in (ENV, PW_ENV)}
        import auth_gate
        os.environ[PW_ENV] = auth_gate.hash_password("시험용비번")
        os.environ[ENV] = KEY

    def tearDown(self):
        for k, v in self._saved.items():
            os.environ.pop(k, None)
            if v is not None:
                os.environ[k] = v

    def test_key_opens_then_refresh_and_logout(self):
        at = _app(k=KEY)
        self.assertEqual([e.value for e in at.exception], [])
        self.assertGreater(len(at.tabs), 0)
        self.assertIsNone(_q(at, "k"))                       # 접속키는 주소에서 지운다
        ticket, work = _q(at, "t"), _q(at, "w")
        self.assertTrue(ticket and work)
        self.assertNotIn(KEY, ticket)
        # 새로 고침 = 새 세션 + 같은 주소
        again = _app(t=ticket, w=work)
        self.assertGreater(len(again.tabs), 0)
        # 로그아웃하면 통행증이 있어도 다시 들어가지 않는다
        out = _click(again, "🔒 로그아웃")
        self.assertEqual(len(out.tabs), 0)
        self.assertIsNone(_q(out, "t"))
        self.assertEqual(len(out.run().tabs), 0)

    def test_wrong_key_or_ticket_is_locked(self):
        expired = te.make_ticket("SCHEDULE", KEY, now=time.time() - 8 * 86400)
        for q in ({"k": "wrong"}, {"k": ""}, {"k": "한글"}, {"t": expired}, {"t": "9999999999.00"}):
            at = _app(**q)
            self.assertEqual([e.value for e in at.exception], [], q)
            self.assertEqual(len(at.tabs), 0, q)
            self.assertIsNone(_q(at, "k"))
            self.assertIsNone(_q(at, "t"))

    @unittest.skipIf((REPO / ".env").exists(), ".env에 접속키가 있을 수 있음")
    def test_no_key_configured_never_opens(self):
        os.environ.pop(ENV)
        for k in ("", "None", KEY):
            self.assertEqual(len(_app(k=k).tabs), 0)

    def test_long_session_and_new_work_stay_logged_in(self):
        at = _app(k=KEY)
        work = _q(at, "w")
        at.session_state["_auth_ok_SCHEDULE"] = time.time() - 13 * 3600   # 12시간 넘게 켜 둔 화면
        at.run()
        self.assertGreater(len(at.tabs), 0)
        _click(at, "🆕 새 작업 시작")
        self.assertGreater(len(at.tabs), 0)
        self.assertNotEqual(_q(at, "w"), work)


if __name__ == "__main__":
    unittest.main()
