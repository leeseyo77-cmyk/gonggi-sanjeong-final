"""건화 툴박스 [열기]로 들어온 사람은 비밀번호 없이 통과 — auth_gate 앞에서 부른다.

    enter_from_toolbox("SCHEDULE")      # 통과하면 auth_gate와 같은 로그인 상태를 만든다
    require_password("SCHEDULE", ...)   # 통과 못 했으면 비밀번호 화면

동작
  1) 주소의 ?k=<접속키>가 SCHEDULE_ACCESS_KEY(환경변수 → Streamlit Secrets → .env)와 같으면 로그인.
     k는 맞든 틀리든 주소에서 바로 지운다.
  2) 대신 접속키로 서명한 기한 있는 통행증 ?t=를 주소에 둔다. 새로 고치거나 연결이 끊겨도
     비밀번호를 모르는 직원이 작업(?w=)을 이어 갈 수 있게 하기 위해서다(자동 저장과 같은 7일).
     통행증으로는 접속키를 알아낼 수 없고, 접속키를 바꾸면 모두 무효가 된다.
  3) 로그아웃하면 통행증도 지운다.
접속키가 설정되지 않았으면 아무것도 통과시키지 않는다(비밀번호만 사용).

접속키 만들기: python toolbox_entry.py SCHEDULE   (.env에 저장. 화면에는 표시하지 않는다)
"""
from __future__ import annotations

import hashlib
import hmac
import os
import secrets
import sys
import time
from pathlib import Path

TICKET_DAYS = 7          # session_store.AUTOSAVE_DAYS와 같게
MIN_KEY_LEN = 20         # 짧은 값·빈 값으로 열리는 일이 없게


def _env_name(name: str) -> str:
    return f"{name.upper()}_ACCESS_KEY"


def access_key(name: str) -> str | None:
    env = _env_name(name)
    val = os.environ.get(env)
    if not val:
        try:
            import streamlit as st
            val = str(st.secrets[env]) if env in st.secrets else None
        except Exception:
            val = None
    if not val:
        p = Path(__file__).resolve().parent / ".env"
        if p.exists():
            for line in p.read_text(encoding="utf-8").splitlines():
                if line.strip().startswith(env + "="):
                    val = line.split("=", 1)[1].strip().strip('"').strip("'")
    val = (val or "").strip()
    return val if len(val) >= MIN_KEY_LEN else None


def _same(a: str, b: str) -> bool:
    return hmac.compare_digest(a.encode("utf-8"), b.encode("utf-8"))


def _sign(name: str, key: str, until: int) -> str:
    return hmac.new(key.encode("utf-8"), f"{name.upper()}|{until}".encode(), hashlib.sha256).hexdigest()


def make_ticket(name: str, key: str, now: float | None = None) -> str:
    until = int((time.time() if now is None else now) + TICKET_DAYS * 86400)
    return f"{until}.{_sign(name, key, until)}"


def ticket_ok(name: str, key: str, ticket: str, now: float | None = None) -> bool:
    until, _, sig = str(ticket or "").partition(".")
    if not (until.isascii() and until.isdigit() and len(until) <= 12):
        return False
    return (time.time() if now is None else now) < int(until) and _same(sig, _sign(name, key, int(until)))


def enter_from_toolbox(name: str) -> None:
    import streamlit as st
    from auth_gate import SESSION_HOURS

    ok_key, was_key = f"_auth_ok_{name.upper()}", f"_auth_was_{name.upper()}"
    qp, ss = st.query_params, st.session_state
    key = access_key(name)

    k = qp.get("k")
    if k is not None:
        del qp["k"]
        if key and _same(k, key):
            ss[ok_key] = time.time()

    ticket = qp.get("t")
    valid = bool(key and ticket and ticket_ok(name, key, ticket))
    # 로그인했던 세션인데 로그인 표시가 없으면 로그아웃을 누른 것 → 통행증으로 다시 들이지 않는다
    logged_out = bool(ss.get(was_key)) and ok_key not in ss
    fresh = bool(ss.get(ok_key)) and time.time() - ss[ok_key] < SESSION_HOURS * 3600
    if not fresh and valid and not logged_out:
        ss[ok_key] = time.time()
        fresh = True

    if fresh:
        ss[was_key] = True
        if key and not valid:
            qp["t"] = make_ticket(name, key)
    else:
        ss.pop(was_key, None)
        if ticket is not None:
            del qp["t"]


def _make_key(name: str, env_file: Path) -> None:
    env = _env_name(name)
    lines = env_file.read_text(encoding="utf-8").splitlines() if env_file.exists() else []
    lines = [ln for ln in lines if not ln.strip().startswith(env + "=")]
    env_file.write_text("\n".join(lines + [f"{env}={secrets.token_urlsafe(32)}"]) + "\n", encoding="utf-8")
    print(f"저장했습니다: {env_file} 의 {env}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("사용법: python toolbox_entry.py SCHEDULE")
    _make_key(sys.argv[1], Path(__file__).resolve().parent / ".env")
