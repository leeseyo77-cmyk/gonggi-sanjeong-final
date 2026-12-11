"""Streamlit 화면 비밀번호 잠금 (다른 Streamlit 앱에도 이 파일만 복사해서 사용 가능)

사용법 (화면 코드 맨 위, st.set_page_config 바로 다음):
    from auth_gate import require_password
    require_password("GEOCODE")          # 비밀번호가 맞을 때만 아래 코드가 실행됨

비밀번호 설정:
    python auth_gate.py GEOCODE          # 비밀번호를 두 번 입력 → .env 에 해시만 저장
  - .env 에는 비밀번호 원문이 아니라 PBKDF2 해시(GEOCODE_PASSWORD_HASH=...)만 남습니다.
  - 환경변수나 .streamlit/secrets.toml 의 같은 이름 값도 읽습니다.
  - 설정이 없으면 화면을 열지 않습니다(잠금 상태로 안내만 표시).
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import os
import secrets
import sys
import threading
import time
from pathlib import Path

ITERATIONS = 310_000
MAX_FAILS = 5          # 이 횟수만큼 틀리면
LOCK_SECONDS = 300     # 이 시간(초) 동안 해당 접속 주소의 입력을 막음
SESSION_HOURS = 12     # 로그인 유지 시간


def hash_password(pw: str) -> str:
    salt = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), salt, ITERATIONS)
    return f"pbkdf2_sha256${ITERATIONS}${base64.b64encode(salt).decode()}${base64.b64encode(dk).decode()}"


def verify_password(pw: str, stored: str) -> bool:
    try:
        algo, it, salt_b64, dk_b64 = stored.strip().split("$")
        if algo != "pbkdf2_sha256":
            return False
        dk = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), base64.b64decode(salt_b64), int(it))
        return hmac.compare_digest(dk, base64.b64decode(dk_b64))
    except Exception:
        return False


def _stored_hash(name: str) -> str | None:
    key = f"{name.upper()}_PASSWORD_HASH"
    if os.environ.get(key):
        return os.environ[key]
    try:
        import streamlit as st
        if key in st.secrets:
            return str(st.secrets[key])
    except Exception:
        pass
    for p in (Path(__file__).resolve().parent / ".env", Path.cwd() / ".env"):
        if p.exists():
            for line in p.read_text(encoding="utf-8").splitlines():
                if line.strip().startswith(key + "="):
                    v = line.split("=", 1)[1].strip().strip('"').strip("'")
                    if v:
                        return v
    return None


# ---------------------------------------------------------------- 무차별 대입 방지 (서버 전체에서 공유)
def _store() -> dict:
    """실패 기록: Streamlit 서버 프로세스 전체에서 공유(화면 새로고침·다른 접속에도 유지)."""
    try:
        import streamlit as st

        @st.cache_resource(show_spinner=False)
        def _shared():
            return {"lock": threading.Lock(), "fails": {}}
        return _shared()
    except Exception:
        return _FALLBACK


_FALLBACK = {"lock": threading.Lock(), "fails": {}}


def _client_id() -> str:
    try:
        import streamlit as st
        return st.context.ip_address or "unknown"
    except Exception:
        return "unknown"


def _locked_for(cid: str) -> float:
    now = time.time()
    d = _store()
    with d["lock"]:
        recent = [t for t in d["fails"].get(cid, []) if now - t < LOCK_SECONDS]
        d["fails"][cid] = recent
        if len(recent) >= MAX_FAILS:
            return LOCK_SECONDS - (now - recent[-MAX_FAILS])
    return 0.0


def _record_fail(cid: str) -> int:
    d = _store()
    with d["lock"]:
        d["fails"].setdefault(cid, []).append(time.time())
        return len(d["fails"][cid])


def _clear_fails(cid: str):
    d = _store()
    with d["lock"]:
        d["fails"].pop(cid, None)


# ---------------------------------------------------------------- 화면
def require_password(name: str, title: str = "비밀번호를 입력하세요") -> None:
    """비밀번호가 확인되지 않았으면 입력 화면을 보여주고 st.stop()."""
    import streamlit as st

    skey = f"_auth_ok_{name.upper()}"
    ok_at = st.session_state.get(skey)
    if ok_at and time.time() - ok_at < SESSION_HOURS * 3600:
        with st.sidebar:
            if st.button("🔒 로그아웃", key=f"_logout_{name}"):
                st.session_state.pop(skey, None)
                st.rerun()
        return

    stored = _stored_hash(name)
    if not stored:
        st.error(f"이 화면은 비밀번호가 설정되지 않아 잠겨 있습니다. 관리자가 서버에서 "
                 f"`python auth_gate.py {name.upper()}` 로 비밀번호를 설정해야 합니다.")
        st.stop()

    cid = _client_id()
    with st.form(f"_auth_form_{name}"):
        st.subheader("🔒 " + title)
        pw = st.text_input("비밀번호", type="password")
        submitted = st.form_submit_button("들어가기", type="primary")
    remain = _locked_for(cid)
    if remain > 0:
        st.error(f"비밀번호를 {MAX_FAILS}번 틀려서 {int(remain // 60) + 1}분 동안 입력할 수 없습니다.")
        st.stop()
    if submitted:
        if verify_password(pw, stored):
            _clear_fails(cid)
            st.session_state[skey] = time.time()
            st.rerun()
        n = _record_fail(cid)
        time.sleep(1)  # 연속 대입 지연
        left = MAX_FAILS - n
        st.error("비밀번호가 틀렸습니다." + (f" (남은 시도 {left}번)" if left > 0 else ""))
    st.stop()


# ---------------------------------------------------------------- 명령줄: 비밀번호 설정
def _set_password(name: str, env_file: Path):
    import getpass
    pw = getpass.getpass(f"[{name}] 새 비밀번호: ")
    if len(pw) < 8:
        sys.exit("8자 이상으로 정해 주세요.")
    if getpass.getpass("한 번 더 입력: ") != pw:
        sys.exit("두 번 입력한 비밀번호가 다릅니다.")
    key = f"{name.upper()}_PASSWORD_HASH"
    line = f"{key}={hash_password(pw)}"
    lines = env_file.read_text(encoding="utf-8").splitlines() if env_file.exists() else []
    lines = [l for l in lines if not l.strip().startswith(key + "=")] + [line]
    env_file.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"저장했습니다: {env_file} 의 {key} (비밀번호 원문은 저장하지 않습니다). 화면을 새로고침하면 적용됩니다.")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("사용법: python auth_gate.py <화면이름>   예) python auth_gate.py GEOCODE")
    _set_password(sys.argv[1], Path(__file__).resolve().parent / ".env")
