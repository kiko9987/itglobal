"""슬랙 대기 수신기 — 본 서버(ITGFlask, 포트 5000)가 재시작으로 꺼져 있는 동안 누른 슬랙 버튼을 받아 둔다(11-30 부장님).

왜: 재시작(30~60초) 사이에 대표님이 [승인]을 누르면 Caddy 가 넘길 곳이 없어 실패하고, 슬랙은 버튼 알림을 다시
  보내 주지 않는다. 누른 분은 눌렀다고 여기고 카드를 다시 보지 않는다.

어떻게:
  - Caddy 의 /slack/* 은 localhost:5000 을 먼저, 연결이 안 되면 이 수신기(127.0.0.1:5009)로 보낸다.
  - 슬랙 서명(봇 9개 중 하나, 5분 이내)이 맞는 '버튼 누름(block_actions)'만 instance/slack_standby/inbox 에
    파일로 적고 200 을 돌려준다(누른 사람 화면에 경고가 뜨지 않음).
  - 그 밖의 요청(이벤트·창 제출·슬래시 명령·목록 불러오기)은 지금처럼 503 — 이벤트는 슬랙이 다시 보내 주고,
    창은 그대로 열려 있어 다시 누르면 된다.
  - 본 서버가 켜지면 dashboard/services/slack_standby_replay.py 가 15초마다 inbox 를 읽어 이어서 처리한다.

표준 라이브러리 + python-dotenv 만 쓴다(본 서버와 따로 떠 있어야 하므로 dashboard 를 import 하지 않는다).
실행: .venv\\Scripts\\python.exe tools\\slack_standby.py   (nssm 서비스 ITGSlackStandby)
"""
import hashlib
import hmac
import json
import os
import sys
import time
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs

ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / 'instance' / 'slack_standby' / 'inbox'
HOST, PORT = '127.0.0.1', int(os.getenv('SLACK_STANDBY_PORT', '5009'))
MAX_BODY = 1024 * 1024
SECRET_KEYS = ('SLACK_SIGNING_SECRET', 'SLACK_PROJECT_SIGNING_SECRET', 'SLACK_VISIT_SIGNING_SECRET',
               'SLACK_AS_SIGNING_SECRET', 'SLACK_INVOICE_SIGNING_SECRET', 'SLACK_PAYMENT_SIGNING_SECRET',
               'SLACK_DOCVIEW_SIGNING_SECRET', 'SLACK_EAPPROVAL_SIGNING_SECRET', 'SLACK_LEAVE_SIGNING_SECRET')


def load_secrets() -> list:
    try:
        from dotenv import dotenv_values
        env = dotenv_values(ROOT / '.env')
    except Exception:
        env = {}
    out = []
    for k in SECRET_KEYS:
        v = (env.get(k) or os.getenv(k) or '').strip()
        if v:
            out.append(v)
    return out


def signature_ok(secrets, body: bytes, ts: str, sig: str, now: float = None) -> bool:
    """슬랙 서명 v0 — Bolt·slack_sdk 와 같은 계산. 5분이 지난 요청은 거절(재사용 막기)."""
    try:
        if abs((now or time.time()) - int(ts)) > 300:
            return False
    except (TypeError, ValueError):
        return False
    base = b'v0:' + ts.encode() + b':' + body
    for s in secrets:
        mine = 'v0=' + hmac.new(s.encode(), base, hashlib.sha256).hexdigest()
        if hmac.compare_digest(mine, sig or ''):
            return True
    return False


def block_actions_payload(body: bytes):
    """메시지(카드·DM) 안 버튼 누름이면 payload(dict), 아니면 None.
    창(모달)·앱 홈 안의 누름은 받지 않는다 — 나중에 알려 줄 곳(response_url)이 없고, 503 이면 슬랙이 그 자리에
    경고를 띄워 다시 누르게 된다."""
    try:
        form = parse_qs(body.decode('utf-8'))
        p = json.loads((form.get('payload') or [''])[0] or '{}')
    except Exception:
        return None
    if not (isinstance(p, dict) and p.get('type') == 'block_actions'):
        return None
    if (p.get('container') or {}).get('type') != 'message' or not p.get('response_url'):
        return None
    return p


def save(path: str, body: bytes, inbox: Path = None) -> Path:
    inbox = inbox or INBOX
    inbox.mkdir(parents=True, exist_ok=True)
    name = f'{int(time.time() * 1000)}-{uuid.uuid4().hex[:8]}'
    tmp = inbox / (name + '.tmp')
    tmp.write_text(json.dumps({'path': path, 'received_at': time.time(), 'body': body.decode('utf-8')},
                              ensure_ascii=False), encoding='utf-8')
    final = inbox / (name + '.json')
    os.replace(tmp, final)          # 읽는 쪽이 반쯤 적힌 파일을 보지 않게
    return final


def log(msg: str) -> None:
    sys.stdout.write(time.strftime('%Y-%m-%d %H:%M:%S ') + msg + '\n')
    sys.stdout.flush()


class Handler(BaseHTTPRequestHandler):
    secrets: list = []
    server_version = 'standby'

    def log_message(self, *a):      # 기본 접근 로그는 끔 — 받은 것만 아래에서 한 줄
        pass

    def _reply(self, code: int, text: str = '') -> None:
        data = text.encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'text/plain; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        self._reply(200 if self.path == '/standby-health' else 404, 'ok' if self.path == '/standby-health' else '')

    def do_POST(self):
        if not self.path.startswith('/slack/'):
            return self._reply(404)
        n = int(self.headers.get('Content-Length') or 0)
        if n <= 0 or n > MAX_BODY:
            return self._reply(413 if n > MAX_BODY else 400)
        body = self.rfile.read(n)
        if not signature_ok(self.secrets, body, self.headers.get('X-Slack-Request-Timestamp', ''),
                            self.headers.get('X-Slack-Signature', '')):
            return self._reply(401)
        p = block_actions_payload(body)
        if not p:
            return self._reply(503, 'restarting')   # 이벤트는 슬랙이 다시 보내 준다
        try:
            f = save(self.path, body)
        except Exception as exc:
            log(f'저장 실패: {exc}')
            return self._reply(503, 'restarting')
        acts = ','.join(a.get('action_id', '') for a in p.get('actions') or [])
        log(f'받아 둠 {f.name} {self.path} user={(p.get("user") or {}).get("id", "")} actions={acts}')
        self._reply(200)


def main():
    Handler.secrets = load_secrets()
    if not Handler.secrets:
        log('서명 비밀값이 하나도 없어요 — .env 확인')
        sys.exit(1)
    INBOX.mkdir(parents=True, exist_ok=True)
    log(f'슬랙 대기 수신기 시작 {HOST}:{PORT} (비밀값 {len(Handler.secrets)}개) → {INBOX}')
    ThreadingHTTPServer((HOST, PORT), Handler).serve_forever()


if __name__ == '__main__':
    main()
