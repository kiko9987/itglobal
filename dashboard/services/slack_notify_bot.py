"""공용 알림 봇 토큰 (2026-12-04, 부장님 결정).

메인봇(SLACK_BOT_TOKEN)은 앱 이름이 '온라인 문의 알림 봇'이라, 계산서·공사 알림 DM 이 그 이름으로 가면 받는 사람이
헷갈린다(12-04 G4123-MJ 알리기 DM). 메인봇은 온라인 문의 전용으로 두고, 직원에게 가는 글만 있는 개인 DM 은
공용 알림 봇(SLACK_NOTIFY_BOT_TOKEN, 앱 설정 docs/slack_notify_manifest.yml)으로 보낸다.

  · 토큰이 아직 없으면(.env 에 줄이 없음) 지금까지처럼 메인봇으로 보낸다 — 설치 전에도 알림이 끊기지 않게.
  · 토큰이 있는데 틀렸으면 메인봇으로 몰래 바꿔 보내지 않는다 — 각 발송처가 실패를 그대로 드러낸다.
  · 버튼이 달린 DM(매입 확인 등)은 옮기지 않는다 — 버튼 신호는 보낸 앱의 요청 주소로 가는데 이 봇은 받지 않는다.
"""

import os


def notify_bot_token() -> str:
    """공용 알림 봇 토큰, 없으면 메인봇 토큰, 둘 다 없으면 ''."""
    return (os.getenv('SLACK_NOTIFY_BOT_TOKEN', '').strip()
            or os.getenv('SLACK_BOT_TOKEN', '').strip())
