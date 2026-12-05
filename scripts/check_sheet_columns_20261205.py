"""공사 현황 열 바꾸기(2026-12-05: 견적 No·계약서·원가 확정) 전후 확인 — 읽기만 한다.

시트는 읽기 전용 권한(spreadsheets.readonly)으로 열고, Redis 는 LLEN·LRANGE·GET 만 쓴다.
create_app 을 부르지 않는다(스케줄러가 두 번 뜨지 않게).

  python scripts/check_sheet_columns_20261205.py           # 전부
  python scripts/check_sheet_columns_20261205.py --queue   # 쓰기 대기열만 (열 넣기 직전 확인용)

보는 것
  ① 쓰기 대기열: 대기·처리 중·실패 건수와 대기 항목 종류 — 열을 넣기 직전엔 대기·처리 중이 0 이어야 한다.
  ② 헤더: 지금 시트가 옛 46열인지, 새 48열인지, 그 중간인지 + AQ~AV 머리글.
  ③ 서버가 기억한 열 지도(Redis 마지막 지도)가 시트 헤더와 같은지 — 다르면 서버가 아직 새 배치를 모름.
  ④ 값 모양: 계약서·원가 확정 칸은 체크(TRUE/FALSE/빈칸)만, 견적 No 에 옛 에어테이블 값(rec…)이 없어야,
     Lead No 는 L-번호, _version 은 숫자. 새 칸에 L-번호·숫자만 있는 칸이 있으면 → 옛 위치로 쓴 흔적(바로 알려 주세요).
  ⑤ 체크박스 서식: 계약서·원가 확정 칸 2행·마지막 행·그 아래 빈 행에 체크박스가 걸려 있는지.
"""
from __future__ import annotations

import json
import os
import re
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(_ROOT))
if not sys.stdout.isatty():   # 파일·파이프로 받을 때 한글이 cp949 로 깨지지 않게
    sys.stdout.reconfigure(encoding='utf-8')

try:
    from dotenv import load_dotenv
    load_dotenv(_ROOT / '.env')
except Exception:
    pass

OLD_TAIL = ['공사 확정', 'Airtable Record ID', 'Lead No', '_version']                 # AQ~AT (46열)
NEW_TAIL = ['공사 확정', '견적 No', '계약서', '원가 확정', 'Lead No', '_version']       # AQ~AV (48열)
MID_TAIL = ['공사 확정', '견적 No', 'Lead No', '_version']                          # 이름만 바꾼 상태


def col_letter(i: int) -> str:
    s, n = '', i + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def sheets_ro():
    from google.oauth2.service_account import Credentials
    from googleapiclient.discovery import build
    cred = os.getenv('GOOGLE_CREDENTIALS_FILE', 'credentials.json').strip()
    if not os.path.isabs(cred):
        cred = str(_ROOT / cred)
    creds = Credentials.from_service_account_file(
        cred, scopes=['https://www.googleapis.com/auth/spreadsheets.readonly'])
    return build('sheets', 'v4', credentials=creds, cache_discovery=False)


def redis_ro():
    import redis
    return redis.Redis(host=os.getenv('REDIS_HOST', 'localhost'), port=int(os.getenv('REDIS_PORT', '6379')),
                       password=os.getenv('REDIS_PASSWORD') or None, db=int(os.getenv('REDIS_DB', '0')),
                       decode_responses=True, socket_timeout=5)


def check_queue(r) -> bool:
    print('① 쓰기 대기열')
    n = {k: r.llen(k) for k in ('sheet_write_queue', 'sheet_write_processing', 'sheet_write_failed')}
    print(f"   대기 {n['sheet_write_queue']} · 처리 중 {n['sheet_write_processing']} · 실패(데드레터) {n['sheet_write_failed']}")
    for key in ('sheet_write_queue', 'sheet_write_processing'):
        for raw in r.lrange(key, 0, 19):
            try:
                op = json.loads(raw)
                p = op.get('payload') or {}
                cols = [c.get('col') for c in (p.get('cells') or [])]
                print(f"   - {key}: {op.get('op_type')} {p.get('project_code') or p.get('tag') or ''} {cols or ''}")
            except Exception:
                print(f'   - {key}: (읽을 수 없는 항목)')
    ok = n['sheet_write_queue'] == 0 and n['sheet_write_processing'] == 0
    print('   → 비었음. 열을 넣어도 됩니다.' if ok else '   → 아직 남아 있음. 1~2분 뒤 다시 확인하세요(열을 넣지 마세요).')
    return ok


def main() -> int:
    only_queue = '--queue' in sys.argv
    sid = os.getenv('GOOGLE_SHEET_ID', '').strip()
    sn = os.getenv('GOOGLE_SHEET_NAME', '').strip() or '공사 현황'
    try:
        r = redis_ro()
        r.ping()
    except Exception as exc:
        print(f'Redis 연결 실패: {exc}')
        r = None
    q_ok = check_queue(r) if r is not None else False
    if only_queue:
        return 0 if q_ok else 1

    svc = sheets_ro()
    hdr = svc.spreadsheets().values().get(spreadsheetId=sid, range=f"'{sn}'!1:1").execute()
    hdr = [str(h or '').strip() for h in (hdr.get('values') or [[]])[0]]
    idx = {h: i for i, h in enumerate(hdr) if h}
    print(f'\n② 헤더: {len(hdr)}열 (마지막 {col_letter(len(hdr) - 1)})')
    qi = idx.get('공사 확정')
    tail = hdr[qi:] if qi is not None else []
    for i, h in enumerate(tail):
        print(f'   {col_letter(qi + i)} {h}')
    layout = {tuple(OLD_TAIL): '옛 46열 배치(바꾸기 전)', tuple(NEW_TAIL): '새 48열 배치(바꾼 뒤)',
              tuple(MID_TAIL): '중간 — AR 이름만 바뀜, 두 열 아직 안 넣음'}.get(tuple(tail), '알 수 없는 배치 — 바로 알려 주세요')
    print(f'   → {layout}')
    dup = sorted({h for h in hdr if h and hdr.count(h) > 1})
    if dup:
        print(f'   ⚠ 같은 머리글이 두 번: {dup} — 서버가 헤더 지도를 쓰지 않습니다(옛 지도로 동작)')

    print('\n③ 서버가 기억한 열 지도(Redis 마지막 지도)')
    if r is not None:
        raw = r.get(f'sheet_header_map:{sid}:{sn}')
        if not raw:
            print('   없음(서버가 아직 한 번도 헤더를 저장하지 않음)')
        else:
            m = json.loads(raw)
            sheet_map = {col_letter(i): h for i, h in enumerate(hdr) if h}
            if m == sheet_map:
                print(f'   시트 헤더와 같음 ({len(m)}열) — 서버가 지금 배치를 알고 있음')
            else:
                diff = sorted(set(m.items()) ^ set(sheet_map.items()))[:8]
                print(f'   시트 헤더와 다름 — 서버는 {len(m)}열로 기억, 시트는 {len(sheet_map)}열. 차이 {diff}')
                print('   (재시작 직후 1분 안이면 정상. 재시작하고 몇 분이 지났는데도 다르면 알려 주세요)')

    print('\n④ 값 모양')
    last = col_letter(len(hdr) - 1)
    rows = svc.spreadsheets().values().get(spreadsheetId=sid, range=f"'{sn}'!A2:{last}",
                                           valueRenderOption='UNFORMATTED_VALUE').execute().get('values', [])
    rows = [rw for rw in rows if rw and str(rw[0]).strip()]
    print(f'   공사 행 {len(rows)}개')

    def cell(rw, name):
        i = idx.get(name)
        return rw[i] if i is not None and i < len(rw) else ''

    def show(name, judge):
        if name not in idx:
            return
        bad = []
        kinds = {}
        for rw in rows:
            v = cell(rw, name)
            k = judge(v)
            kinds[k] = kinds.get(k, 0) + 1
            if k.startswith('⚠') and len(bad) < 8:
                bad.append(f'{str(rw[0]).strip()}={str(v)[:20]!r}')
        print(f'   {col_letter(idx[name])} {name}: ' + ' · '.join(f'{k} {n}' for k, n in sorted(kinds.items())))
        if bad:
            print(f'      예: {", ".join(bad)}')

    def checkbox(v):
        if v is True or v is False or str(v).upper() in ('TRUE', 'FALSE'):
            return '체크 값'
        if str(v).strip() == '':
            return '빈칸'
        if re.match(r'^rec[A-Za-z0-9]{14}$', str(v).strip()):
            return '⚠ 옛 에어테이블 값(rec…)'
        return '⚠ 다른 글자'

    def new_text(v):
        s = str(v).strip()
        if not s:
            return '빈칸'
        if re.match(r'^rec[A-Za-z0-9]{14}$', s):
            return '⚠ 옛 에어테이블 값(rec…) — 비우지 않고 이름을 바꿈'
        if re.match(r'^L-\d+', s):
            return '⚠ 리드 번호 모양(옛 위치로 쓴 흔적?)'
        if re.match(r'^\d+(\.0)?$', s):
            return '⚠ 숫자만(버전이 옛 위치로 쓰인 흔적?)'
        return '글자'

    show('Airtable Record ID', lambda v: '빈칸' if str(v).strip() == '' else (
        '옛 에어테이블 값(rec…)' if str(v).startswith('rec') else '⚠ 다른 글자'))
    def new_checkbox(v):   # 새로 넣은 칸 — 옛 위치로 쓴 리드 번호·버전이 들어오면 잡는다
        s = str(v).strip()
        if re.match(r'^L-\d+', s):
            return '⚠ 리드 번호 모양(옛 위치로 쓴 흔적?)'
        if re.match(r'^\d+(\.0)?$', s):
            return '⚠ 숫자만(버전이 옛 위치로 쓰인 흔적?)'
        return checkbox(v)

    show('견적 No', new_text)
    show('계약서', new_checkbox)
    show('원가 확정', new_checkbox)
    show('Lead No', lambda v: '빈칸' if str(v).strip() in ('', '-') else (
        'L-번호' if re.match(r'^L-\d+', str(v).strip()) else '⚠ 다른 글자'))
    show('_version', lambda v: '숫자' if re.match(r'^\d+(\.0)?$', str(v).strip()) else (
        '빈칸' if str(v).strip() == '' else '⚠ 숫자 아님'))

    print('\n⑤ 체크박스 서식')
    targets = [h for h in ('계약서', '원가 확정') if h in idx]
    if not targets:
        print('   (아직 새 칸 없음)')
    n_last = len(rows) + 1
    for h in targets:
        L = col_letter(idx[h])
        got = svc.spreadsheets().get(
            spreadsheetId=sid, ranges=[f"'{sn}'!{L}2", f"'{sn}'!{L}{n_last}", f"'{sn}'!{L}{n_last + 1}"],
            fields='sheets(data(rowData(values(dataValidation(condition(type))))))').execute()
        kinds = []
        for d in got['sheets'][0].get('data', []):
            try:
                kinds.append(d['rowData'][0]['values'][0]['dataValidation']['condition']['type'])
            except (KeyError, IndexError):
                kinds.append('없음')
        ok = all(k == 'BOOLEAN' for k in kinds)
        print(f'   {L} {h}: 2행 {kinds[0]} · {n_last}행 {kinds[1]} · {n_last + 1}행(다음 새 공사) {kinds[2]}'
              f' → {"체크박스 맞음" if ok else "⚠ 체크박스가 아닌 칸 있음(열 전체에 체크박스를 다시 걸어 주세요)"}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
