"""견적 단가 다시 잡기 1단계(12-03) — 옛 '판' 표(est_price_book·est_price_item) → 모델별 단가 이력 표로 옮기기.

구조안 docs/designs/gw-estimate-redesign-2026-12-03.md 2장. 규칙은 dashboard/services/est_products.py migrate_books.
create_app() 을 부르지 않는다(스케줄러 이중 기동 방지).

하는 일
  - 옛 판 줄 → 제품(est_product, 브랜드·모델·variant 키로 합침) + 이력(est_product_price).
  - 판 하나 → 받은 자료(est_price_source) 한 줄(kind '옮김', 받은 날 = 기준 달 1일).
  - --photos-csv(엘림 견적 사진에서 옮긴 값)를 주면 멀티 판은 사진 한 장 = 받은 자료 한 줄로 넣는다.
  - --confirm-rates: 판매 기준가 '후보' 중 금액 있는 줄을 '확정'으로.
  - 옛 판 표는 지우지 않는다. 새 표에 제품이 생기면 옛 판은 읽기 전용이 된다(estimates.books_frozen).

다시 돌려도 결과가 같다: 받은 자료마다 source_key, 제품은 (브랜드, 모델, variant)로 합친다.
기본은 미리 보기 — DB 를 메모리로 복사해 그 안에서 두 번 돌려 보고(다시 돌려도 같은지까지) 보고만 한다.
--apply 는 쓰기 전에 대상 DB 를 같은 폴더에 백업(sqlite backup API)한다.
운영 users.db(instance/users.db)에 쓰려면 --prod-ok 도 줘야 한다(부장님 확인 뒤에만).

예) .venv/Scripts/python.exe scripts/est_price_migrate.py --db 사본.db
    .venv/Scripts/python.exe scripts/est_price_migrate.py --db 사본.db --apply
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import sqlite3
import sys
from datetime import datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from dashboard.services import est_products as ep  # noqa: E402
from dashboard.services import estimates as est  # noqa: E402

ACTOR = '옮기기 스크립트(12-03)'
PROD_DB = os.path.normcase(os.path.abspath(os.path.join(ROOT, 'instance', 'users.db')))
DEFAULT_CSV = os.path.join(ROOT, 'docs', 'handoff', '견적사진_엘림_20261203', '옮긴값.csv')


def read_csv(path: str) -> list:
    with open(path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.DictReader(f))
    need = {'사진', '견적일', '모델', '수량', '단가'}
    if rows and not need <= set(rows[0]):
        sys.exit(f'사진 값 CSV 머리 칸이 달라요(필요: {sorted(need)}): {path}')
    return rows


def counts(conn) -> dict:
    def n(t):
        try:
            return conn.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]
        except sqlite3.OperationalError:
            return None
    return {t: n(t) for t in ('est_price_book', 'est_price_item', 'est_product', 'est_price_source', 'est_product_price',
                              'estimate', 'estimate_line')}


def print_report(rep: dict) -> None:
    print('\n[판별]')
    for b in rep['books']:
        how = '사진 단위로' if b['by_photo'] else f'이력 {b["prices"]}줄'
        print(f'  {b["book_id"]}번 {b["title"]} ({b["brand"]}·{b["vendor"]}·{b["status"]}): 줄 {b["items"]}'
              f'(쓰는 줄 {b["active"]}) → 제품 {b["products"]} · {how}')
    ph = rep.get('photos')
    if ph:
        print(f'\n[사진] {ph["photos"]}장(받은 자료 {ph["sources"]}건, 한 장에 안이 둘이면 안마다) · CSV {ph["csv_rows"]}줄 → '
              f'이력 {ph["lines"]}줄 · ' + ' · '.join(f'{ep.TIERS[t]} {c}' for t, c in ph['tiers'].items()))
        if ph['same_quote_skipped']:
            print('  같은 견적을 두 번 찍어 넣지 않은 사진:', ', '.join(ph['same_quote_skipped']))
        print(f'  합계 밖 대안 줄 {ph["outside_total"]}개 — 받은 값으로 넣고 메모에 표시')
        if ph['unmatched']:
            print(f'  못 맞춘 줄 {len(ph["unmatched"])}:', ', '.join(ph['unmatched'][:20]))
        if ph.get('models_only_in_book'):
            print(f'  사진에 없어 판 값으로 넣은 멀티 모델 {len(ph["models_only_in_book"])}:',
                  ', '.join(ph['models_only_in_book']))
    c = rep['check']
    print(f'\n[합계] 새 제품 {rep["products_new"]} · 새 이력 {rep["prices_new"]} · 이미 있어 건너뛴 자료 {rep["skipped_sources"]}'
          f' · 판매 기준가 확정 {rep["rates_confirmed"]}')
    print(f'[대조] 옛 쓰는 줄 {c["old_active_items"]} → 제품 {c["products_for_active"]}(전체 {c["products_total"]}, '
          f'쓰는 것 {c["products_active"]}) · 이력 {c["prices_total"]}')
    print(f'  견적 기본값이 옛 판매가와 다른 제품 {len(c["diff"])} · 단가 없는 제품 {len(c["no_price"])}')
    for d in c['diff'][:30]:
        print(f'   - {d["model"]}(판 {d["book_id"]}): 옛 {d["old"]:,} → 새 {d["new"]:,} '
              f'[{ep.TIERS[d["new_tier"]]}, {d["received_on"]}{", " + d["fallback"] if d["fallback"] else ""}]')
    if c['no_price']:
        print('   단가 없음:', ', '.join(c['no_price'][:30]))
    if rep['warnings']:
        print(f'\n[경고 {len(rep["warnings"])}]')
        for w in rep['warnings']:
            print(' -', w)


def _signature(conn) -> list:
    """다시 돌려도 같은지 보는 값 — 표별 줄 수와 이력 내용(시각 칸 뺌)."""
    rows = conn.execute('SELECT p.brand, p.model, p.variant, x.price, x.vat, x.tier, x.received_on, x.status, s.source_key '
                        'FROM est_product_price x JOIN est_product p ON p.id=x.product_id '
                        'JOIN est_price_source s ON s.id=x.source_id ORDER BY 1,2,3,9,4,6').fetchall()
    return [counts(conn), rows]


def run(conn, photo_rows, photo_dir, confirm_rates) -> dict:
    return ep.migrate_books(conn, ACTOR, photo_rows=photo_rows, photo_dir=photo_dir, confirm_rates=confirm_rates)


def main(argv=None):
    ap = argparse.ArgumentParser(description='견적 단가 옛 판 → 모델별 이력 옮기기 — 기본은 미리 보기')
    ap.add_argument('--db', required=True, help='대상 users.db 경로(미리 보기에선 읽기만)')
    ap.add_argument('--photos-csv', default=None,
                    help=f'엘림 견적 사진에서 옮긴 값 CSV(없으면 {DEFAULT_CSV} 가 있으면 그것). 빼려면 --no-photos')
    ap.add_argument('--no-photos', action='store_true', help='사진 값을 쓰지 않고 멀티 판도 판 줄로 옮김')
    ap.add_argument('--photo-dir', default='docs/handoff/견적사진_엘림_20261203', help='사진 파일 자리(이력에 적는 참조)')
    ap.add_argument('--confirm-rates', action='store_true', help="판매 기준가 '후보'를 '확정'으로")
    ap.add_argument('--apply', action='store_true', help='실제로 옮기기(옮기기 전 같은 폴더에 백업)')
    ap.add_argument('--prod-ok', action='store_true', help='운영 instance/users.db 에 쓰기 허락(부장님 확인 뒤에만)')
    ap.add_argument('--json', help='보고를 JSON 으로도 저장할 경로')
    a = ap.parse_args(argv)

    if not os.path.exists(a.db):
        sys.exit(f'DB 가 없어요: {a.db}')
    csv_path = None if a.no_photos else (a.photos_csv or (DEFAULT_CSV if os.path.exists(DEFAULT_CSV) else None))
    photo_rows = read_csv(csv_path) if csv_path else None
    print('사진 값:', f'{csv_path} ({len(photo_rows)}줄)' if photo_rows else '쓰지 않음')

    # 미리 보기 — 메모리 사본에서 두 번 돌려 본다(원본은 읽기만)
    ro = sqlite3.connect(f'file:{os.path.abspath(a.db)}?mode=ro', uri=True)
    mem = sqlite3.connect(':memory:')
    ro.backup(mem)
    ro.close()
    before = counts(mem)
    print('대상 DB 지금:', before)
    if not before['est_price_item']:
        sys.exit('옛 판 줄이 없어요 — 옮길 것이 없습니다.')
    rep = run(mem, photo_rows, a.photo_dir, a.confirm_rates)
    sig1 = _signature(mem)
    rep2 = run(mem, photo_rows, a.photo_dir, a.confirm_rates)
    sig2 = _signature(mem)
    mem.close()
    print_report(rep)
    same = sig1 == sig2 and rep2['products_new'] == 0 and rep2['prices_new'] == 0
    print(f'\n[다시 돌리기] 두 번째: 새 제품 {rep2["products_new"]} · 새 이력 {rep2["prices_new"]} → '
          f'{"같은 결과" if same else "결과가 달라짐 — 멈춤"}')
    if a.json:
        with open(a.json, 'w', encoding='utf-8') as f:
            json.dump(rep, f, ensure_ascii=False, indent=1)
    if not same:
        sys.exit('다시 돌렸을 때 결과가 달라 옮기지 않았어요.')
    if rep['check']['no_price']:
        print(f'  (참고) 단가 없는 쓰는 제품 {len(rep["check"]["no_price"])} — 옛 판에서도 빈 값이었는지 확인')
    if not a.apply:
        print('\n미리 보기만 했어요. 옮기려면 --apply.')
        return 0
    if os.path.normcase(os.path.abspath(a.db)) == PROD_DB and not a.prod_ok:
        sys.exit('운영 users.db 예요. 부장님 확인을 받은 뒤 --prod-ok 를 함께 주세요.')
    bak = f'{a.db}.before_est_migrate_{datetime.now().strftime("%Y%m%d_%H%M%S")}'
    src = sqlite3.connect(a.db)
    dst = sqlite3.connect(bak)
    src.backup(dst)
    dst.close()
    print(f'\n백업: {bak}')
    try:
        src.execute('PRAGMA foreign_keys = ON')
        src.execute('BEGIN IMMEDIATE')
        rep = run(src, photo_rows, a.photo_dir, a.confirm_rates)
        if _signature(src) != sig1:
            raise RuntimeError('미리 보기와 결과가 달라요(그사이 DB 가 바뀜?) — 되돌림')
        src.commit()
    except Exception:
        src.rollback()
        src.close()
        print('옮기다 멈춰서 하나도 쓰지 않았어요(되돌림).')
        raise
    print('옮긴 뒤 DB:', counts(src))
    src.close()
    print(f'되돌리기: 옮긴 뒤 새로 쓴 견적·단가가 없으면 서버를 멈추고 백업 {bak} 를 users.db 로 되돌린다. '
          '그 뒤라면 docs/designs/gw-estimate-redesign-rollback-2026-12-03.md 순서대로.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
