# -*- coding: utf-8 -*-
"""부담자 설정 창 줄 아래 표시(2026-12-05) — utils/payerSplit.js 의 payerStatusPieces·grossChangeNote.

- 상태 줄은 조각 목록으로 만들고 창은 조각마다 줄바꿈 없이 묶는다('계산서 / 끊음'처럼 꼬리만 떨어지지 않게).
- 받은 돈이 받을 돈보다 많으면 '완납'이 아니라 '더 받음 X원'.
- 바뀜 안내는 처음 받을 돈과 다를 때만, 같아지거나 어느 쪽이 비면 빈 문자열(안내 지움).
node 로 JS 함수를 직접 부른다. 금액은 지어낸 값.
"""
import json
import os
import shutil
import subprocess

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
JS = os.path.join(ROOT, 'dashboard', 'src', 'js', 'utils', 'payerSplit.js')

_NODE = r'''
import { pathToFileURL } from 'node:url';
const m = await import(pathToFileURL(process.argv[2]).href);
const out = {
  pieces: [
    m.payerStatusPieces({ stage: '잔금', gross: 10000000, received: 0, issued: 5000000 }),
    m.payerStatusPieces({ stage: '계약금', gross: 10000000, received: 12000000, issued: 0 }),
    m.payerStatusPieces({ stage: '계약금', gross: 10000000, received: '10000000', issued: '0' }),
    m.payerStatusPieces({ stage: '', gross: 10000000 }),
    m.payerStatusPieces({ stage: '잔금', gross: 0, received: 0 }),
  ],
  notes: [
    m.grossChangeNote(10000000, 8800000),
    m.grossChangeNote('10000000', 10000000),
    m.grossChangeNote(10000000, 0),
    m.grossChangeNote('', 8800000),
    m.grossChangeNote(9090909, 10000000),
  ],
};
console.log(JSON.stringify(out));
'''


@pytest.fixture(scope='module')
def out(tmp_path_factory):
    node = shutil.which('node')
    if not node:
        pytest.skip('node 없음')
    d = tmp_path_factory.mktemp('payernotes')
    script = d / 'run.mjs'
    script.write_text(_NODE, encoding='utf-8')
    res = subprocess.run([node, str(script), JS], capture_output=True, text=True, encoding='utf-8')
    assert res.returncode == 0, res.stderr
    return json.loads(res.stdout)


def test_status_pieces(out):
    issued, over, paid, no_stage, no_gross = out['pieces']
    assert issued == ['잔금 칸', '받은 돈 0원', '남음 10,000,000원', '계산서 끊음']
    assert over == ['계약금 칸', '받은 돈 12,000,000원', '더 받음 2,000,000원']     # '완납' 아님
    assert paid == ['계약금 칸', '받은 돈 10,000,000원', '완납']
    assert no_stage == [] and no_gross == []
    # 조각 하나가 ' · ' 를 품지 않아야 창에서 조각 단위로만 끊긴다
    assert all(' · ' not in p for p in issued + over + paid)


def test_gross_change_note(out):
    changed, same, cleared, no_base, up = out['notes']
    assert changed == '받을 돈 10,000,000원 → 8,800,000원으로 바뀌었어요'
    assert same == '' and cleared == '' and no_base == ''
    assert up == '받을 돈 9,090,909원 → 10,000,000원으로 바뀌었어요'
