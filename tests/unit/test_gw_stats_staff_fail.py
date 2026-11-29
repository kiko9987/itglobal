"""매출 통계 — 직원 명단을 못 읽으면 화면에 알리고 안내 문구를 맞게(11-29 조용한 실패 점검).
명단을 못 읽으면 비영업 인원이 담당자별 표에 섞이는데, 아래 안내는 '…빼요' 그대로였다."""
import json
import os
import shutil
import subprocess

import pytest

JS = os.path.join(os.path.dirname(__file__), '..', '..', 'dashboard', 'static', 'js', 'gw-stats.js')


def _src():
    with open(JS, encoding='utf-8') as f:
        return f.read()


def test_load_checks_staff_directory_result():
    s = _src()
    # 명단 실패를 {} 로 삼키지 않고, ok·non_sales 를 확인해 setFoot 로 넘김
    assert "getJson('/api/staff-directory').catch(function () { return {}; })" not in s
    assert 'Array.isArray(res[1].non_sales)' in s and 'setFoot(staffOk)' in s
    assert 'id="stMgrWarn"' in s


@pytest.mark.skipif(not shutil.which('node'), reason='node 없음')
def test_set_foot_text_follows_staff_result():
    s = _src()
    start = s.index('function setFoot(staffOk) {')
    end = s.index('\n  }\n', start) + 4
    fn = s[start:end]
    script = (
        "var els = {stFoot: {textContent: ''}, stMgrWarn: {hidden: true, textContent: ''}};"
        "function $(id) { return els[id]; }"
        "var document = {querySelector: function () { return null; }};"
        + fn +
        "var out = {};"
        "setFoot(false); out.badFoot = els.stFoot.textContent; out.badWarn = [els.stMgrWarn.hidden, els.stMgrWarn.textContent];"
        "setFoot(true); out.okFoot = els.stFoot.textContent; out.okWarn = [els.stMgrWarn.hidden, els.stMgrWarn.textContent];"
        "console.log(JSON.stringify(out));"
    )
    r = subprocess.run(['node', '-e', script], capture_output=True, text=True, encoding='utf-8', timeout=30)
    assert r.returncode == 0, r.stderr
    out = json.loads(r.stdout)
    assert out['okFoot'].endswith('영업이 아닌 사람(경영지원 등)은 빼요.') and out['okWarn'] == [True, '']
    assert '빼요' not in out['badFoot'] and '직원 명단을 불러오지 못해' in out['badFoot']
    assert out['badWarn'][0] is False and '버튼' in out['badWarn'][1]
