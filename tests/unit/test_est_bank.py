"""견적서 입금 계좌 — 공급자 법인별 자동(12-03 부장님 "네, 자동으로").

고객에게 나가는 문서에 찍히는 값이라 고정한다: 두 법인(G 기업은행 1011 · R 하나은행 9012, 문자 자동 계좌) ·
법인이 비면 견적서 머리 공급자(G) · 손으로 바꾼 값 우선(관공서 하도급지킴이) · 되돌리면 자동 · 못 읽으면 빈 채로 두지 않고
'확인할 것' · .env EST_BANK_ACCOUNT 는 읽지 않음. 계좌번호는 입출금 장부 계좌 표(bank_accounts)에서만 온다. 임시 DB만 쓴다."""
import pytest

from dashboard.services import bank_ledger as bl
from dashboard.services import est_quotes as eq
from test_est_quotes import ADMIN, _login, _new, client, db  # noqa: F401 — 픽스처 재사용


def _seed(row):
    return [r for r in bl.SEED_ACCOUNTS if r[0] == row][0]


@pytest.fixture
def bdb(db, monkeypatch):
    monkeypatch.setattr(bl, '_db', lambda: db)
    monkeypatch.setattr(bl, '_table_ready', False)
    bl.accounts()                                  # 장부 계좌 표를 만든다(운영과 같은 SEED → DB 표)
    return db


def _bank(**e):
    with eq._conn() as conn:
        return eq.bank_info(conn, e)


def test_two_entities_from_ledger_table(bdb):
    g, r = _seed('1011'), _seed('9012')
    bg = _bank(supplier_entity='G')
    br = _bank(supplier_entity='R')
    assert bg['text'] == f'{g[2]} {g[3]} (주)아이티글로벌' and not bg['problem']
    assert br['text'] == f'{r[2]} {r[3]} (주)아이티글로벌그룹' and not br['problem']
    assert '하도급' not in br['text']                # 하도급지킴이(문자 없음)는 자동으로 안 고름


def test_empty_entity_follows_form_supplier(bdb):
    assert eq.FORM['supplier']['name'].replace(' ', '').endswith('아이티글로벌')
    assert _bank(supplier_entity='')['text'] == _bank(supplier_entity='G')['text']


def test_ledger_table_is_the_source(bdb):
    with eq._conn() as conn:
        conn.execute("UPDATE bank_accounts SET number='000-TEST-1' WHERE code='1011'")
    assert '000-TEST-1' in _bank(supplier_entity='G')['text']   # SEED 상수가 아니라 DB 표 값


def test_manual_override_and_revert(bdb):
    b = _bank(supplier_entity='R', bank_override='기업은행 452-047865-04-039 (주)아이티글로벌그룹')
    assert b['text'].startswith('기업은행 452-047865') and b['manual'] and b['auto'].startswith('하나은행')
    assert _bank(supplier_entity='R', bank_override='  ')['text'] == b['auto']


@pytest.mark.parametrize('setup,why', [
    ('drop', '계좌 목록을 읽지 못했어요'),
    ('two', '2개'),
    ('none', '0개'),
    ('entity', '공급자 법인'),
])
def test_cannot_read_goes_to_check_list(bdb, setup, why):
    ent = 'G'
    with eq._conn() as conn:
        if setup == 'drop':
            conn.execute('DROP TABLE bank_accounts')
        elif setup == 'two':
            conn.execute("UPDATE bank_accounts SET sms=1 WHERE code='1012'")
        elif setup == 'none':
            conn.execute("UPDATE bank_accounts SET sms=0 WHERE entity='G'")
        else:
            ent = 'P'
    b = _bank(supplier_entity=ent)
    assert b['text'] == '' and why in b['problem']
    miss = eq.form_missing({'customer': '고객', 'staff_name': '김', 'staff_phone': '010'}, b)
    assert miss == [f'입금 계좌를 자동으로 넣지 못했어요({b["problem"]}) — 계좌를 적어 주세요']
    assert 'bank_accounts' not in miss[0] and '.env' not in miss[0]            # 개발자 말 없이
    b2 = _bank(supplier_entity=ent, bank_override='농협 123-45 홍길동상회')   # 손으로 적으면 '확인할 것'에서 빠짐
    assert eq.form_missing({'customer': '고객', 'staff_name': '김', 'staff_phone': '010'}, b2) == []


def test_env_bank_account_is_ignored(bdb, monkeypatch):
    monkeypatch.setenv('EST_BANK_ACCOUNT', '가짜은행 999')
    assert '가짜은행' not in _bank(supplier_entity='G')['text']


def test_get_and_save_round_trip(bdb):
    no = _new(customer='고객')
    g = eq.get(no)
    assert g['estimate']['bank']['text'].startswith(_seed('1011')[2])
    assert not any(x.startswith('입금 계좌') for x in g['form_missing'])        # 매 견적 뜨던 '입금 계좌'가 사라짐
    e = g['estimate']
    eq.save(no, {'version': e['_version'], 'estimate': {'bank_override': '기업은행 452-047865-04-039 (주)아이티글로벌그룹'},
                 'options': g['options']}, ADMIN, 'KK')
    g2 = eq.get(no)
    assert g2['estimate']['bank']['text'].startswith('기업은행 452-047865') and g2['estimate']['bank']['manual']


# ── 공급 법인 머리 — R 견적은 머리도 R. 주소는 법인별 회사 정보(certificates.company) 한 곳(12-04 부장님) ──
def test_supplier_header_by_entity(bdb):
    from dashboard.services import certificates as cert
    g = eq.supplier_info({'supplier_entity': ''})
    r = eq.supplier_info({'supplier_entity': 'R'})
    itg, grp = cert.company('itg'), cert.company('group')
    assert g['entity'] == 'G' and g['name'] == eq.FORM['supplier']['name'] and 'biz_no' not in g   # 사업자번호는 견적서에 넣지 않음(12-03 부장님)
    assert (r['name'], r['ceo'], r['address']) == ('㈜ 아이티글로벌그룹', grp['ceo'], grp['address']) and 'biz_no' not in r
    assert g['name'] == '㈜ 아이티글로벌'                            # 머리 표기는 양식처럼 '㈜ 법인명'(12-04 부장님)
    # 주소는 그 법인 사업자 주소만 — 다른 법인 주소가 섞이지 않는다
    assert g['address'] == itg['address'] and r['address'] == grp['address'] and g['address'] != r['address']
    assert 'address' not in eq.FORM['supplier']                      # 양식에 박힌 옛 주소 글자는 없앰
    # 유선 연락처는 두 법인 같음(12-04 부장님 "R법인도 유선 연락처는 G 글로벌과 동일해") — 팩스까지 같다고 본 것은 총괄 해석
    assert (g['tel'], g['fax']) == (r['tel'], r['fax']) == ('031) 904-1374', '031) 904-1384')
    assert g['missing'] == [] and r['missing'] == []
    assert (g['seal_url'], r['seal_url']) == ('/api/estimates/seal/G', '/api/estimates/seal/R')
    assert eq.supplier_info({'supplier_entity': 'P'})['missing'] == ['공급 법인']


def test_supplier_address_env_override_stays_per_entity(bdb, monkeypatch):
    """회사 정보 주소를 .env 로 바꾸면 그 법인 견적만 바뀐다(G 를 바꿔도 R 은 그대로)."""
    from dashboard.services import certificates as cert
    monkeypatch.setenv('CERT_ITG_ADDRESS', '경기도 김포시 시험로 1')
    assert eq.supplier_info({'supplier_entity': 'G'})['address'] == '경기도 김포시 시험로 1'
    assert eq.supplier_info({'supplier_entity': 'R'})['address'] == cert.COMPANIES['group']['address']


def test_seal_missing_is_reported_not_dropped(bdb, tmp_path, monkeypatch, caplog):
    """도장 그림을 못 읽으면 조용히 빼지 않고 missing '도장' + '확인할 것'(form_missing) + 경고 로그."""
    monkeypatch.setattr(eq, '_alert_at', {})
    d = tmp_path / 'cert'
    (d / 'seal_group.png').unlink()
    (d / 'seal_itg.png').write_bytes(b'not a png')
    with caplog.at_level('WARNING'):
        g = eq.supplier_info({'supplier_entity': 'G'})
        r = eq.supplier_info({'supplier_entity': 'R'})
    assert g['seal_url'] == '' and g['missing'] == ['도장'] and 'PNG' in g['seal_problem']
    assert r['seal_url'] == '' and r['missing'] == ['도장']
    assert {x.levelname for x in caplog.records if '도장 그림' in x.getMessage()} == {'ERROR'}   # 법인마다 처음은 ERROR(에러 알림)
    miss = eq.form_missing({'supplier': r, 'customer': 'x', 'staff_name': 'a', 'staff_phone': '1'}, {'text': 'acc'})
    assert miss == ['발신(우리 회사) 도장 — 관리자에게 알려 주세요']
    no = _new(customer='고객')
    assert any('도장' in x for x in eq.get(no)['form_missing'])


def test_seal_route_needs_permission(bdb, client):
    """도장 그림은 권한 확인 경로로만(누구나 받는 static 주소 아님)."""
    assert client.get('/api/estimates/seal/G').status_code in (302, 401, 403)     # 로그인 전
    _login(client, {'email': 'x@itg-aircon.com', 'name': '김밖', 'permission_level': 'user'})
    assert client.get('/api/estimates/seal/G').status_code == 403
    _login(client, ADMIN)
    r = client.get('/api/estimates/seal/R')
    assert r.status_code == 200 and r.mimetype == 'image/png' and r.data.startswith(b'\x89PNG')
    assert 'no-store' in r.headers['Cache-Control']
    assert client.get('/api/estimates/seal/X').status_code == 404


def test_save_supplier_entity_switches_header_and_bank(bdb):
    no = _new(customer='고객')
    g = eq.get(no)
    e = g['estimate']
    assert e['supplier']['entity'] == 'G' and set(e['bank_all']) == {'G', 'R'} and set(e['supplier_all']) == {'G', 'R'}
    eq.save(no, {'version': e['_version'], 'estimate': {'supplier_entity': 'R'}, 'options': g['options']}, ADMIN, 'KK')
    g2 = eq.get(no)
    assert g2['estimate']['supplier']['name'] == '㈜ 아이티글로벌그룹'
    assert g2['estimate']['bank']['text'].startswith(_seed('9012')[2]) and g2['estimate']['bank']['text'].endswith('(주)아이티글로벌그룹')
    with pytest.raises(eq.QuoteError):
        eq.save(no, {'version': g2['estimate']['_version'], 'estimate': {'supplier_entity': 'X'}, 'options': g2['options']}, ADMIN, 'KK')


def test_parts_for_preview_two_lines(bdb):
    """미리 보기 종이의 B 양식 꼬리 '1. 은행명 : 은행 / 번호' '2. 예금주 : 이름'(12-03) — 자동 값을 나눠서도 준다.
    못 정하면 None(빈 은행명 줄을 그리지 않게)."""
    g = _seed('1011')
    p = _bank(supplier_entity='G')['parts']
    assert p == {'bank': g[2], 'number': g[3], 'holder': '(주)아이티글로벌'}
    assert _bank(supplier_entity='X')['parts'] is None


# ── 견적서 머리 법인 표기(12-04 부장님): 특수문자 ㈜ 는 한 칸 띄움, 글자 (주)는 붙임 — 머리만 '㈜ 법인명' ──
@pytest.mark.parametrize('raw,want', [
    ('㈜ 아이티글로벌', '㈜ 아이티글로벌'), ('(주)아이티글로벌그룹', '㈜ 아이티글로벌그룹'),
    ('( 주 )  아이티글로벌', '㈜ 아이티글로벌'), ('주식회사 아이티글로벌', '㈜ 아이티글로벌'),
    ('㈜아이티글로벌', '㈜ 아이티글로벌'), ('홍길동상회', '홍길동상회'), ('', ''), ('(주)', '(주)'),
])
def test_head_corp_name(raw, want):
    assert eq.head_corp_name(raw) == want


def test_corp_mark_only_on_quote_head(bdb):
    """머리만 '㈜ 법인명'. 예금주(은행 등록 표기)·고르기 라벨·증명서·전자결재 상수는 '(주)법인명' 그대로."""
    from dashboard.services import certificates as cert
    from dashboard.services.e_approval import ENTITY_PAYEE
    assert cert.company('group')['name'] == '(주)아이티글로벌그룹' and ENTITY_PAYEE['R']['payee_name'] == '(주)아이티글로벌그룹'
    assert eq.ENTITY_LABELS == {'G': '(주)아이티글로벌', 'R': '(주)아이티글로벌그룹'}
    assert [eq.supplier_info({'supplier_entity': k})['name'] for k in 'GR'] == ['㈜ 아이티글로벌', '㈜ 아이티글로벌그룹']
    b = _bank(supplier_entity='R')
    assert b['parts']['holder'] == '(주)아이티글로벌그룹' and b['auto'].endswith(' (주)아이티글로벌그룹')
    manual = '기업은행 452-047865-04-039 (주)아이티글로벌그룹'
    assert _bank(supplier_entity='R', bank_override=manual)['text'] == manual      # 손으로 적은 계좌는 손대지 않음
