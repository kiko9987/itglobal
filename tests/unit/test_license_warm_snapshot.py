"""사업자등록증 미리 데우기(12-01) — 공사마다 공사 목록 4천 줄을 다시 만들던 것을 시작할 때 한 번으로.
py-spy 로 보니 서버 파이썬 실행 시간의 절반이 이 반복이었음(부장님 '서버가 느리다')."""
import threading

from dashboard.services import business_license_handler as blh

FOLDER = 'A' * 25


def _records():
    return [{'프로젝트 코드': f'G{4000 + i}-YG', '사업자명': f'회사{i}', '수금 관련 특이사항': '',
             '견적서 및 계약서 폴더 경로': FOLDER} for i in range(30)]


def _patch(monkeypatch, calls):
    import dashboard.services.project_service as ps
    import dashboard.utils.google_drive as gd
    monkeypatch.setattr(ps, 'get_project_records', lambda *a, **k: calls.append(1) or _records())
    monkeypatch.setattr(gd, 'resolve_folder_id', lambda raw: {'reason': 'ok_folder', 'value': raw})
    monkeypatch.setattr(blh, '_get_drive', lambda: object())
    monkeypatch.setattr(blh, '_find_license_subfolder', lambda drive, parent: None)   # 등록증 없음 → 다음 단계로
    monkeypatch.setattr(blh, '_index_license_source', lambda *a, **k: None)
    monkeypatch.setattr(blh, '_get_license_source', lambda nb: None)
    import dashboard.utils.redis_client as rcmod
    monkeypatch.setattr(rcmod, 'get_redis_client', lambda: (_ for _ in ()).throw(RuntimeError('no redis')))


def test_warm_reads_project_list_once(monkeypatch):
    calls = []
    _patch(monkeypatch, calls)
    seen = []
    real = blh._project_folder_id_for
    monkeypatch.setattr(blh, '_project_folder_id_for', lambda code, fresh=False: seen.append(code) or real(code, fresh))
    assert blh.warm_license_states(throttle=0) == 30
    assert len(calls) == 1                       # 30개 공사를 확인해도 공사 목록은 한 번만
    assert len(seen) == 30
    assert getattr(blh._folder_snap, 'folders', None) is None   # 끝나면 표를 비움


def test_other_threads_and_fresh_still_read_sheet(monkeypatch):
    calls = []
    _patch(monkeypatch, calls)
    blh._folder_snap.folders = {'G4000-YG': FOLDER}
    try:
        assert blh._project_folder_id_for('G4000-YG') == FOLDER and calls == []   # 데우기 중(같은 스레드) — 표에서
        assert blh._project_folder_id_for('G4000-YG', fresh=True) == FOLDER and len(calls) == 1   # fresh 는 늘 시트
        out = []
        t = threading.Thread(target=lambda: out.append(blh._project_folder_id_for('G4001-YG')))
        t.start()
        t.join()
        assert out == [FOLDER] and len(calls) == 2        # 다른 스레드(화면 요청)는 표를 안 보고 새로 읽음
    finally:
        blh._folder_snap.folders = None
