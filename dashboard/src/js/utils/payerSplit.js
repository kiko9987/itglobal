/**
 * 나눠 내는 공사(부담자 여러 명) — '계약금/중도금/잔금 부담자' 칸 해석 (2026-10-19 오남프라자).
 *
 * 파이썬 dashboard/services/payer_split.py 의 미러 — 규칙 바꾸면 같이 바꿀 것.
 * 칸 형식: '임대인 · 이희승 · 122-15-41208 · 6,887,100 · 계산서' (구분 기호 '·', 첫 토큰=구분, 순서 자유)
 *  - 금액 = 부담액(부가세 포함 실제로 받을 돈). 사업자번호·이메일·결제 방식(계산서/현금/카드)은 선택.
 *  - 구분 기호가 없거나 이름·금액이 없으면 부담자 아님 → 옛 '입금자명' 값은 무시.
 */

export const PAYER_STAGES = ['계약금', '중도금', '잔금'];
export const PAYER_FIELD = { 계약금: '계약금 부담자', 중도금: '중도금 부담자', 잔금: '잔금 부담자' };
// 칸 배정 순서(줄 순서): 첫째 = 계약금 칸, 둘째 = 잔금 칸, 셋째 = 중도금 칸 — 화면 표시 순서도 이것
export const PAYER_ORDER = ['계약금', '잔금', '중도금'];
// 차수(2026-10-20) — 한 사람이 여러 번 나눠 낼 때 몇 번째 돈인지. 입금 메모 블록 안 '◇ 차수 중도금' 줄.
export const INSTALLMENTS = ['계약금', '중도금', '잔금', '일시불'];
export const PAYER_NOTE_PREFIX = '◆';
export const INSTALLMENT_PREFIX = '◇';
const INST_RE = /^\s*◇\s*차수\s*(계약금|중도금|잔금|일시불)/;

const SEP_RE = /\s*[·|｜]\s*/;
const BIZNO_RE = /^(\d{3})-?(\d{2})-?(\d{5})$/;
const AMT_RE = /^(?:₩\s*)?(\d[\d,]*)\s*원?$/;
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const CASH_WORDS = new Set(['현금', '계산서x', '계산서없음', '계산서미발행', 'n입금', 'x']);
const METHOD_WORDS = { 계산서: '계산서', 세금계산서: '계산서', 카드: '카드', 미정: '미정' };
// 현금을 부가세 없이 받는 사람 표시(2026-10-21) — 칸 금액은 받을 돈 그대로, 부가세 별도 화면에서 1.1로 안 나눔
export const VAT_FREE_TOKEN = '부가세 없음';
const VAT_FREE_WORDS = new Set(['부가세없음', 'vat없음']);

const toNum = (v) => {
  const s = String(v == null ? '' : v).replace(/[^\d.-]/g, '');
  const n = parseFloat(s);
  return Number.isFinite(n) ? Math.trunc(n) : 0;
};

function methodOf(tok) {
  const t = String(tok || '').replace(/\s+/g, '').toLowerCase();
  if (CASH_WORDS.has(t)) return '현금';
  return METHOD_WORDS[t] || '';
}

/** 부담자 칸 → {role, name, bizNo, email, amount, method, vatFree, note} 또는 null */
export function parsePayerCell(text) {
  const s = String(text == null ? '' : text).trim();
  if (!s || s === '-' || !SEP_RE.test(s)) return null;
  const toks = s.split(SEP_RE).map((t) => t.trim()).filter(Boolean);
  if (toks.length < 3) return null;
  const role = toks[0];
  if (role.length > 12 || AMT_RE.test(role) || BIZNO_RE.test(role) || role.includes('@') || methodOf(role)) return null;
  let name = ''; let bizNo = ''; let email = ''; let method = ''; let amount = 0; let vatFree = false;
  const notes = [];
  toks.slice(1).forEach((t) => {
    const mBiz = t.match(BIZNO_RE);
    const mAmt = t.match(AMT_RE);
    if (!bizNo && mBiz) bizNo = `${mBiz[1]}-${mBiz[2]}-${mBiz[3]}`;
    else if (!email && EMAIL_RE.test(t)) email = t;
    else if (!amount && mAmt && toNum(mAmt[1]) >= 1000) amount = toNum(mAmt[1]);
    else if (!method && methodOf(t)) method = methodOf(t);
    else if (!vatFree && VAT_FREE_WORDS.has(t.replace(/\s+/g, '').toLowerCase())) vatFree = true;
    else if (!name) name = t;
    else notes.push(t);
  });
  if (!name || amount <= 0) return null;
  const m = method || '계산서';
  return { role, name, bizNo, email, amount, method: m, vatFree: vatFree && m === '현금', note: notes.join(' · ') };
}

/** 프로젝트 행 → {단계: 부담자(+received, remaining)} */
export function stagePayers(row) {
  const out = {};
  PAYER_STAGES.forEach((s) => {
    const p = parsePayerCell((row || {})[PAYER_FIELD[s]]);
    if (p) {
      const got = toNum((row || {})[s]);
      out[s] = { ...p, stage: s, received: got, remaining: p.amount - got };
    }
  });
  return out;
}

export function getStagePayer(row, stage) {
  return stagePayers(row)[stage] || null;
}

/** '계약금' → '계약금(임대인)' (부담자 없으면 그대로) */
export function stageLabel(row, stage) {
  const p = getStagePayer(row, stage);
  return p ? `${stage}(${p.role})` : stage;
}

/** '임대인 이희승 · 부담 6,887,100 · 남음 1,377,420' (툴팁 한 줄, 부담자 없으면 '') */
export function payerLine(row, stage) {
  const p = getStagePayer(row, stage);
  if (!p) return '';
  const tail = p.remaining <= 0 ? '완납' : `남음 ${p.remaining.toLocaleString()}`;
  const vf = p.vatFree ? ' · 현금·부가세 없음' : '';   // payer_split.payer_line 미러 (2026-10-21)
  return `${p.role} ${p.name} · 부담 ${p.amount.toLocaleString()}${vf} · ${tail}`;
}

export function isSplit(row) {
  return Object.keys(stagePayers(row)).length > 0;
}

/**
 * 화면에 보일 사업자명 — 나눠 내는 공사면 '임대인 최영희 / 임차인 기종원(위너스골프)', 아니면 시트 사업자명.
 * 시트 칸은 한 상호 기준(등록증·입금 대조)이라 그대로 (payer_split.biz_display 미러, 2026-10-28)
 */
export function bizDisplay(row) {
  const payers = stagePayers(row);
  const people = PAYER_STAGES.filter((s) => payers[s]).map((s) => payerTitle(payers[s]));
  return people.length ? people.join(' / ') : String((row || {})['사업자명'] ?? '').trim();
}

/** 부가세 별도 공사인가 — '부가세' 칸, 없으면 총액 2 > 총액 1 (payer_split.vat_flag 미러) */
export function vatFlag(row) {
  const r = row || {};
  const v = r['부가세'];
  if (v == null || v === '' || (typeof v === 'number' && Number.isNaN(v))) {
    const t1 = toNum(r['총액 1']); const t2 = toNum(r['총액 2']);
    return t1 > 0 && t2 > t1;
  }
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v === 1;
  return ['포함', 'true', 'yes', '1', 'vat 포함', 'y'].includes(String(v).trim().toLowerCase());
}

/** 부가세 별도 공사에서 부가세 없이 받는 몫 합('현금 · 부가세 없음', payer_split.vat_free_amount 미러) */
export function vatFreeAmount(row) {
  if (!vatFlag(row)) return 0;
  return Object.values(stagePayers(row)).filter((p) => p.vatFree).reduce((a, p) => a + p.amount, 0);
}

/**
 * 총액 2 — 부가세 절사 + 끝자리 1/9원 보정, 부가세 없는 몫은 그대로 (project_service._calculate_total2 미러).
 * 305호: calcTotal2(16,042,000, true, 6,000,000) = 6,000,000 + 11,046,200 = 17,046,200
 */
export function calcTotal2(total1, vatSep, vatFree = 0) {
  const t1 = Number(total1) || 0;
  const std = (x) => {
    if (!x) return 0;
    const base = x + Math.floor(x * 0.1);
    const d = base % 10;
    return base + (d === 1 ? -1 : d === 9 ? 1 : 0);
  };
  if (!vatSep) return t1;
  const vf = Math.min(Math.max(Number(vatFree) || 0, 0), t1);
  return vf + std(t1 - vf);
}

/** '임대인 이희승' (부담자 없으면 단계 이름) */
export function payerTitle(payer, stage = '') {
  return payer ? `${payer.role} ${payer.name}` : stage;
}

/** 입금 메모 블록의 차수 줄 '◇ 차수 중도금' (모르는 값이면 '') */
export function installmentLine(inst) {
  return INSTALLMENTS.includes(inst) ? `${INSTALLMENT_PREFIX} 차수 ${inst}` : '';
}

/** 메모 블록(여러 줄)에서 차수 '중도금' (없으면 '') */
export function parseInstallment(text) {
  for (const ln of String(text || '').split('\n')) {
    const m = INST_RE.exec(ln);
    if (m) return m[1];
  }
  return '';
}

/** 칸 메모에서 맨 위 '◆ 부담자' 줄(과 바로 아래 빈 줄)을 뺀 나머지 — 메모 편집·'메모 있음' 판단용 */
export function stripPayerLine(memo) {
  const body = String(memo || '').split('\n').filter((l) => !l.trim().startsWith(PAYER_NOTE_PREFIX));
  while (body.length && !body[0].trim()) body.shift();
  return body.join('\n').replace(/\s+$/, '');
}

/** 칸 메모의 맨 위 '◆' 줄을 line 하나로 맞춤(line='' 이면 지움) — payer_split.apply_note_line 미러 */
export function applyPayerLine(memo, line) {
  const text = stripPayerLine(memo);
  if (!line) return text;
  return text ? `${line}\n\n${text}` : line;
}

function billTok(t) {
  const s = String(t == null ? '' : t).trim();
  if (s === '' || s === '-') return '';
  return { 카드결제: '카드', 일반: '발행', 혼합: '기타', 확인필요: '기타' }[s] || s;
}

/**
 * 한 사람(칸)의 계산서 상태 — 그 칸에 발행한 금액 ↔ 부담액·받은 돈 (payer_split.payer_bill_state 미러).
 * state: issued(preissued=덜 받음) / partial(to_issue, need=⚠️) / needed(⚠️) / pending / cash / card / other / none
 */
export function payerBillState(payer, token, issuedAmt = 0, hasLines = false) {
  const amount = Number(payer.amount) || 0;
  const received = Number(payer.received) || 0;
  const remaining = amount - received;
  const tok = billTok(token);
  const base = { state: 'none', issued: 0, toIssue: 0, preissued: false, need: false, pending: 0 };
  if (tok === '카드') return { ...base, state: 'card' };
  if (tok === 'N입금') return { ...base, state: 'cash' };
  if (tok === '기타') return { ...base, state: 'other' };
  const iss = hasLines ? (Number(issuedAmt) || 0) : (tok === '발행' ? amount : 0);
  if (iss <= 0 && payer.method === '현금') return { ...base, state: 'cash' };
  if (iss <= 0 && payer.method === '카드') return { ...base, state: 'card' };
  if (iss >= amount - 1 && amount > 0) {
    return { ...base, state: 'issued', issued: iss, preissued: remaining > 1, pending: Math.max(0, iss - received) };
  }
  if (iss > 0) {
    return { ...base, state: 'partial', issued: iss, toIssue: amount - iss,
      need: received > iss + 1 && remaining <= 1, pending: Math.max(0, iss - received) };
  }
  if (received > 0) return { ...base, state: remaining <= 1 ? 'needed' : 'pending' };
  return base;
}

/** 나눠 내는 공사 → {단계: 상태 + payer}. activeLines = billStatus.activeInvoiceLines(계산서_메모) */
export function payerBillStates(row, activeLines) {
  const out = {};
  Object.entries(stagePayers(row)).forEach(([s, p]) => {
    const mine = (activeLines || []).filter((it) => it.stage === s && Number(it.amt) > 0);
    const st = payerBillState(p, (row || {})[`${s} 계산서`],
      mine.reduce((a, it) => a + Number(it.amt), 0), mine.length > 0);
    out[s] = { ...st, payer: p };
  });
  return out;
}

// 현금·카드로 내기로 했지만 아직 받은 돈이 없음 — 아이콘·요약에서 '움직임 없음'으로
const unpaidCashCard = (st) => (st.state === 'cash' || st.state === 'card') && !((Number(st.payer.received) || 0) > 0);

/** 나눠 내는 공사 계산서 요약(Y '{칸} - {상태}') — payer_split.split_y_summary 미러 */
export function splitYSummary(states) {
  const order = PAYER_ORDER.filter((s) => states[s]);
  const urgent = order.filter((s) => states[s].state === 'needed'
    || (states[s].state === 'partial' && states[s].need));
  if (urgent.length) return `${urgent[0]} - 미발행`;
  const uninvPaid = (st) => {
    const got = Number(st.payer.received) || 0;
    return (st.state === 'pending' && got > 0) || (st.state === 'partial' && got > st.issued + 1);
  };
  const quiet = order.filter((s) => uninvPaid(states[s]));
  if (quiet.length) return `${quiet[0]} - 미발행`;
  // 현금·카드로 내기로 한 사람은 아직 한 푼도 안 냈으면 움직임 없음 (payer_split.split_y_summary 미러, 10-21)
  const active = order.filter((s) => states[s].state !== 'none' && !unpaidCashCard(states[s]));
  if (!active.length) return '미발행';
  const s = active[active.length - 1];
  const label = { issued: '발행완료', partial: '발행완료', cash: 'N입금', card: '카드결제' }[states[s].state] || '기타';
  return `${s} - ${label}`;
}

/** 칸 메모 맨 윗줄 '◆ 임대인 이희승' — payer_split.payer_note_line 미러 */
export function payerNoteLine(payer) {
  return `${PAYER_NOTE_PREFIX} ${payer.role} ${payer.name}`;
}

/**
 * 사람 상태 → 계산서 아이콘 상태(billStatus 아이콘 값).
 * 일부만 발행(partial)은 이미 나간 계산서가 있으니 발행 아이콘(툴팁에 '남은 발행'), 그 사람 완납인데 덜 발행이면 ⚠️.
 */
export function payerBillIcon(st) {
  if (!st) return 'none';
  // 입금 전 현금·카드 사람에게 '현금 입금(계산서 불필요)' 아이콘이 뜨던 문제(10-21 305호) — 받은 돈이 있을 때만
  if (unpaidCashCard(st)) return 'none';
  if (st.state === 'partial') return st.need ? '미발행' : '발행';
  return { issued: '발행', needed: '미발행', pending: '발행예정', cash: 'N입금', card: '카드', other: '기타' }[st.state]
    || 'none';
}

// ───────────── [부담자 설정] 창 금액 규칙 (2026-12-04 부가세 포함 입력) ─────────────
// 칸에 적히는 값은 늘 '받을 돈'(부가세 포함). 창은 부가세 별도(기본) 또는 부가세 포함으로 입력받는다.
// 파이썬 payer_split.payer_supply · payer_vat_parts · expected_total2 · share_check 미러 — 규칙 바꾸면 같이 바꿀 것.
const VAT = 1.1;

/** 받을 돈 → 부가세 별도 금액 (부가세 없는 공사·'현금 · 부가세 없음'은 그대로) */
export function payerSupplyOf(gross, vatSep, vatFree = false) {
  const g = Number(gross) || 0;
  return vatFree || !vatSep ? g : Math.round(g / VAT);
}

/** 부가세 별도 금액 → 받을 돈 */
export function payerGrossOf(supply, vatSep, vatFree = false) {
  const s = Number(supply) || 0;
  return vatFree || !vatSep ? s : Math.round(s * VAT);
}

/**
 * 받을 돈 → {supply 공급가액, vat 세액}. 세액 = 받을 돈 − 공급가액(곱해서 구하지 않음) → 합이 늘 받을 돈.
 * 10,000,000 → 9,090,909 + 909,091
 */
export function payerVatParts(gross, vatSep, vatFree = false) {
  const g = Number(gross) || 0;
  const supply = payerSupplyOf(g, vatSep, vatFree);
  return { supply, vat: g - supply };
}

// ── 줄마다 금액 방식(2026-12-04 부장님: "부담자마다 VAT 별도·VAT 포함·VAT 없음으로") ──
// 한 줄 상태 st = {kind, value, pairGross, pairShare}
//   kind: 'supply' VAT 별도(기본) / 'gross' VAT 포함 / 'none' VAT 없음(= 현금 · 부가세 없음)
//   value: 금액 칸 숫자(그 줄 방식 그대로)
//   pairGross·pairShare: 창이 채운 짝 — 금액 칸이 pairShare 그대로면 받을 돈 = pairGross(1원 반올림 어긋남 방지).
//     저장된 줄을 안 고치고 저장하거나, 방식을 바꿨다 되돌릴 때 원래 받을 돈이 그대로 남는다.
export const AMOUNT_KINDS = ['supply', 'gross', 'none'];
const hasPair = (st) => Number(st.pairGross) > 0 && st.pairShare !== '' && st.pairShare != null;

/** 그 줄이 공사 총액 1(공급가 합)에서 차지하는 몫 — 남은 금액 계산은 이 기준(VAT 없음 줄이 섞여도 맞음) */
export function rowShare(st, vatSep) {
  const v = Number(st.value) || 0;
  if (!vatSep || st.kind !== 'gross') return v;
  return Math.round(v / VAT);
}

/** 그 줄의 받을 돈(칸에 적히는 값) */
export function rowGross(st, vatSep) {
  const v = Number(st.value) || 0;
  if (!vatSep || st.kind === 'gross' || st.kind === 'none') return v;
  if (hasPair(st) && v === Number(st.pairShare)) return Number(st.pairGross);
  return Math.round(v * VAT);
}

/**
 * 금액 방식 바꾸기 → 새 상태. 공급가 몫(rowShare)을 그대로 둔다 — 그래야 다른 줄과 합이 총액 1과 계속 맞는다.
 *  - 별도 6,042,000 → 없음: 6,042,000 을 부가세 없이(받을 돈 6,646,200 을 남기지 않음 — 11-03 G4151 가짜 과입금).
 *  - 별도 ↔ 포함 ↔ 별도: 짝으로 원래 받을 돈 그대로(9,090,909 ↔ 10,000,000).
 *  - 없음 → 포함: 짝이 있으면 원래 받을 돈, 없으면 몫 × 1.1.
 */
export function rowSwitchKind(st, to, vatSep) {
  const keep = { kind: to, value: Number(st.value) || 0, pairGross: st.pairGross || 0,
    pairShare: st.pairShare == null ? '' : st.pairShare };
  if (!AMOUNT_KINDS.includes(to) || st.kind === to || !keep.value || !vatSep) return keep;
  const share = rowShare(st, vatSep);
  let { pairGross, pairShare } = keep;
  if (st.kind !== 'none') { pairGross = rowGross(st, vatSep); pairShare = share; }
  if (to === 'gross') {
    const value = hasPair({ pairGross, pairShare }) && share === Number(pairShare) ? Number(pairGross)
      : Math.round(share * VAT);
    return { kind: to, value, pairGross, pairShare };
  }
  return { kind: to, value: share, pairGross, pairShare };
}

/**
 * 나머지 자동 채움 — 손대지 않은 줄 중 마지막 줄(지금 고친 줄 빼고)에 남은 금액을 그 줄 방식대로 넣는다.
 * rows = [{kind, value, pairGross, pairShare, touched}], edited = 지금 고친 줄 번호(-1 이면 없음)
 * t = {total1, total2, vatSep}
 * → {idx, value, pairGross, pairShare} (남은 금액이 없으면 value 0 = 칸 비움) 또는 null(채울 줄 없음)
 *  - VAT 별도·포함 줄: 받을 돈 = 저장 뒤 총액2 − 다른 줄 받을 돈 → 받을 돈 합이 총액2와 1원도 안 어긋남.
 *    별도 줄은 그 ÷1.1 반올림을 보여 주고 짝으로 받을 돈을 기억.
 *  - VAT 없음 줄: 총액1 − 다른 줄 공급가 몫(부가세 없는 몫은 총액2 계산에서 그대로 빠지므로).
 *  - 부가세 없는 공사: 총액 − 다른 줄 합.
 */
export function fillRemaining(rows, edited, t) {
  const list = rows || [];
  let idx = -1;
  for (let i = list.length - 1; i >= 0; i -= 1) {
    if (i !== edited && !list[i].touched) { idx = i; break; }
  }
  if (idx < 0) return null;
  const vatSep = !!t.vatSep;
  const total1 = Number(t.total1) || 0;
  const total2 = Number(t.total2) || 0;
  const others = list.filter((_, i) => i !== idx);
  const tgt = list[idx];
  const clamp = (n) => (n > 0 ? n : 0);
  if (!vatSep || !total1) {
    const base = vatSep ? total1 : (total2 || total1);
    if (!base) return null;
    const g = clamp(base - others.reduce((a, r) => a + rowGross(r, vatSep), 0));
    return { idx, value: g, pairGross: 0, pairShare: '' };
  }
  if (tgt.kind === 'none') {
    const x = clamp(total1 - others.reduce((a, r) => a + rowShare(r, true), 0));
    return { idx, value: x, pairGross: tgt.pairGross || 0, pairShare: tgt.pairShare == null ? '' : tgt.pairShare };
  }
  const vf = others.filter((r) => r.kind === 'none').reduce((a, r) => a + (Number(r.value) || 0), 0);
  const want = calcTotal2(total1, true, vf);
  const g = clamp(want - others.reduce((a, r) => a + rowGross(r, true), 0));
  if (!g) return { idx, value: 0, pairGross: 0, pairShare: '' };
  const s = Math.round(g / VAT);
  if (tgt.kind === 'gross') return { idx, value: g, pairGross: g, pairShare: s };
  return { idx, value: s, pairGross: g, pairShare: s };
}

/**
 * 계산서 한 장의 {supply 공급가액, tax 세액, total 합계} — payer_split.invoice_tax_parts 미러(2026-12-04).
 * VAT 별도: 그 사람(공사)의 아직 안 끊은 받을 돈 leftGross 를 ÷1.1 반올림한 값이면 합계 = leftGross
 *   (10,000,000 → 9,090,909 + 909,091), 아니면 총액2 규칙(10% 절사 + 끝자리 1·9원 보정).
 * VAT 포함: 공급가액 = ÷1.1 반올림, 세액 = 합계 − 공급가액.
 */
export function invoiceTaxParts(amount, vat = 'sep', leftGross = 0) {
  const a = Number(amount) || 0;
  if (a <= 0) return { supply: 0, tax: 0, total: 0 };
  if (vat === 'incl') { const s = Math.round(a / VAT); return { supply: s, tax: a - s, total: a }; }
  const lg = Number(leftGross) || 0;
  if (lg > 0 && Math.round(lg / VAT) === a) return { supply: a, tax: lg - a, total: lg };
  const total = calcTotal2(a, true);
  return { supply: a, tax: total - a, total };
}

/** 이 부담자들로 저장한 뒤의 총액 2 (payer_split.expected_total2 미러). payers = [{amount 받을 돈, vatFree}] */
export function expectedTotal2(total1, vatSep, payers) {
  const vf = (payers || []).filter((p) => p.vatFree).reduce((a, p) => a + (Number(p.amount) || 0), 0);
  return calcTotal2(total1, vatSep, vf);
}

/**
 * 부담액 합계 점검 (payer_split.share_check 미러 — 판정이 서버 저장 경고·밤 정합성 점검과 같아야 한다).
 * payers = [{amount 받을 돈, vatFree}], t = {total1, total2, vatSep}
 * → {ok, kind '' | 'supply'(별도 합 ≠ 총액1) | 'total2'(받을 돈 합 ≠ 시트 총액2) | 'flat'(부가세 없는 공사),
 *    gross, supply, want(저장 뒤 총액2)}
 * 받을 돈 합이 want 와 정확히 같으면 별도 합 비교는 건너뜀(포함 금액으로 딱 맞춘 것).
 * t.basis === 'gross'(VAT 포함으로 넣음)면 받을 돈 합 === want 일 때만 통과(서버 share_check basis='gross' 와 같음).
 */
export function shareCheck(payers, t) {
  const list = payers || [];
  const total1 = Number(t.total1) || 0;
  const total2 = Number(t.total2) || 0;
  const gross = list.reduce((a, p) => a + (Number(p.amount) || 0), 0);
  const tol = Math.max(1, list.length);
  if (t.vatSep && total1 > 0) {
    const want = expectedTotal2(total1, true, list);
    const supply = list.reduce((a, p) => a + payerSupplyOf(p.amount, true, p.vatFree), 0);
    const base = { gross, supply, want };
    if (t.basis === 'gross' && gross !== want) return { ok: false, kind: 'supply', ...base };
    if (gross !== want && Math.abs(total1 - supply) > tol) return { ok: false, kind: 'supply', ...base };
    if (total2 > 0 && Math.abs(total2 - gross) > tol && !list.some((p) => p.vatFree)) {
      return { ok: false, kind: 'total2', ...base };
    }
    return { ok: true, kind: '', ...base };
  }
  const flat = { gross, supply: gross, want: total2 };
  if (total2 > 0 && Math.abs(total2 - gross) > 1) return { ok: false, kind: 'flat', ...flat };
  return { ok: true, kind: '', ...flat };
}

const _won = (n) => (Number(n) || 0).toLocaleString('ko-KR');

/**
 * 부담자 창 줄 아래 상태 조각(2026-12-05) — 화면은 조각마다 줄바꿈 없이 묶어 ' · ' 자리에서만 끊는다.
 * 받은 돈이 받을 돈보다 많으면 '완납'이 아니라 '더 받음 X원'(표시만 — 계산 규칙은 그대로).
 */
export function payerStatusPieces({ stage, gross, received = 0, issued = 0 }) {
  const g = Number(gross) || 0;
  if (!stage || !g) return [];
  const got = Number(received) || 0;
  const left = g - got;
  const tail = left > 0 ? `남음 ${_won(left)}원` : (left < 0 ? `더 받음 ${_won(-left)}원` : '완납');
  const out = [`${stage} 칸`, `받은 돈 ${_won(got)}원`, tail];
  if ((Number(issued) || 0) > 0) out.push('계산서 끊음');
  return out;
}

/** 받을 돈이 처음 값(base)과 달라졌을 때 바뀜 안내 문구 — 같거나 어느 쪽이 비면 ''. */
export function grossChangeNote(base, now) {
  const b = Number(base) || 0;
  const n = Number(now) || 0;
  return b && n && b !== n ? `받을 돈 ${_won(b)}원 → ${_won(n)}원으로 바뀌었어요` : '';
}
