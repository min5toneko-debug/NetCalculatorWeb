// 세후(실수령) 월급여 -> 세전 급여 + 4대보험/소득세 역산
// 원본: D:\Github\NetCalculator\salary_calculator.xlsx (세율설정/급여계산기/간이세액표 시트)
// 이 파일은 taxTable.js(TAX_TABLE, TAX_TABLE_HIGH)가 먼저 로드된 상태를 전제로 한다.

// 연도와 무관한 상수
const RATES = {
  LOCAL_TAX_RATE: 0.10,      // 지방소득세 = 소득세 x 10%
  CAP_MEAL: 200000,          // 식대 비과세 한도
  CAP_CAR: 200000,           // 자가운전보조금 비과세 한도
  CAP_CHILDCARE: 200000,     // 출산·보육수당 비과세 한도
  N_ITER: 35,                // 이분탐색 반복 횟수 (원본과 동일)
};

// 연도별 4대보험 요율. 소득세는 두 연도 모두 2026.2.27 개정 간이세액표(taxTable.js)를 사용한다
// (2027년 간이세액표 개정은 확인되지 않음, 2026-12 기준).
const RATES_BY_YEAR = {
  2026: {
    NP_RATE: 0.0475,         // 국민연금 9.5%의 근로자 몫 4.75%
    HP_RATE: 0.03595,        // 건강보험 7.19%의 근로자 몫 3.595%
    LTC_RATE: 0.1314,        // 장기요양보험 = 건강보험료 x 13.14%
    EP_RATE_EMPLOYEE: 0.009, // 고용보험(실업급여) 근로자 0.9% — 사업주도 같은 요율
    NP_MIN: 410000,          // 국민연금 기준소득월액 하한 (2026.7~2027.6)
    NP_MAX: 6590000,         // 국민연금 기준소득월액 상한 (2026.7~2027.6)
    note: '',
  },
  2027: {
    NP_RATE: 0.05,           // 국민연금 10%의 근로자 몫 5% (연금개혁 단계 인상, 확정)
    HP_RATE: 0.03595,        // 건강보험 7.19% 동결 (2026.9.8 건정심 확정)
    LTC_RATE: 0.1390,        // 장기요양보험 = 건강보험료 x 13.90% (2026.10.30 장기요양위원회)
    EP_RATE_EMPLOYEE: 0.010, // 실업급여 1.0% — 정부안(2026.9.1 고용보험위원회 심의), 시행령 확정 전
    NP_MIN: 410000,          // 2027.6까지 적용. 2027.7 정기 조정분은 미반영
    NP_MAX: 6590000,
    note: '2027년 고용보험 근로자 1.0%는 정부안 기준이며 시행령 확정 시 바뀔 수 있습니다. 국민연금 기준소득월액 상·하한은 2027년 6월까지의 값입니다.',
  },
};

// 사업주 고용보험 = 실업급여(근로자와 동일 요율) + 고용안정·직업능력개발사업(기업 규모별)
const EMPLOYER_EP_EXTRA = {
  under150: { rate: 0.0025, label: '150인 미만' },
  priority150: { rate: 0.0045, label: '150인 이상 우선지원대상기업' },
  under1000: { rate: 0.0065, label: '150인 이상 1,000인 미만' },
  over1000: { rate: 0.0085, label: '1,000인 이상·국가·지자체' },
};

function defaultYear(now = new Date()) {
  return now.getFullYear() >= 2027 ? 2027 : 2026;
}

// 간이세액표 주석: 공제대상가족 중 8세 이상 20세 이하 자녀 수별로 간이세액표 금액에서 공제 (2026.3.1 지급분부터)
function childCredit(children) {
  const n = Math.max(0, Math.floor(children || 0));
  if (n === 0) return 0;
  if (n === 1) return 20830;
  return 45830 + (n - 2) * 33330;
}

// 국고금관리법 제47조 등 법정 단수처리: n원 미만 절사. 부동소수점 오차 보정용 epsilon 포함.
function floorTo(x, unit) {
  return Math.floor((x + 1e-6) / unit) * unit;
}

function clamp(x, lo, hi) {
  return Math.min(Math.max(x, lo), hi);
}

// 간이세액표 조회: gross(세전 후보값, 원)와 dep(부양가족수)에 대응하는 세액(원천징수비율 반영 전)을 반환.
function lookupIncomeTaxBase(gross, dep) {
  const d = clamp(Math.round(dep), 1, 11);
  const thousand = Math.floor(gross / 1000);

  if (thousand >= 10000) {
    const base = TAX_TABLE_HIGH[d + 1];
    if (gross < 14000000) return base + (gross - 10000000) * 0.98 * 0.35 + 25000;
    if (gross < 28000000) return base + 1397000 + (gross - 14000000) * 0.98 * 0.38;
    if (gross < 30000000) return base + 6610600 + (gross - 28000000) * 0.98 * 0.40;
    if (gross < 45000000) return base + 7394600 + (gross - 30000000) * 0.40;
    if (gross < 87000000) return base + 13394600 + (gross - 45000000) * 0.42;
    return base + 31034600 + (gross - 87000000) * 0.45;
  }

  // TAX_TABLE은 "이상(천원)" 기준 오름차순 정렬. thousand 이하인 마지막 행을 찾는다 (엑셀 MATCH 근사일치와 동일).
  let lo = 0, hi = TAX_TABLE.length - 1, ansIdx = 0;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (TAX_TABLE[mid][0] <= thousand) { ansIdx = mid; lo = mid + 1; }
    else { hi = mid - 1; }
  }
  return TAX_TABLE[ansIdx][d + 1];
}

// 엑셀 급여계산기!H40:O40 과 1:1 대응 (+ 연도별 요율, 자녀 세액공제).
// opts: { rates: RATES_BY_YEAR[연도], children: 8~20세 자녀 수 }
function computeDeductions(gross, dep, wRatio, opts = {}) {
  const r = opts.rates || RATES_BY_YEAR[2026];
  const np = floorTo(clamp(floorTo(gross, 1000), r.NP_MIN, r.NP_MAX) * r.NP_RATE, 10);
  const hp = floorTo(gross * r.HP_RATE, 10);
  const ltc = floorTo(hp * r.LTC_RATE, 10);
  const ep = floorTo(gross * r.EP_RATE_EMPLOYEE, 10);
  // 자녀 공제는 원천징수비율 적용 전 간이세액표 금액에서 차감, 음수면 0원
  // (세무사 계산값으로 순서 검증: (152,020 - 20,830) x 80% = 104,950)
  const taxBase = Math.max(lookupIncomeTaxBase(gross, dep) - childCredit(opts.children), 0);
  const incomeTax = floorTo(taxBase * wRatio, 10);
  const localTax = floorTo(incomeTax * RATES.LOCAL_TAX_RATE, 10);
  const total = np + hp + ltc + ep + incomeTax + localTax;
  return { np, hp, ltc, ep, incomeTax, localTax, total };
}

// 엑셀 H3:I38 이분탐색 35회를 그대로 이식. taxableNet(과세기준 네트)에서 세전 급여를 역산.
function solveGross(taxableNet, dep, wRatio, opts) {
  let lo = taxableNet;
  let hi = taxableNet * 1.6;
  for (let i = 0; i < RATES.N_ITER; i++) {
    const mid = (lo + hi) / 2;
    const ded = computeDeductions(mid, dep, wRatio, opts).total;
    if ((mid - ded) < taxableNet) {
      lo = mid;
    } else {
      hi = mid;
    }
  }
  return hi;
}

// 메인 계산 함수.
// input: { netPay, dependents, children, withholdingRatio, year, companySize, meal, car, childcare, dutyTravel }
function calculate(input) {
  const year = RATES_BY_YEAR[input.year] ? input.year : 2026;
  const rates = RATES_BY_YEAR[year];
  const companySize = EMPLOYER_EP_EXTRA[input.companySize] ? input.companySize : 'under150';
  const children = Math.max(0, Math.floor(input.children || 0));
  const opts = { rates, children };

  const meal = Math.min(Math.max(input.meal || 0, 0), Infinity);
  const car = Math.min(Math.max(input.car || 0, 0), Infinity);
  const childcare = Math.min(Math.max(input.childcare || 0, 0), Infinity);
  const dutyTravel = Math.max(input.dutyTravel || 0, 0);

  const d11 = Math.min(meal, RATES.CAP_MEAL);
  const d12 = Math.min(car, RATES.CAP_CAR);
  const d13 = Math.min(childcare, RATES.CAP_CHILDCARE);
  const d14 = dutyTravel;
  const nonTaxableSum = d11 + d12 + d13 + d14;

  const netPay = input.netPay;
  const taxableNet = netPay - nonTaxableSum;
  const dep = input.dependents;
  const wRatio = input.withholdingRatio;

  const gross = solveGross(taxableNet, dep, wRatio, opts);
  const ded = computeDeductions(gross, dep, wRatio, opts);

  const grossMonthly = Math.round(gross);
  const grossAnnual = Math.round(gross * 12);

  // 사업자 부담: 국민연금/건강보험/장기요양은 근로자와 동일 요율이라 값도 동일.
  // 고용보험은 실업급여(근로자와 동일) + 고용안정·직업능력개발(기업 규모별).
  const employerNp = ded.np;
  const employerHp = ded.hp;
  const employerLtc = ded.ltc;
  const employerEpRate = rates.EP_RATE_EMPLOYEE + EMPLOYER_EP_EXTRA[companySize].rate;
  const employerEp = floorTo(gross * employerEpRate, 10);
  const employerTotal = employerNp + employerHp + employerLtc + employerEp;
  const employerCost = grossMonthly + employerTotal;

  const reconstructedNet = grossMonthly - ded.total + nonTaxableSum;
  const diff = reconstructedNet - netPay;

  return {
    year,
    yearNote: rates.note,
    companySize,
    children,
    childCredit: childCredit(children),
    employerEpRate,
    nonTaxable: { meal: d11, car: d12, childcare: d13, dutyTravel: d14, sum: nonTaxableSum },
    taxableNet,
    grossMonthly,
    grossAnnual,
    deductions: ded,
    employer: { np: employerNp, hp: employerHp, ltc: employerLtc, ep: employerEp, total: employerTotal, cost: employerCost },
    verification: { reconstructedNet, diff },
  };
}

// ---- UI 바인딩 (브라우저에서만 실행) ----
if (typeof document !== 'undefined') {
  const fmt = (n) => Math.round(n).toLocaleString('ko-KR');

  function setText(id, value) {
    const el = document.getElementById(id);
    if (el) el.textContent = value;
  }

  function readForm() {
    const netPay = parseFloat(document.getElementById('netPay').value) || 0;
    const dependents = parseInt(document.getElementById('dependents').value, 10) || 1;
    const withholdingRatio = parseFloat(document.getElementById('withholdingRatio').value) || 0.8;
    const meal = parseFloat(document.getElementById('meal').value) || 0;
    const car = parseFloat(document.getElementById('car').value) || 0;
    const childcare = parseFloat(document.getElementById('childcare').value) || 0;
    const dutyTravel = parseFloat(document.getElementById('dutyTravel').value) || 0;
    const children = parseInt(document.getElementById('children').value, 10) || 0;
    const year = parseInt(document.getElementById('year').value, 10) || defaultYear();
    const companySize = document.getElementById('companySize').value;
    return { netPay, dependents, children, withholdingRatio, year, companySize, meal, car, childcare, dutyTravel };
  }

  const pct = (rate) => +(rate * 100).toFixed(3) + '%';

  // 결과 상단/보고서에 표시할 적용 기준 요약
  function basisText(result) {
    const parts = [`${result.year}년 요율 기준`];
    parts.push(result.children > 0
      ? `8~20세 자녀 ${result.children}명 공제(월 ${fmt(result.childCredit)}원) 적용`
      : '자녀 세액공제 없음');
    parts.push(`사업장 ${EMPLOYER_EP_EXTRA[result.companySize].label}`);
    return parts.join(' · ');
  }

  function render(result) {
    setText('outBasis', basisText(result) + (result.yearNote ? ` — ${result.yearNote}` : ''));
    setText('outEmployerEpLabel', `고용보험 (${pct(result.employerEpRate)})`);
    setText('outGrossMonthly', fmt(result.grossMonthly) + '원');
    setText('outGrossAnnual', fmt(result.grossAnnual) + '원');

    setText('outNp', fmt(result.deductions.np) + '원');
    setText('outHp', fmt(result.deductions.hp) + '원');
    setText('outLtc', fmt(result.deductions.ltc) + '원');
    setText('outEp', fmt(result.deductions.ep) + '원');
    setText('outIncomeTax', fmt(result.deductions.incomeTax) + '원');
    setText('outLocalTax', fmt(result.deductions.localTax) + '원');
    setText('outDeductionTotal', fmt(result.deductions.total) + '원');

    setText('outEmployerNp', fmt(result.employer.np) + '원');
    setText('outEmployerHp', fmt(result.employer.hp) + '원');
    setText('outEmployerLtc', fmt(result.employer.ltc) + '원');
    setText('outEmployerEp', fmt(result.employer.ep) + '원');
    setText('outEmployerTotal', fmt(result.employer.total) + '원');
    setText('outEmployerCost', fmt(result.employer.cost) + '원');

    setText('outNonTaxableSum', fmt(result.nonTaxable.sum) + '원');
    setText('outVerifyNet', fmt(result.verification.reconstructedNet) + '원');
    setText('outVerifyDiff', fmt(result.verification.diff) + '원');

    document.getElementById('resultSection').hidden = false;
  }

  // 마지막 계산의 입력/결과. 다운로드는 이 스냅샷을 사용한다.
  // 첫 계산 이후에는 입력이 바뀔 때마다 자동 재계산되므로 화면 결과와 항상 일치한다.
  let lastCalc = null;

  // 입력 오류를 버튼 위에 표시 (자동 재계산 중 경고창이 반복해서 뜨지 않도록 alert 대신 사용)
  function showError(message) {
    const el = document.getElementById('formError');
    if (el) {
      el.textContent = message;
      el.hidden = !message;
    }
    if (message) {
      lastCalc = null;
      document.getElementById('resultSection').hidden = true;
    }
  }

  // 입력 검사. 문제가 있으면 오류 문구, 없으면 ''를 돌려준다.
  function validate(input, result) {
    if (!input.netPay || input.netPay <= 0) return '실수령 월급여를 입력해 주세요.';
    // 자녀는 공제대상가족에 포함되므로 (가족 수 - 본인 1명)을 넘을 수 없다
    if (input.children > input.dependents - 1) {
      return `8~20세 자녀 수(${input.children}명)가 본인을 제외한 공제대상가족 수(${input.dependents - 1}명)보다 많습니다. ` +
        '자녀도 공제대상가족 수에 포함해서 선택해 주세요. (예: 본인 + 자녀 1명 = 2명)';
    }
    // 비과세 합계가 실수령액 이상이면 과세기준 급여가 0 이하가 되어 역산이 불가능하다
    // (예: 실수령 350000원에 식대·자가운전 각 20만원 → 과세기준 -50,000원 → 세전 급여가 음수로 계산됨).
    if (result.taxableNet <= 0) {
      return `비과세 합계(${fmt(result.nonTaxable.sum)}원)가 실수령 월급여(${fmt(input.netPay)}원)보다 크거나 같아 계산할 수 없습니다. ` +
        '실수령 월급여 금액(자릿수)을 다시 확인해 주세요.';
    }
    return '';
  }

  function recalc() {
    const input = readForm();
    const result = calculate(input);
    const error = validate(input, result);
    showError(error);
    if (error) return;
    lastCalc = { input, result, at: new Date() };
    render(result);
  }

  // 계산하기를 한 번 누른 뒤에는 입력 변경 시 자동 재계산
  let autoRecalc = false;

  function onSubmit(e) {
    e.preventDefault();
    autoRecalc = true;
    recalc();
  }

  function onFormChange() {
    if (autoRecalc) recalc();
  }

  const pad2 = (n) => String(n).padStart(2, '0');

  function formatDateTime(d) {
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
  }

  // 다운로드용 독립 HTML 문서 생성 (외부 리소스 없이 CSS 인라인, 인쇄 시 PDF 저장 가능)
  function buildReportHtml({ input, result, at }) {
    const won = (n) => fmt(n) + '원';
    const row = (label, value, cls) => `<tr${cls ? ` class="${cls}"` : ''}><th>${label}</th><td>${value}</td></tr>`;
    const d = result.deductions;
    const e = result.employer;
    const nt = result.nonTaxable;

    const nonTaxableRows = [
      ['식대', input.meal, nt.meal],
      ['자가운전보조금', input.car, nt.car],
      ['출산·보육수당', input.childcare, nt.childcare],
      ['일직·숙직료/여비', input.dutyTravel, nt.dutyTravel],
    ].filter(([, entered]) => entered > 0)
      .map(([label, entered, applied]) =>
        row(label, entered > applied ? `${won(applied)} <span class="note">(입력 ${won(entered)}, 한도 적용)</span>` : won(applied)))
      .join('');

    return `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>세후 급여 역산 결과 - ${formatDateTime(at)}</title>
<style>
  * { box-sizing: border-box; }
  body { margin: 0; background: #f5f6f8; color: #1c1e21; line-height: 1.5;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Malgun Gothic", "Apple SD Gothic Neo", sans-serif; }
  .page { max-width: 720px; margin: 24px auto; padding: 32px; background: #fff; border: 1px solid #e1e3e6; border-radius: 10px; }
  h1 { font-size: 1.5rem; margin: 0 0 4px; }
  .meta { color: #5f6368; font-size: 0.88rem; margin: 0 0 24px; }
  h2 { font-size: 1rem; color: #5f6368; margin: 24px 0 8px; padding-bottom: 4px; border-bottom: 2px solid #2f6fed; }
  .highlight { display: flex; gap: 16px; }
  .highlight div { flex: 1; background: #eef3ff; border-radius: 8px; padding: 16px; text-align: center; }
  .highlight .label { display: block; font-size: 0.85rem; color: #5f6368; }
  .highlight .value { display: block; font-size: 1.4rem; font-weight: 700; color: #2f6fed; }
  table { width: 100%; border-collapse: collapse; font-size: 0.95rem; }
  th, td { padding: 8px 4px; border-bottom: 1px solid #e1e3e6; text-align: left; }
  th { font-weight: 500; color: #5f6368; }
  td { text-align: right; font-variant-numeric: tabular-nums; }
  .total th, .total td { font-weight: 700; color: #1c1e21; background: #f7f9fc; }
  .note { color: #5f6368; font-size: 0.82rem; font-weight: 400; }
  .notice { margin-top: 28px; padding-left: 20px; color: #5f6368; font-size: 0.82rem; }
  .notice li { margin-bottom: 4px; }
  @media print {
    body { background: #fff; }
    .page { margin: 0; border: none; padding: 0; }
    .highlight div, .total th, .total td { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  }
</style>
</head>
<body>
<div class="page">
  <h1>세후 급여 역산 결과</h1>
  <p class="meta">계산일시 ${formatDateTime(at)} · ${result.year}년 4대보험 요율 · 2026년 근로소득 간이세액표(2026.2.27 개정) 기준</p>

  <h2>입력 조건</h2>
  <table><tbody>
    ${row('실수령 월급여', won(input.netPay))}
    ${row('공제대상가족 수 (본인 포함)', input.dependents + '명')}
    ${row('8세 이상 20세 이하 자녀 수', result.children > 0 ? `${result.children}명 <span class="note">(월 ${won(result.childCredit)} 공제)</span>` : '없음')}
    ${row('원천징수 비율', Math.round(input.withholdingRatio * 100) + '%')}
    ${row('적용 연도', result.year + '년')}
    ${row('사업장 규모', EMPLOYER_EP_EXTRA[result.companySize].label)}
    ${nonTaxableRows || row('비과세 항목', '없음')}
  </tbody></table>

  <h2>세전 급여</h2>
  <div class="highlight">
    <div><span class="label">세전 월급여</span><span class="value">${won(result.grossMonthly)}</span></div>
    <div><span class="label">세전 연급여</span><span class="value">${won(result.grossAnnual)}</span></div>
  </div>

  <h2>근로자 공제 내역</h2>
  <table><tbody>
    ${row('국민연금', won(d.np))}
    ${row('건강보험', won(d.hp))}
    ${row('장기요양보험', won(d.ltc))}
    ${row('고용보험', won(d.ep))}
    ${row('소득세', won(d.incomeTax))}
    ${row('지방소득세', won(d.localTax))}
    ${row('총 공제액', won(d.total), 'total')}
  </tbody></table>

  <h2>사업자 추가 부담 내역</h2>
  <table><tbody>
    ${row('국민연금', won(e.np))}
    ${row('건강보험', won(e.hp))}
    ${row('장기요양보험', won(e.ltc))}
    ${row(`고용보험 (${pct(result.employerEpRate)})`, won(e.ep))}
    ${row('사업자 부담 합계', won(e.total), 'total')}
    ${row('사업자 총 지출액 (세전+부담)', won(e.cost), 'total')}
  </tbody></table>

  <h2>검증</h2>
  <table><tbody>
    ${row('비과세 합계', won(nt.sum))}
    ${row('재계산 실수령액', won(result.verification.reconstructedNet))}
    ${row('오차 (0원이 정상)', won(result.verification.diff))}
  </tbody></table>

  <ul class="notice">
    ${result.yearNote ? `<li>${result.yearNote}</li>` : ''}
    <li>산재보험은 업종별로 요율이 달라 제외되었습니다.</li>
    <li>소득세는 간이세액표 기준 원천징수 추정치이며, 실제 세액은 연말정산에서 확정됩니다.</li>
    <li>4대보험료·소득세·지방소득세는 관련 법령에 따라 10원 미만을 절사하여 계산했습니다.</li>
    <li>본 결과는 참고용이며 법적 효력이 없습니다.</li>
  </ul>
</div>
</body>
</html>
`;
  }

  function onDownload() {
    if (!lastCalc) return;
    const html = buildReportHtml(lastCalc);
    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const at = lastCalc.at;
    a.href = url;
    a.download = `급여역산결과_${at.getFullYear()}${pad2(at.getMonth() + 1)}${pad2(at.getDate())}_${pad2(at.getHours())}${pad2(at.getMinutes())}.html`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  // 금액을 한글 단위로 표기: 3500000 → "350만원", 123456789 → "1억 2,345만 6,789원"
  function toKoreanAmount(n) {
    n = Math.floor(n);
    if (!(n > 0)) return '';
    const eok = Math.floor(n / 100000000);
    const man = Math.floor((n % 100000000) / 10000);
    const won = n % 10000;
    const parts = [];
    if (eok) parts.push(eok.toLocaleString('ko-KR') + '억');
    if (man) parts.push(man.toLocaleString('ko-KR') + '만');
    if (won) parts.push(won.toLocaleString('ko-KR'));
    return parts.join(' ') + '원';
  }

  // 폼의 모든 금액 입력란 아래에 한글 단위 표기를 붙이고, 입력할 때마다 갱신한다 (자릿수 오입력 방지).
  function attachAmountHints(form) {
    form.querySelectorAll('input[type="number"]').forEach((input) => {
      const hint = document.createElement('p');
      hint.className = 'amount-hint';
      hint.setAttribute('aria-live', 'polite');
      input.insertAdjacentElement('afterend', hint);
      const update = () => { hint.textContent = toKoreanAmount(parseFloat(input.value)); };
      input.addEventListener('input', update);
      update();
    });
  }

  document.addEventListener('DOMContentLoaded', () => {
    const form = document.getElementById('calcForm');
    if (form) {
      form.addEventListener('submit', onSubmit);
      form.addEventListener('input', onFormChange);
      form.addEventListener('change', onFormChange);
      attachAmountHints(form);
    }
    // 적용 연도 기본값: 오늘 날짜 기준 (2027년이 되면 자동으로 2027년 요율)
    const yearSelect = document.getElementById('year');
    if (yearSelect) yearSelect.value = String(defaultYear());
    const downloadBtn = document.getElementById('downloadBtn');
    if (downloadBtn) downloadBtn.addEventListener('click', onDownload);
  });
}
