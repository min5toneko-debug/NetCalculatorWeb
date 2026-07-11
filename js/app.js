// 세후(실수령) 월급여 -> 세전 급여 + 4대보험/소득세 역산
// 원본: D:\Github\NetCalculator\salary_calculator.xlsx (세율설정/급여계산기/간이세액표 시트)
// 이 파일은 taxTable.js(TAX_TABLE, TAX_TABLE_HIGH)가 먼저 로드된 상태를 전제로 한다.

const RATES = {
  NP_RATE: 0.0475,           // 국민연금 근로자 4.75%
  HP_RATE: 0.03595,          // 건강보험 근로자 3.595%
  LTC_RATE: 0.1314,          // 장기요양보험 = 건강보험료 x 13.14%
  EP_RATE_EMPLOYEE: 0.009,   // 고용보험 근로자 0.9%
  EP_RATE_EMPLOYER: 0.0105,  // 고용보험 사업주 1.05% (원본 엑셀 C40에 하드코딩된 값 그대로)
  LOCAL_TAX_RATE: 0.10,      // 지방소득세 = 소득세 x 10%
  NP_MIN: 410000,            // 국민연금 기준소득월액 하한
  NP_MAX: 6590000,           // 국민연금 기준소득월액 상한
  CAP_MEAL: 200000,          // 식대 비과세 한도
  CAP_CAR: 200000,           // 자가운전보조금 비과세 한도
  CAP_CHILDCARE: 200000,     // 출산·보육수당 비과세 한도
  N_ITER: 35,                // 이분탐색 반복 횟수 (원본과 동일)
};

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

// 엑셀 급여계산기!H40:O40 과 1:1 대응.
function computeDeductions(gross, dep, wRatio) {
  const np = floorTo(clamp(floorTo(gross, 1000), RATES.NP_MIN, RATES.NP_MAX) * RATES.NP_RATE, 10);
  const hp = floorTo(gross * RATES.HP_RATE, 10);
  const ltc = floorTo(hp * RATES.LTC_RATE, 10);
  const ep = floorTo(gross * RATES.EP_RATE_EMPLOYEE, 10);
  const incomeTax = floorTo(lookupIncomeTaxBase(gross, dep) * wRatio, 10);
  const localTax = floorTo(incomeTax * RATES.LOCAL_TAX_RATE, 10);
  const total = np + hp + ltc + ep + incomeTax + localTax;
  return { np, hp, ltc, ep, incomeTax, localTax, total };
}

// 엑셀 H3:I38 이분탐색 35회를 그대로 이식. taxableNet(과세기준 네트)에서 세전 급여를 역산.
function solveGross(taxableNet, dep, wRatio) {
  let lo = taxableNet;
  let hi = taxableNet * 1.6;
  for (let i = 0; i < RATES.N_ITER; i++) {
    const mid = (lo + hi) / 2;
    const ded = computeDeductions(mid, dep, wRatio).total;
    if ((mid - ded) < taxableNet) {
      lo = mid;
    } else {
      hi = mid;
    }
  }
  return hi;
}

// 메인 계산 함수. input: { netPay, dependents, withholdingRatio, meal, car, childcare, dutyTravel }
function calculate(input) {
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

  const gross = solveGross(taxableNet, dep, wRatio);
  const ded = computeDeductions(gross, dep, wRatio);

  const grossMonthly = Math.round(gross);
  const grossAnnual = Math.round(gross * 12);

  // 사업자 부담: 국민연금/건강보험/장기요양은 근로자와 동일 요율이라 값도 동일, 고용보험만 별도 요율.
  const employerNp = ded.np;
  const employerHp = ded.hp;
  const employerLtc = ded.ltc;
  const employerEp = floorTo(gross * RATES.EP_RATE_EMPLOYER, 10);
  const employerTotal = employerNp + employerHp + employerLtc + employerEp;
  const employerCost = grossMonthly + employerTotal;

  const reconstructedNet = grossMonthly - ded.total + nonTaxableSum;
  const diff = reconstructedNet - netPay;

  return {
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
    return { netPay, dependents, withholdingRatio, meal, car, childcare, dutyTravel };
  }

  function render(result) {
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

  function onSubmit(e) {
    e.preventDefault();
    const input = readForm();
    if (!input.netPay || input.netPay <= 0) {
      window.alert('실수령 월급여를 입력해 주세요.');
      return;
    }
    const result = calculate(input);
    render(result);
  }

  document.addEventListener('DOMContentLoaded', () => {
    const form = document.getElementById('calcForm');
    if (form) form.addEventListener('submit', onSubmit);
  });
}
