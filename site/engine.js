// RaiseCode 2027 — Deterministic Salary Leverage & Archetype Engine
// Works in both Browser (window.RaiseCodeEngine) and Node.js (ESM/CJS export)

(function (root) {
  "use strict";

  const TRACKS = {
    engineering: {
      en: "Software / AI Engineering",
      ko: "소프트웨어 / AI 개발",
      p50Usd: [95000, 132000, 175000, 225000, 240000],
      p75Usd: [115000, 158000, 210000, 275000, 295000],
      p50Krw: [4800, 6800, 9200, 12500, 14000],
      p75Krw: [5800, 8200, 11200, 15500, 17500],
      demandBonus: 14
    },
    product: {
      en: "Product / UX Design",
      ko: "프로덕트 / UX 디자인",
      p50Usd: [85000, 118000, 156000, 198000, 218000],
      p75Usd: [102000, 142000, 188000, 240000, 265000],
      p50Krw: [4400, 6200, 8500, 11200, 12800],
      p75Krw: [5400, 7600, 10200, 13800, 15800],
      demandBonus: 11
    },
    data: {
      en: "Data / Analytics / ML",
      ko: "데이터 / 애널리틱스 / ML",
      p50Usd: [88000, 124000, 165000, 210000, 228000],
      p75Usd: [106000, 148000, 196000, 255000, 278000],
      p50Krw: [4600, 6500, 8800, 11800, 13200],
      p75Krw: [5600, 7900, 10800, 14500, 16500],
      demandBonus: 13
    },
    marketing: {
      en: "Marketing / Growth / Brand",
      ko: "마케팅 / 그로스 / 브랜드",
      p50Usd: [66000, 92000, 128000, 162000, 185000],
      p75Usd: [80000, 112000, 154000, 196000, 225000],
      p50Krw: [3800, 5200, 7200, 9500, 11200],
      p75Krw: [4600, 6400, 8800, 11600, 13800],
      demandBonus: 8
    },
    finance: {
      en: "Finance / Strategy / Consulting",
      ko: "재무 / 전략 / 컨설팅",
      p50Usd: [82000, 114000, 152000, 195000, 225000],
      p75Usd: [98000, 138000, 184000, 238000, 275000],
      p50Krw: [4600, 6600, 9000, 12000, 14200],
      p75Krw: [5600, 8000, 11000, 14800, 17800],
      demandBonus: 10
    },
    sales: {
      en: "Sales / BD / Account Exec",
      ko: "영업 / 사업개발 / B2B 세일즈",
      p50Usd: [74000, 108000, 148000, 188000, 215000],
      p75Usd: [92000, 134000, 185000, 235000, 270000],
      p50Krw: [4200, 6000, 8400, 11000, 13000],
      p75Krw: [5200, 7600, 10500, 14000, 16800],
      demandBonus: 12
    },
    ops: {
      en: "Operations / PMO / HR",
      ko: "운영 / PMO / HR",
      p50Usd: [64000, 88000, 118000, 148000, 172000],
      p75Usd: [78000, 106000, 142000, 178000, 208000],
      p50Krw: [3700, 5000, 6800, 8800, 10600],
      p75Krw: [4500, 6100, 8200, 10800, 13000],
      demandBonus: 7
    },
    other: {
      en: "Healthcare / Bio / Specialized",
      ko: "헬스케어 / 바이오 / 전문직",
      p50Usd: [76000, 106000, 142000, 182000, 208000],
      p75Usd: [92000, 128000, 172000, 222000, 255000],
      p50Krw: [4300, 6000, 8200, 10800, 12800],
      p75Krw: [5200, 7400, 10000, 13400, 15800],
      demandBonus: 9
    }
  };

  const MARKET_MULTIPLIERS = {
    tier1: { mult: 1.15, en: "Tier-1 Hub (SF / NYC / London / Seoul Gangnam)", ko: "1티어 핵심 거점 (강남·판교·여의도 / SF·NYC)" },
    tier2: { mult: 1.0, en: "Tier-2 Major Metro / Hybrid", ko: "수도권·주요 대도시 / 하이브리드" },
    tier3: { mult: 0.86, en: "Regional / Fully Remote Band", ko: "지방 거점 / 글로벌 리모트 밴드" }
  };

  const ARCHETYPES = {
    "flight-risk": {
      id: "flight-risk",
      code: "RC-01",
      en: {
        name: "The Prime Flight Risk",
        tagline: "External market demand outruns your current pay band.",
        summary: "Recruiters already know your replacement cost is 15-25% higher than what your current employer budgets for loyalty. Silence subsidizes their margin.",
        mistake: "Waiting for an annual 3% merit cycle without surfacing market calibration.",
        move: "Run a calm 21-day market calibration conversation anchored on replacement cost, not personal need.",
        opener: (askPct, gapStr) =>
          `"Before 2027 budgets lock, I'd like to align my compensation with the scope I've taken on this year. Based on current market benchmarks and the ${gapStr} gap against peer roles, I'm targeting a +${askPct}% adjustment to keep building long-term here."`
      },
      ko: {
        name: "이직 0순위 핵심 인재",
        tagline: "외부 시장 몸값이 현재 사내 연봉 밴드를 이미 앞질렀습니다.",
        summary: "채용 시장 기준 대체 비용이 현재 연봉보다 15~25% 높게 형성된 구간입니다. 가만히 있으면 충성도가 곧 회사의 마진으로 흡수됩니다.",
        mistake: "시장 시세 근거 없이 매년 관행적인 3~4% 일괄 인상만 기다리는 것.",
        move: "감정적 호소 대신 '대체 비용 및 2027 핵심 과제 기여'를 근거로 21일 사전 정렬 미팅을 여세요.",
        opener: (askPct, gapStr) =>
          `"2027년 예산 확정 전에 올해 확대된 역할과 성과에 맞춰 보상 밴드를 한번 점검하고 싶습니다. 최근 시장 기준 대비 약 ${gapStr} 수준의 격차가 확인되어, 팀에 장기적으로 집중할 수 있도록 +${askPct}% 조정을 제안드립니다."`
      }
    },
    "rainmaker": {
      id: "rainmaker",
      code: "RC-02",
      en: {
        name: "The Unbilled Rainmaker",
        tagline: "You generate measurable revenue or savings—yet price yourself like overhead.",
        summary: "Your work moves P&L directly, which gives you the cleanest negotiation anchor in business: a quantified ROI multiple your manager can forward straight to Finance.",
        mistake: "Listing tasks and hours instead of attaching dollar/KRW impact to 3 headline wins.",
        move: "Lead with a 1-page Impact Memo showing 5x-10x ROI between your ask and your 2026 output.",
        opener: (askPct, gapStr) =>
          `"Over the past two quarters, the initiatives I led delivered measurable bottom-line impact well above my current band. To reflect that ROI—and close the roughly ${gapStr} market gap—I'm proposing a +${askPct}% compensation reset for 2027."`
      },
      ko: {
        name: "성과 미정산 해결사",
        tagline: "매출과 비용 절감을 직접 만들면서 보상은 일반 운영직처럼 받고 있습니다.",
        summary: "숫자로 증명되는 P&L 기여도가 있어 경영진·재무팀을 설득할 가장 강력한 ROI 명분을 쥔 유형입니다.",
        mistake: "성과 금액이 아니라 '열심히 일한 업무 목록'만 나열해 협상력을 스스로 깎는 것.",
        move: "요구 인상액 대비 5~10배 ROI를 한눈에 보여주는 1페이지 성과 메모를 먼저 공유하세요.",
        opener: (askPct, gapStr) =>
          `"올해 주도한 프로젝트들이 매출·비용 측면에서 기존 직무 기대치를 크게 상회했습니다. 기여 ROI와 시장 대비 약 ${gapStr}의 보상 격차를 반영해 2027년 +${askPct}% 연봉 조정을 요청드리고자 합니다."`
      }
    },
    "silent-backbone": {
      id: "silent-backbone",
      code: "RC-03",
      en: {
        name: "The Silent Backbone",
        tagline: "Critical operations break without you, but your pay hasn't moved.",
        summary: "High team dependency paired with an overdue raise creates silent resentment—and high hidden leverage. Managers rarely fix pay until visibility forces the math.",
        mistake: "Assuming your manager remembers every fire you quietly extinguished all year.",
        move: "Document ownership continuity risk diplomatically and schedule a dedicated comp review 3 weeks before cycle lock.",
        opener: (askPct, gapStr) =>
          `"Because I've owned the core systems and escalations this year, I want to make sure my 2027 role and compensation stay aligned. Current benchmarks put my scope roughly ${gapStr} ahead of my pay, so I'd like to discuss a +${askPct}% adjustment."`
      },
      ko: {
        name: "침묵의 대들보",
        tagline: "당신이 빠지면 팀 핵심 업무가 멈추는데, 연봉만 제자리입니다.",
        summary: "높은 조직 의존도와 장기간 동결된 보상이 겹친 구간입니다. 숨겨진 협상력은 매우 크지만 가시화가 부족해 손해를 보고 있습니다.",
        mistake: "조용히 해결한 장애와 핵심 기여를 리더가 알아서 기억해 줄 거라 믿는 것.",
        move: "핵심 시스템·업무 오너십을 문서화하고, 연봉 테이블 확정 3주 전에 별도 보상 면담을 요청하세요.",
        opener: (askPct, gapStr) =>
          `"올해 팀의 핵심 운영과 이슈 대응을 안정적으로 책임져 온 만큼, 2027년 보상도 실제 역할에 맞게 정렬되길 바랍니다. 시장 기준 대비 약 ${gapStr} 격차가 있어 +${askPct}% 인상을 논의드리고 싶습니다."`
      }
    },
    "quiet-giant": {
      id: "quiet-giant",
      code: "RC-04",
      en: {
        name: "The Quiet Giant",
        tagline: "Substantially below market p50 with deep unrealized upside.",
        summary: "Every year spent 15%+ below market compounds into tens of thousands in lost lifetime wealth—because future percentage raises stack on an artificially low base.",
        mistake: "Asking for a timid 5% bump when you need a structural market re-anchoring.",
        move: "Frame the ask as a 'market re-benchmarking' rather than a routine merit increase, and open 2 discreet external loops as insurance.",
        opener: (askPct, gapStr) =>
          `"I value the work we're building here, and I want to solve a structural gap before 2027 starts: my current base sits roughly ${gapStr} below market median for this level. Can we map a +${askPct}% market realignment?"`
      },
      ko: {
        name: "조용한 거인",
        tagline: "시장 중위값(p50)보다 크게 저평가된 채 복리 손실이 누적 중입니다.",
        summary: "시장 대비 15% 이상 낮은 기준 연봉에 머물면, 이후의 모든 인상률이 낮은 바닥 위에서 계산되어 5년간 수천만 원의 복리 손실이 발생합니다.",
        mistake: "구조적 저평가 상태에서 소심하게 5% 인상만 요청해 격차를 고착화하는 것.",
        move: "일반 성과 인상이 아닌 '시장 기준 재정렬(Re-benchmarking)'로 프레임을 바꾸고, 외부 오퍼 파이프라인을 조용히 병행하세요.",
        opener: (askPct, gapStr) =>
          `"팀과 계속 성장하고 싶기에 2027년 시작 전 구조적 보상 격차를 풀고 싶습니다. 현재 연봉이 동일 연차 시장 중위값 대비 약 ${gapStr} 낮아, +${askPct}% 수준의 시장 재정렬을 논의할 수 있을까요?"`
      }
    },
    "over-titled": {
      id: "over-titled",
      code: "RC-05",
      en: {
        name: "The Over-Titled Underpaid",
        tagline: "Senior title and leadership scope—stuck on mid-level compensation.",
        summary: "Title inflation is the oldest retention discount in corporate finance. Your senior scope gives you clear comparability to higher external bands.",
        mistake: "Accepting another prestigious title change without an immediate cash or equity floor.",
        move: "Tie your title's explicit job rubric to external p50/p75 salary bands and refuse 'deferred promise' promotions.",
        opener: (askPct, gapStr) =>
          `"My title and responsibilities moved up significantly, yet my compensation still sits roughly ${gapStr} behind external benchmarks for this level. I'd like to align base pay by +${askPct}% alongside our 2027 roadmap."`
      },
      ko: {
        name: "직함만 높은 저평가",
        tagline: "시니어·리드급 책임과 직함을 맡았지만 보상은 주니어·미드레벨에 머물러 있습니다.",
        summary: "연봉 대신 직함만 먼저 올려주는 것은 가장 흔한 인건비 절감 패턴입니다. 이미 수행 중인 상위 역할 자체가 가장 강력한 협상 무기입니다.",
        mistake: "현금·스톡옵션 하한선 없이 '다음 분기에 맞춰줄게'라는 구두 약속만 수용하는 것.",
        move: "현재 직함의 대외 시장 밴드(p50~p75)를 직접 대조해, 역할과 현금 보상의 동시 정렬을 요구하세요.",
        opener: (askPct, gapStr) =>
          `"맡고 있는 직책과 의사결정 범위는 이미 상위 레벨인데, 보상은 동일 직군 시장 기준 대비 약 ${gapStr} 낮습니다. 2027년 로드맵 실행에 맞춰 +${askPct}% 기본급 재정렬을 제안드립니다."`
      }
    },
    "golden-handcuff": {
      id: "golden-handcuff",
      code: "RC-06",
      en: {
        name: "The Golden Handcuff",
        tagline: "Already near or above market p50—now optimize total comp & leverage.",
        summary: "You are not deeply underpaid on base, which means naive cash-only pushes hit band ceilings fast. Your highest ROI sits in bonus targets, equity refreshers, scope, and flexibility.",
        mistake: "Pushing only on base salary where HR bands are rigid, leaving $10k-$30k in variable/equity value untouched.",
        move: "Negotiate a multi-lever package: top-of-band + performance bonus kicker + equity refresh + flexible/remote terms.",
        opener: (askPct, gapStr) =>
          `"I appreciate where my base currently stands. Looking toward 2027 high-impact goals, I'd like to discuss expanding total compensation—targeting roughly +${askPct}% via base calibration, bonus upside, or an equity refresh."`
      },
      ko: {
        name: "황금 수갑 전략가",
        tagline: "기본급은 이미 시장 상위권—이제 총보상(TC)과 조건을 설계할 차례입니다.",
        summary: "기본급 밴드 상단에 근접해 단순 인상 요구는 HR 규정에 막히기 쉽습니다. 성과급 비율, 스톡/RSU 리프레시, 유연근무에서 가장 큰 실익이 나옵니다.",
        mistake: "밴드 상한에 막힌 기본급만 고집하다가 성과급·스톡·리모트 조건의 큰 가치를 놓치는 것.",
        move: "기본급 소폭 조정 + 성과급 캡 상향 + 사이닝/리프레시 보너스 조합 패키지로 협상 테이블을 넓히세요.",
        opener: (askPct, gapStr) =>
          `"현재 기본급 처우에 감사드립니다. 2027년 더 큰 목표를 책임지는 만큼, 기본급 조정과 성과급·인센티브 확대를 포함해 총보상 기준 약 +${askPct}% 업사이드를 함께 설계해 보고 싶습니다."`
      }
    },
    "early-rocket": {
      id: "early-rocket",
      code: "RC-07",
      en: {
        name: "The Early Rocket",
        tagline: "Your skill velocity outgrew your initial entry offer within 12-24 months.",
        summary: "Early-career hires suffer the steepest 'anchor penalty' when companies treat them by their hiring band rather than current output. Re-leveling beats waiting for 4% steps.",
        mistake: "Thinking you lack seniority to negotiate, when fast learners have the highest growth delta.",
        move: "Ask explicitly for a level/band re-evaluation tied to 2027 deliverables and measurable ownership milestones.",
        opener: (askPct, gapStr) =>
          `"Since joining, my output has expanded into next-level ownership ahead of schedule. To reflect that trajectory and close the ${gapStr} band gap, I'd like to discuss a +${askPct}% re-leveling adjustment for 2027."`
      },
      ko: {
        name: "초고속 성장주",
        tagline: "실력 성장 속도가 입사 당시 초봉 밴드를 이미 한참 뛰어넘었습니다.",
        summary: "커리어 초반에는 입사 시점의 낮은 연봉이 앵커로 굳어지기 쉽습니다. 4% 정기 인상으로는 절대 따라잡을 수 없는 레벨업 구간입니다.",
        mistake: "연차가 낮다는 이유로 협상을 미루고 저평가 앵커를 방치하는 것.",
        move: "단순 인상이 아니라 상위 레벨 재평가(Re-leveling)와 6개월 마일스톤 연동 조정을 요청하세요.",
        opener: (askPct, gapStr) =>
          `"입사 이후 담당 업무와 성과 범위가 초기 직무 기준을 빠르게 넘어섰습니다. 현재 역할 기준 시장 격차(${gapStr})를 반영해 2027년 +${askPct}% 레벨 재조정을 논의드리고 싶습니다."`
      }
    },
    "leverage-architect": {
      id: "leverage-architect",
      code: "RC-08",
      en: {
        name: "The Leverage Architect",
        tagline: "Balanced position with high execution readiness—win on timing & framing.",
        summary: "You have solid leverage signals and a clear target window. The difference between a standard 3% bump and a 10-15% win now comes down to starting 30 days early with crisp numbers.",
        mistake: "Bringing up compensation for the first time inside the final review meeting—after budgets are already locked.",
        move: "Deploy the 30-day pre-review cadence: Brag-Doc summary Day 1, calibration ask Day 10, written counter/package Day 21.",
        opener: (askPct, gapStr) =>
          `"Ahead of 2027 planning, I've summarized the core metrics I moved this year. Given current market data (${gapStr} benchmark spread) and my upcoming scope, I'd like to align on a +${askPct}% package adjustment."`
      },
      ko: {
        name: "레버리지 설계자",
        tagline: "협상 재료와 포지션이 균형 잡힌 상태—타이밍과 프레이밍이 승부를 가릅니다.",
        summary: "협상 기반이 탄탄해 3% 일반 인상과 10~15% 도약의 차이는 오직 '예산 확정 30일 전 선제 착수'와 문서화에서 갈립니다.",
        mistake: "이미 예산이 잠긴 최종 연봉 통보 자리에서 뒤늦게 인상을 꺼내는 것.",
        move: "30일 사전 캠페인(Day 1 성과 요약 → Day 10 기준 정렬 → Day 21 패키지 확정)을 그대로 실행하세요.",
        opener: (askPct, gapStr) =>
          `"2027년 계획 확정 전에 올해 핵심 성과 지표를 정리해 공유드립니다. 시장 벤치마크(${gapStr} 격차)와 내년 확장 역할을 고려해 +${askPct}% 보상 조정을 사전 논의하고 싶습니다."`
      }
    }
  };

  function clamp(n, lo, hi) {
    return Math.max(lo, Math.min(hi, n));
  }

  function formatMoney(amount, currency) {
    const abs = Math.round(Math.abs(amount));
    if (currency === "KRW") {
      const sign = amount < 0 ? "-" : "";
      return `${sign}${abs.toLocaleString("ko-KR")}만원`;
    }
    const sign = amount < 0 ? "-" : "";
    return `${sign}$${abs.toLocaleString("en-US")}`;
  }

  function evaluate(input) {
    const currency = input.currency === "KRW" ? "KRW" : "USD";
    const trackKey = TRACKS[input.track] ? input.track : "engineering";
    const levelIdx = clamp(parseInt(input.level, 10) || 0, 0, 4);
    const tierKey = MARKET_MULTIPLIERS[input.tier] ? input.tier : "tier2";
    const monthsSinceRaise = clamp(parseInt(input.monthsSinceRaise, 10) || 12, 0, 60);

    const rawPay = Number(input.currentPay);
    const minValidPay = currency === "KRW" ? 1500 : 20000;
    const currentPay = Number.isFinite(rawPay) && rawPay > 0 ? Math.max(rawPay, minValidPay) : (currency === "KRW" ? 6000 : 110000);

    const signals = {
      quantifiedWin: Boolean(input.quantifiedWin),
      teamDependency: Boolean(input.teamDependency),
      externalDemand: Boolean(input.externalDemand),
      scarceSkill: Boolean(input.scarceSkill)
    };

    const track = TRACKS[trackKey];
    const mult = MARKET_MULTIPLIERS[tierKey].mult;

    const baseP50 = currency === "KRW" ? track.p50Krw[levelIdx] : track.p50Usd[levelIdx];
    const baseP75 = currency === "KRW" ? track.p75Krw[levelIdx] : track.p75Usd[levelIdx];

    const marketP50 = Math.round(baseP50 * mult);
    const marketP75 = Math.round(baseP75 * mult);

    const signalCount = Object.values(signals).filter(Boolean).length;
    const targetBenchmark = signalCount >= 3 ? Math.round(marketP50 + (marketP75 - marketP50) * 0.65)
      : signalCount >= 1 ? Math.round(marketP50 + (marketP75 - marketP50) * 0.30)
      : marketP50;

    const gapAmount = Math.max(0, targetBenchmark - currentPay);
    const gapPct = Math.round((gapAmount / currentPay) * 100);
    const marketPositionPct = Math.round((currentPay / marketP50) * 100);

    // 5-year compounding loss (assuming 4% annual raises stacking on lost base + 5% opportunity value)
    let fiveYearLoss = 0;
    for (let y = 0; y < 5; y++) {
      fiveYearLoss += gapAmount * Math.pow(1.04, y) * Math.pow(1.05, 4 - y);
    }
    fiveYearLoss = Math.round(fiveYearLoss);

    // Leverage score (0-100)
    let score = 34 + track.demandBonus;
    if (signals.quantifiedWin) score += 14;
    if (signals.teamDependency) score += 11;
    if (signals.externalDemand) score += 14;
    if (signals.scarceSkill) score += 10;
    if (monthsSinceRaise >= 18) score += 6;
    else if (monthsSinceRaise >= 12) score += 3;
    if (gapPct >= 15) score += 5;
    else if (gapPct >= 8) score += 3;
    score = clamp(Math.round(score), 22, 98);

    // Realistic raise target range (%)
    const askLow = clamp(Math.max(6, Math.round(gapPct * 0.72) + (signals.externalDemand ? 3 : 1)), 5, 24);
    const askHigh = clamp(Math.max(askLow + 4, Math.round(gapPct * 1.12) + (signalCount >= 3 ? 4 : 2)), 9, 32);

    // Archetype classification (deterministic, covers all 8 cleanly)
    let archetypeId = "leverage-architect";
    if (currentPay >= marketP50 * 1.06 && gapPct <= 6) {
      archetypeId = "golden-handcuff";
    } else if (signals.externalDemand && signals.scarceSkill && score >= 76) {
      archetypeId = "flight-risk";
    } else if (signals.quantifiedWin && gapPct >= 8 && !signals.teamDependency) {
      archetypeId = "rainmaker";
    } else if (levelIdx === 0 && (gapPct >= 8 || signalCount >= 2)) {
      archetypeId = "early-rocket";
    } else if (levelIdx >= 3 && gapPct >= 10) {
      archetypeId = "over-titled";
    } else if (signals.teamDependency && monthsSinceRaise >= 13) {
      archetypeId = "silent-backbone";
    } else if (gapPct >= 16) {
      archetypeId = "quiet-giant";
    } else if (signals.quantifiedWin && score >= 68) {
      archetypeId = "rainmaker";
    }

    const archetype = ARCHETYPES[archetypeId];
    const gapLabelEn = gapAmount > 0 ? formatMoney(gapAmount, currency) : `${askLow}%–${askHigh}% upside`;
    const gapLabelKo = gapAmount > 0 ? formatMoney(gapAmount, currency) : `+${askLow}~${askHigh}% 업사이드`;

    return {
      currency,
      trackKey,
      levelIdx,
      tierKey,
      monthsSinceRaise,
      currentPay,
      marketP50,
      marketP75,
      targetBenchmark,
      gapAmount,
      gapPct,
      marketPositionPct,
      fiveYearLoss,
      score,
      askLow,
      askHigh,
      signals,
      archetypeId,
      archetypeCode: archetype.code,
      en: {
        name: archetype.en.name,
        tagline: archetype.en.tagline,
        summary: archetype.en.summary,
        mistake: archetype.en.mistake,
        move: archetype.en.move,
        opener: archetype.en.opener(Math.round((askLow + askHigh) / 2), gapLabelEn),
        gapFormatted: formatMoney(gapAmount, currency),
        fiveYearFormatted: formatMoney(fiveYearLoss, currency),
        p50Formatted: formatMoney(marketP50, currency),
        p75Formatted: formatMoney(marketP75, currency),
        currentFormatted: formatMoney(currentPay, currency)
      },
      ko: {
        name: archetype.ko.name,
        tagline: archetype.ko.tagline,
        summary: archetype.ko.summary,
        mistake: archetype.ko.mistake,
        move: archetype.ko.move,
        opener: archetype.ko.opener(Math.round((askLow + askHigh) / 2), gapLabelKo),
        gapFormatted: formatMoney(gapAmount, currency),
        fiveYearFormatted: formatMoney(fiveYearLoss, currency),
        p50Formatted: formatMoney(marketP50, currency),
        p75Formatted: formatMoney(marketP75, currency),
        currentFormatted: formatMoney(currentPay, currency)
      }
    };
  }

  function encodeShareParams(result) {
    const params = new URLSearchParams({
      ref: result.archetypeId,
      s: String(result.score),
      g: String(result.gapPct),
      a: `${result.askLow}-${result.askHigh}`
    });
    return params.toString();
  }

  function parseShareParams(queryString) {
    const params = new URLSearchParams(queryString || "");
    const ref = params.get("ref");
    if (!ref || !ARCHETYPES[ref]) return null;
    const score = clamp(parseInt(params.get("s"), 10) || 70, 20, 99);
    const gapPct = clamp(parseInt(params.get("g"), 10) || 12, 0, 80);
    return {
      archetypeId: ref,
      code: ARCHETYPES[ref].code,
      enName: ARCHETYPES[ref].en.name,
      koName: ARCHETYPES[ref].ko.name,
      score,
      gapPct
    };
  }

  const api = {
    TRACKS,
    MARKET_MULTIPLIERS,
    ARCHETYPES,
    evaluate,
    formatMoney,
    encodeShareParams,
    parseShareParams
  };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    root.RaiseCodeEngine = api;
  }
})(typeof window !== "undefined" ? window : globalThis);
