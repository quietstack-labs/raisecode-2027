#!/usr/bin/env python3
"""
RaiseCode 2027 — Full Builder
Builds:
  1. Bilingual (EN/KO) viral web app (site/) with Swiss-editorial private-banking aesthetic
  2. Deterministic compensation & leverage engine (site/engine.js)
  3. 9:16 & 16:9 Canvas PNG shareable card generator (privacy-masked by default)
  4. Sellable digital bundle (release/raisecode-2027-v1.0.zip):
     - RaiseCode_2027_Negotiation_Playbook.pdf (editorial multi-page playbook)
     - RaiseCode_2027_QuickStart_CheatSheet.pdf (1-page desk card)
     - RaiseCode_2027_Comp_Calculator.xlsx (4-sheet formula workbook)
     - RaiseCode_2027_48_Scripts_Notion.csv (48 copy-paste EN/KO scripts)
  5. Gumroad cover (1280x720) & thumbnail (600x600) + LISTING.md
  6. Node.js & Python verification test suites
"""
import csv
import json
import os
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

ROOT = Path(__file__).resolve().parent
SITE_DIR = ROOT / "site"
RELEASE_DIR = ROOT / "release"
IMAGES_DIR = ROOT / "images"
TESTS_DIR = ROOT / "tests"
WORKFLOW_DIR = ROOT / ".github" / "workflows"

for d in (SITE_DIR, RELEASE_DIR, IMAGES_DIR, TESTS_DIR, WORKFLOW_DIR):
    d.mkdir(parents=True, exist_ok=True)


# ---------------------------------------------------------------------------
# 1. WEB APP FILES (Swiss-editorial private-banking aesthetic, zero AI slop)
# ---------------------------------------------------------------------------

CONFIG_JS = r"""// RaiseCode 2027 — Configuration
window.RAISECODE_CONFIG = {
  productName: "RaiseCode 2027",
  priceUsd: 12,
  cyberPriceUsd: 7.20,
  offerCode: "CYBER40",
  buyUrl: "https://playmaster72.gumroad.com/l/raisecode-2027?offer_code=CYBER40",
  directBuyUrl: "https://playmaster72.gumroad.com/l/raisecode-2027",
  siteUrl: "https://quietstack-labs.github.io/raisecode-2027/",
  crossLinks: {
    fatecard: "https://quietstack-labs.github.io/fatecard-2027/",
    lovecode: "https://quietstack-labs.github.io/lovecode-2027/",
    planner: "https://quietstack-labs.github.io/planner-2027/"
  }
};
"""

ENGINE_JS = r"""// RaiseCode 2027 — Deterministic Salary Leverage & Archetype Engine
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
"""

STYLES_CSS = r"""/* RaiseCode 2027 — Swiss Private-Banking Editorial System
   Palette: Warm Alabaster #F7F4ED | Deep Ink #141413 | Oxblood Vermilion #A63429 | Burnished Brass #9E7B2F
   Zero neon slop, zero generic gradients — tactile hairline editorial authority. */

:root {
  --bg: #F7F4ED;
  --surface: #FDFBF7;
  --surface-alt: #EFEAE0;
  --ink: #141413;
  --ink-muted: #57534B;
  --rule: #D6CFC2;
  --rule-strong: #141413;
  --accent: #A63429;
  --accent-hover: #87261D;
  --brass: #9E7B2F;
  --green: #1E5A3E;
  --radius: 4px;
  --font-serif: "Fraunces", "Georgia", "Times New Roman", "Batang", serif;
  --font-sans: "Instrument Sans", -apple-system, BlinkMacSystemFont, "Pretendard", "Apple SD Gothic Neo", "Malgun Gothic", sans-serif;
  --font-mono: "IBM Plex Mono", ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
}

*, *::before, *::after { box-sizing: border-box; }

html, body {
  margin: 0;
  padding: 0;
  background: var(--bg);
  color: var(--ink);
  font-family: var(--font-sans);
  font-size: 16px;
  line-height: 1.55;
  -webkit-font-smoothing: antialiased;
}

.wrap {
  max-width: 1080px;
  margin: 0 auto;
  padding: 0 22px;
}

/* Top Edition Bar */
.masthead {
  border-bottom: 2px solid var(--rule-strong);
  padding: 16px 0 14px;
  background: var(--bg);
  position: sticky;
  top: 0;
  z-index: 40;
}

.masthead-inner {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  flex-wrap: wrap;
}

.brand {
  display: flex;
  align-items: baseline;
  gap: 12px;
  text-decoration: none;
  color: var(--ink);
}

.brand-mark {
  font-family: var(--font-serif);
  font-size: 24px;
  font-weight: 700;
  letter-spacing: -0.02em;
}

.brand-tag {
  font-family: var(--font-mono);
  font-size: 11px;
  text-transform: uppercase;
  letter-spacing: 0.12em;
  color: var(--accent);
  border-left: 1px solid var(--rule);
  padding-left: 12px;
}

.controls-top {
  display: flex;
  align-items: center;
  gap: 10px;
}

.lang-switch {
  display: inline-flex;
  border: 1px solid var(--ink);
  border-radius: var(--radius);
  overflow: hidden;
  background: var(--surface);
}

.lang-btn {
  border: 0;
  background: transparent;
  color: var(--ink);
  font-family: var(--font-mono);
  font-size: 12px;
  padding: 6px 11px;
  cursor: pointer;
  letter-spacing: 0.04em;
  transition: background 140ms ease, color 140ms ease;
}

.lang-btn.active {
  background: var(--ink);
  color: var(--bg);
}

/* Peer Banner */
.peer-banner {
  background: var(--ink);
  color: var(--bg);
  padding: 10px 0;
  font-family: var(--font-mono);
  font-size: 12.5px;
  letter-spacing: 0.02em;
}

.peer-banner-inner {
  display: flex;
  justify-content: space-between;
  align-items: center;
  gap: 12px;
  flex-wrap: wrap;
}

.peer-banner strong {
  color: #E7C986;
}

/* Hero Section */
.hero {
  padding: 44px 0 32px;
  border-bottom: 1px solid var(--rule);
}

.kicker {
  font-family: var(--font-mono);
  font-size: 11.5px;
  text-transform: uppercase;
  letter-spacing: 0.14em;
  color: var(--accent);
  margin: 0 0 12px;
  display: flex;
  align-items: center;
  gap: 10px;
}

.kicker::before {
  content: "";
  width: 24px;
  height: 1px;
  background: var(--accent);
  display: inline-block;
}

.hero-grid {
  display: grid;
  grid-template-columns: 1.35fr 0.85fr;
  gap: 36px;
  align-items: end;
}

h1 {
  font-family: var(--font-serif);
  font-size: clamp(32px, 4.6vw, 54px);
  line-height: 1.07;
  letter-spacing: -0.025em;
  font-weight: 700;
  margin: 0 0 16px;
}

.hero-sub {
  font-size: 17px;
  color: var(--ink-muted);
  margin: 0;
  max-width: 58ch;
}

.hero-ledger {
  border: 1px solid var(--rule-strong);
  background: var(--surface);
  padding: 18px 20px;
  border-radius: var(--radius);
}

.ledger-row {
  display: flex;
  justify-content: space-between;
  align-items: baseline;
  padding: 7px 0;
  border-bottom: 1px dashed var(--rule);
  font-size: 13.5px;
}

.ledger-row:last-child { border-bottom: 0; }
.ledger-row span:first-child { color: var(--ink-muted); }
.ledger-row strong {
  font-family: var(--font-mono);
  font-weight: 600;
  color: var(--ink);
}
.ledger-row strong.accent { color: var(--accent); }

/* Main 2-Column Workspace */
.workspace {
  display: grid;
  grid-template-columns: 1fr 1.12fr;
  gap: 30px;
  padding: 34px 0 48px;
  align-items: start;
}

.panel {
  background: var(--surface);
  border: 1px solid var(--rule);
  border-top: 3px solid var(--ink);
  border-radius: var(--radius);
  padding: 26px;
}

.panel-header {
  display: flex;
  justify-content: space-between;
  align-items: baseline;
  border-bottom: 1px solid var(--rule);
  padding-bottom: 12px;
  margin-bottom: 20px;
}

.panel-title {
  font-family: var(--font-serif);
  font-size: 21px;
  font-weight: 700;
  margin: 0;
}

.panel-step {
  font-family: var(--font-mono);
  font-size: 11px;
  text-transform: uppercase;
  letter-spacing: 0.1em;
  color: var(--ink-muted);
}

/* Form Elements */
.field {
  margin-bottom: 16px;
}

.field label {
  display: block;
  font-size: 12.5px;
  font-weight: 600;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: var(--ink);
  margin-bottom: 6px;
}

.field select,
.field input[type="number"] {
  width: 100%;
  padding: 11px 13px;
  font-family: var(--font-sans);
  font-size: 15px;
  color: var(--ink);
  background: var(--bg);
  border: 1px solid var(--rule);
  border-radius: var(--radius);
  outline: none;
  transition: border-color 140ms ease;
}

.field select:focus,
.field input[type="number"]:focus {
  border-color: var(--ink);
  background: #FFFFFF;
}

.field-row {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 12px;
}

.currency-tabs {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 8px;
  margin-bottom: 16px;
}

.currency-tab {
  border: 1px solid var(--rule);
  background: var(--bg);
  color: var(--ink-muted);
  padding: 9px 10px;
  font-family: var(--font-mono);
  font-size: 12.5px;
  border-radius: var(--radius);
  cursor: pointer;
  transition: all 140ms ease;
}

.currency-tab.active {
  border-color: var(--ink);
  background: var(--ink);
  color: var(--bg);
  font-weight: 600;
}

.signals-grid {
  display: grid;
  gap: 8px;
  margin-top: 8px;
}

.signal-item {
  display: flex;
  align-items: flex-start;
  gap: 10px;
  padding: 10px 12px;
  border: 1px solid var(--rule);
  border-radius: var(--radius);
  background: var(--bg);
  cursor: pointer;
  transition: border-color 140ms ease, background 140ms ease;
}

.signal-item:hover {
  border-color: var(--ink);
}

.signal-item input {
  margin-top: 3px;
  accent-color: var(--accent);
  width: 16px;
  height: 16px;
  flex-shrink: 0;
}

.signal-text strong {
  display: block;
  font-size: 13.5px;
  color: var(--ink);
}

.signal-text span {
  display: block;
  font-size: 12px;
  color: var(--ink-muted);
}

.btn-primary {
  width: 100%;
  padding: 14px 18px;
  border: 1px solid var(--accent);
  background: var(--accent);
  color: #FDFBF7;
  font-family: var(--font-sans);
  font-size: 15px;
  font-weight: 700;
  letter-spacing: 0.02em;
  border-radius: var(--radius);
  cursor: pointer;
  margin-top: 12px;
  transition: background 150ms ease, transform 120ms ease;
}

.btn-primary:hover { background: var(--accent-hover); }
.btn-primary:active { transform: translateY(1px); }

/* Dossier Result Panel */
.dossier {
  border-top: 3px solid var(--accent);
}

.dossier-meta {
  display: flex;
  justify-content: space-between;
  align-items: center;
  font-family: var(--font-mono);
  font-size: 11px;
  text-transform: uppercase;
  letter-spacing: 0.12em;
  color: var(--ink-muted);
  margin-bottom: 8px;
}

.archetype-code {
  color: var(--accent);
  font-weight: 600;
}

.archetype-name {
  font-family: var(--font-serif);
  font-size: clamp(26px, 3vw, 34px);
  line-height: 1.12;
  margin: 0 0 8px;
  letter-spacing: -0.02em;
}

.archetype-tagline {
  color: var(--ink-muted);
  font-size: 15px;
  margin: 0 0 20px;
}

.kpi-strip {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  border-top: 1px solid var(--rule-strong);
  border-bottom: 1px solid var(--rule-strong);
  margin-bottom: 20px;
}

.kpi-cell {
  padding: 14px 12px 14px 0;
  border-right: 1px solid var(--rule);
  padding-left: 12px;
}

.kpi-cell:first-child { padding-left: 0; }
.kpi-cell:last-child { border-right: 0; }

.kpi-label {
  font-family: var(--font-mono);
  font-size: 10.5px;
  text-transform: uppercase;
  letter-spacing: 0.08em;
  color: var(--ink-muted);
  margin-bottom: 4px;
}

.kpi-value {
  font-family: var(--font-mono);
  font-size: 21px;
  font-weight: 700;
  color: var(--ink);
  font-variant-numeric: tabular-nums;
}

.kpi-value.accent { color: var(--accent); }
.kpi-value.green { color: var(--green); }

.kpi-sub {
  font-size: 11.5px;
  color: var(--ink-muted);
  margin-top: 2px;
}

/* Band Meter */
.band-box {
  background: var(--bg);
  border: 1px solid var(--rule);
  border-radius: var(--radius);
  padding: 14px 16px;
  margin-bottom: 18px;
}

.band-head {
  display: flex;
  justify-content: space-between;
  font-family: var(--font-mono);
  font-size: 11.5px;
  margin-bottom: 8px;
  color: var(--ink-muted);
}

.band-track {
  position: relative;
  height: 10px;
  background: var(--surface-alt);
  border: 1px solid var(--rule);
  border-radius: 2px;
  overflow: hidden;
}

.band-fill {
  height: 100%;
  background: var(--ink);
  transition: width 260ms ease;
}

.band-fill.underpaid { background: var(--accent); }

.diagnosis-list {
  display: grid;
  gap: 10px;
  margin-bottom: 20px;
}

.diag-item {
  border-left: 2px solid var(--rule-strong);
  padding-left: 12px;
  font-size: 14px;
}

.diag-item.warn { border-left-color: var(--accent); }
.diag-item.action { border-left-color: var(--green); }

.diag-label {
  font-family: var(--font-mono);
  font-size: 10.5px;
  text-transform: uppercase;
  letter-spacing: 0.1em;
  color: var(--ink-muted);
  display: block;
  margin-bottom: 2px;
}

/* Free Teaser Script */
.script-box {
  background: var(--surface-alt);
  border: 1px solid var(--rule);
  border-radius: var(--radius);
  padding: 16px;
  margin-bottom: 18px;
}

.script-head {
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 8px;
}

.script-head span {
  font-family: var(--font-mono);
  font-size: 11px;
  text-transform: uppercase;
  letter-spacing: 0.08em;
  color: var(--ink);
  font-weight: 600;
}

.script-quote {
  font-family: var(--font-serif);
  font-size: 15.5px;
  line-height: 1.55;
  color: var(--ink);
  margin: 0;
}

/* Share & Card Export Bar */
.share-box {
  border-top: 1px solid var(--rule);
  padding-top: 16px;
}

.privacy-toggle {
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: 12.5px;
  color: var(--ink-muted);
  margin-bottom: 12px;
  cursor: pointer;
}

.privacy-toggle input { accent-color: var(--ink); }

.btn-row {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 8px;
}

.btn-secondary {
  padding: 10px 10px;
  border: 1px solid var(--ink);
  background: var(--surface);
  color: var(--ink);
  font-family: var(--font-mono);
  font-size: 11.5px;
  font-weight: 600;
  border-radius: var(--radius);
  cursor: pointer;
  text-align: center;
  transition: background 140ms ease, color 140ms ease;
}

.btn-secondary:hover {
  background: var(--ink);
  color: var(--bg);
}

.copy-toast {
  font-family: var(--font-mono);
  font-size: 11.5px;
  color: var(--green);
  margin-top: 8px;
  min-height: 18px;
}

/* Upsell Offer Block */
.offer {
  border-top: 2px solid var(--rule-strong);
  border-bottom: 2px solid var(--rule-strong);
  background: var(--surface);
  padding: 40px 0;
}

.offer-grid {
  display: grid;
  grid-template-columns: 1.25fr 0.85fr;
  gap: 34px;
  align-items: center;
}

.offer h2 {
  font-family: var(--font-serif);
  font-size: clamp(26px, 3.2vw, 38px);
  line-height: 1.12;
  margin: 8px 0 14px;
}

.deliverables-list {
  list-style: none;
  padding: 0;
  margin: 18px 0 0;
  display: grid;
  gap: 10px;
}

.deliverables-list li {
  display: flex;
  gap: 10px;
  font-size: 14.5px;
  border-bottom: 1px dashed var(--rule);
  padding-bottom: 9px;
}

.deliverables-list .num {
  font-family: var(--font-mono);
  font-weight: 700;
  color: var(--accent);
}

.price-card {
  border: 2px solid var(--ink);
  background: var(--bg);
  padding: 26px;
  border-radius: var(--radius);
}

.cyber-pill {
  display: inline-block;
  font-family: var(--font-mono);
  font-size: 11px;
  font-weight: 700;
  letter-spacing: 0.08em;
  text-transform: uppercase;
  background: var(--accent);
  color: #FDFBF7;
  padding: 4px 9px;
  border-radius: 2px;
  margin-bottom: 12px;
}

.price-line {
  display: flex;
  align-items: baseline;
  gap: 10px;
  margin-bottom: 8px;
}

.price-now {
  font-family: var(--font-serif);
  font-size: 44px;
  font-weight: 700;
  line-height: 1;
}

.price-was {
  font-family: var(--font-mono);
  font-size: 17px;
  color: var(--ink-muted);
  text-decoration: line-through;
}

.roi-note {
  font-size: 13.5px;
  color: var(--ink-muted);
  margin: 0 0 18px;
}

.cta-link {
  display: block;
  text-align: center;
  text-decoration: none;
  padding: 15px 18px;
  background: var(--accent);
  color: #FDFBF7;
  font-weight: 700;
  font-size: 15.5px;
  border-radius: var(--radius);
  transition: background 140ms ease;
}

.cta-link:hover { background: var(--accent-hover); }

.guarantee {
  font-family: var(--font-mono);
  font-size: 11px;
  color: var(--ink-muted);
  margin-top: 12px;
  text-align: center;
}

/* Footer */
footer {
  padding: 28px 0 44px;
  font-size: 13px;
  color: var(--ink-muted);
}

.footer-grid {
  display: flex;
  justify-content: space-between;
  gap: 16px;
  flex-wrap: wrap;
  border-bottom: 1px solid var(--rule);
  padding-bottom: 16px;
  margin-bottom: 14px;
}

.footer-links {
  display: flex;
  gap: 16px;
  flex-wrap: wrap;
}

.footer-links a {
  color: var(--ink);
  text-decoration: none;
  border-bottom: 1px solid var(--rule);
}

.footer-links a:hover { border-bottom-color: var(--ink); }

.disclaimer {
  font-size: 12px;
  line-height: 1.5;
  color: var(--ink-muted);
}

@media (max-width: 860px) {
  .hero-grid, .workspace, .offer-grid {
    grid-template-columns: 1fr;
  }
  .kpi-strip {
    grid-template-columns: 1fr;
  }
  .kpi-cell {
    border-right: 0;
    border-bottom: 1px solid var(--rule);
    padding: 11px 0;
  }
  .kpi-cell:last-child { border-bottom: 0; }
  .btn-row {
    grid-template-columns: 1fr;
  }
}
"""

INDEX_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>RaiseCode 2027 — Are You Underpaid? Salary Leverage Decoder &amp; Negotiation Playbook</title>
  <meta name="description" content="Decode your 2027 market-value gap, 5-year compounding pay loss, and salary negotiation archetype in 60 seconds. Export a privacy-safe shareable dossier card + get the full 2027 Raise Playbook." />
  <meta property="og:title" content="RaiseCode 2027 — Decode Your 2027 Market Value &amp; Raise Leverage" />
  <meta property="og:description" content="Free 60-second underpaid gap calculator, 8 negotiation archetypes, custom opener script, and privacy-masked shareable dossier card." />
  <meta property="og:type" content="website" />
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,600;9..144,700&family=IBM+Plex+Mono:wght@500;600;700&family=Instrument+Sans:wght@400;500;600;700&display=swap" rel="stylesheet" />
  <link rel="stylesheet" href="styles.css" />
</head>
<body>
  <div id="peerBanner" class="peer-banner" hidden>
    <div class="wrap peer-banner-inner">
      <span id="peerText"></span>
      <a href="#diagnostic" style="color:#E7C986;text-decoration:underline;" data-i18n="peerCta">Run your own 60s audit ↓</a>
    </div>
  </div>

  <header class="masthead">
    <div class="wrap masthead-inner">
      <a class="brand" href="./">
        <span class="brand-mark">RaiseCode 2027</span>
        <span class="brand-tag" data-i18n="brandTag">Comp &amp; Leverage Dossier</span>
      </a>
      <div class="controls-top">
        <div class="lang-switch" role="group" aria-label="Language switch">
          <button type="button" class="lang-btn active" id="btnLangEn">EN</button>
          <button type="button" class="lang-btn" id="btnLangKo">한국어</button>
        </div>
      </div>
    </div>
  </header>

  <main>
    <section class="hero">
      <div class="wrap">
        <p class="kicker" data-i18n="kicker">2027 Performance Review &amp; Merit Cycle Edition</p>
        <div class="hero-grid">
          <div>
            <h1 data-i18n="heroTitle">Find out how much money you're leaving on the table in 2027.</h1>
            <p class="hero-sub" data-i18n="heroSub">
              A 60-second private-banking style compensation audit. Calculate your estimated underpaid gap, 5-year compounding loss, negotiation archetype, and exact opener script—100% client-side, zero data uploaded.
            </p>
          </div>
          <aside class="hero-ledger" aria-label="Key facts">
            <div class="ledger-row">
              <span data-i18n="ledger1Label">Audit runtime</span>
              <strong data-i18n="ledger1Val">60 sec · 100% local</strong>
            </div>
            <div class="ledger-row">
              <span data-i18n="ledger2Label">Archetype matrix</span>
              <strong data-i18n="ledger2Val">8 Leverage Profiles</strong>
            </div>
            <div class="ledger-row">
              <span data-i18n="ledger3Label">Shareable cards</span>
              <strong data-i18n="ledger3Val">9:16 &amp; 16:9 PNG (Masked)</strong>
            </div>
            <div class="ledger-row">
              <span data-i18n="ledger4Label">Full 2027 Playbook Kit</span>
              <strong class="accent">$7.20 <small style="font-weight:500;color:#57534B;">(CYBER40)</small></strong>
            </div>
          </aside>
        </div>
      </div>
    </section>

    <section class="wrap workspace" id="diagnostic">
      <!-- Left: Input Form -->
      <form class="panel" id="auditForm" novalidate>
        <div class="panel-header">
          <h2 class="panel-title" data-i18n="formTitle">Compensation Profile</h2>
          <span class="panel-step" data-i18n="formStep">Private · Browser Only</span>
        </div>

        <div class="currency-tabs" role="group" aria-label="Currency">
          <button type="button" class="currency-tab active" id="curUsd">USD ($ / yr)</button>
          <button type="button" class="currency-tab" id="curKrw">KRW (만원 / 년)</button>
        </div>

        <div class="field">
          <label for="track" data-i18n="labelTrack">Role Track</label>
          <select id="track"></select>
        </div>

        <div class="field-row">
          <div class="field">
            <label for="level" data-i18n="labelLevel">Experience Level</label>
            <select id="level"></select>
          </div>
          <div class="field">
            <label for="tier" data-i18n="labelTier">Market Tier</label>
            <select id="tier"></select>
          </div>
        </div>

        <div class="field-row">
          <div class="field">
            <label for="currentPay" id="labelCurrentPay">Current Total Cash ($ / yr)</label>
            <input type="number" id="currentPay" value="112000" min="1000" step="1000" required />
          </div>
          <div class="field">
            <label for="monthsSinceRaise" data-i18n="labelMonths">Months Since Last Raise</label>
            <input type="number" id="monthsSinceRaise" value="16" min="0" max="60" step="1" required />
          </div>
        </div>

        <div class="field">
          <label data-i18n="labelSignals">Active Leverage Signals (Check all that apply)</label>
          <div class="signals-grid">
            <label class="signal-item">
              <input type="checkbox" id="sigWin" checked />
              <span class="signal-text">
                <strong data-i18n="sigWinTitle">Quantified Revenue / Cost Win</strong>
                <span data-i18n="sigWinSub">Shipped work that measurably grew revenue, saved budget, or cut hours</span>
              </span>
            </label>
            <label class="signal-item">
              <input type="checkbox" id="sigDep" checked />
              <span class="signal-text">
                <strong data-i18n="sigDepTitle">High Team / Manager Dependency</strong>
                <span data-i18n="sigDepSub">Core systems, clients, or deadlines would stall if you left next month</span>
              </span>
            </label>
            <label class="signal-item">
              <input type="checkbox" id="sigExt" />
              <span class="signal-text">
                <strong data-i18n="sigExtTitle">External Market Demand</strong>
                <span data-i18n="sigExtSub">Recruiter outreach, active interviews, or competing offer benchmarks</span>
              </span>
            </label>
            <label class="signal-item">
              <input type="checkbox" id="sigSkill" />
              <span class="signal-text">
                <strong data-i18n="sigSkillTitle">Scarce AI / Domain Skillset</strong>
                <span data-i18n="sigSkillSub">Hard-to-hire technical, regulatory, or revenue specialization</span>
              </span>
            </label>
          </div>
        </div>

        <button type="submit" class="btn-primary" data-i18n="btnDecode">Decode My 2027 Leverage →</button>
      </form>

      <!-- Right: Live Dossier Output -->
      <section class="panel dossier" id="resultPanel" aria-live="polite">
        <div class="dossier-meta">
          <span class="archetype-code" id="resCode">RC-03</span>
          <span data-i18n="dossierStamp">2027 LEVERAGE DOSSIER</span>
        </div>

        <h2 class="archetype-name" id="resName">The Silent Backbone</h2>
        <p class="archetype-tagline" id="resTagline"></p>

        <div class="kpi-strip">
          <div class="kpi-cell">
            <div class="kpi-label" data-i18n="kpiScore">Leverage Score</div>
            <div class="kpi-value" id="resScore">78/100</div>
            <div class="kpi-sub" id="resMarketPos">85% of p50</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label" data-i18n="kpiGap">Est. Annual Gap</div>
            <div class="kpi-value accent" id="resGap">$22,000</div>
            <div class="kpi-sub" id="resFiveYr">5-yr loss: $131,000</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label" data-i18n="kpiAsk">2027 Target Ask</div>
            <div class="kpi-value green" id="resAsk">+14%–22%</div>
            <div class="kpi-sub" id="resBand">p50–p75 target</div>
          </div>
        </div>

        <div class="band-box">
          <div class="band-head">
            <span data-i18n="bandLabel">Current Pay vs. Market p50–p75 Band</span>
            <strong id="resBandNumbers"></strong>
          </div>
          <div class="band-track">
            <div class="band-fill underpaid" id="bandFill" style="width:70%;"></div>
          </div>
        </div>

        <div class="diagnosis-list">
          <div class="diag-item">
            <span class="diag-label" data-i18n="diagSummary">Executive Readout</span>
            <div id="resSummary"></div>
          </div>
          <div class="diag-item warn">
            <span class="diag-label" data-i18n="diagMistake">Fatal Mistake to Avoid</span>
            <div id="resMistake"></div>
          </div>
          <div class="diag-item action">
            <span class="diag-label" data-i18n="diagMove">Recommended 2027 Move</span>
            <div id="resMove"></div>
          </div>
        </div>

        <div class="script-box">
          <div class="script-head">
            <span data-i18n="scriptTitle">Free Tailored Raise Opener</span>
            <button type="button" class="btn-secondary" id="btnCopyScript" style="padding:4px 10px;" data-i18n="btnCopy">Copy</button>
          </div>
          <p class="script-quote" id="resOpener"></p>
        </div>

        <div class="share-box">
          <label class="privacy-toggle">
            <input type="checkbox" id="maskSalary" checked />
            <span data-i18n="maskLabel">Privacy Mode: Hide exact salary on exported PNG cards (show Score, Archetype &amp; % Gap only)</span>
          </label>
          <div class="btn-row">
            <button type="button" class="btn-secondary" id="btnCard916" data-i18n="btn916">Download 9:16 Card</button>
            <button type="button" class="btn-secondary" id="btnCard169" data-i18n="btn169">Download 16:9 Card</button>
            <button type="button" class="btn-secondary" id="btnShareLink" data-i18n="btnShare">Copy Peer Link</button>
          </div>
          <div class="copy-toast" id="copyToast" role="status"></div>
        </div>
      </section>
    </section>

    <!-- Paid Upsell Offer -->
    <section class="offer" id="playbook">
      <div class="wrap offer-grid">
        <div>
          <p class="kicker" data-i18n="offerKicker">The Complete 2027 Execution Bundle</p>
          <h2 data-i18n="offerTitle">Turn a 60-second diagnosis into +$6,000 to +$20,000 in 2027 cash.</h2>
          <p class="hero-sub" data-i18n="offerSub">
            One awkward conversation costs professionals $10,000+ every year. Get the exact word-for-word playbook, objection scripts, and financial comparison workbook built for Q1 2027 reviews.
          </p>
          <ul class="deliverables-list">
            <li><span class="num">01</span><span data-i18n="deliv1"><strong>RaiseCode 2027 Editorial Playbook (PDF)</strong> — All 8 archetypes, 30-day pre-review campaign, counter-offer math &amp; 10 manager objection rebuttals.</span></li>
            <li><span class="num">02</span><span data-i18n="deliv2"><strong>4-Sheet Total Comp &amp; 5-Year Loss Workbook (Excel / Google Sheets)</strong> — Auto-calculating underpaid gap, offer comparison, Brag-Doc ROI log &amp; tracker.</span></li>
            <li><span class="num">03</span><span data-i18n="deliv3"><strong>48 Copy-Paste Negotiation Scripts (Notion / CSV, EN + KO)</strong> — Email, Slack, 1:1 opener, frozen-budget pivot, equity &amp; remote-work trade-offs.</span></li>
            <li><span class="num">04</span><span data-i18n="deliv4"><strong>1-Page Pre-Meeting Desk Cheat Sheet (PDF)</strong> — Keep open during live calls so you never fold under pressure.</span></li>
          </ul>
        </div>
        <aside class="price-card">
          <span class="cyber-pill" data-i18n="cyberPill">Cyber Week 40% Off · Code CYBER40</span>
          <div class="price-line">
            <span class="price-now">$7.20</span>
            <span class="price-was">$12</span>
          </div>
          <p class="roi-note" data-i18n="roiNote">One-time purchase · Instant ZIP download (PDF + XLSX + CSV) · EN &amp; KO bilingual scripts included.</p>
          <a id="buyCta" class="cta-link" href="https://playmaster72.gumroad.com/l/raisecode-2027?offer_code=CYBER40" target="_blank" rel="noopener noreferrer" data-i18n="buyCta">
            Get the Full 2027 Raise Playbook Kit →
          </a>
          <p class="guarantee" data-i18n="guarantee">Secure Gumroad checkout · Instant files · Zero subscriptions</p>
        </aside>
      </div>
    </section>
  </main>

  <footer class="wrap">
    <div class="footer-grid">
      <div><strong>QuietStack Labs</strong> · RaiseCode 2027</div>
      <div class="footer-links">
        <a href="https://quietstack-labs.github.io/fatecard-2027/" target="_blank" rel="noopener">FateCard 2027</a>
        <a href="https://quietstack-labs.github.io/lovecode-2027/" target="_blank" rel="noopener">LoveCode 2027</a>
        <a href="https://quietstack-labs.github.io/planner-2027/" target="_blank" rel="noopener">2027 Life &amp; Money Planner</a>
      </div>
    </div>
    <p class="disclaimer" data-i18n="disclaimer">
      Methodology Note: Benchmark ranges are directional market-band models for educational &amp; negotiation preparation purposes, not formal financial or legal advice. All inputs stay strictly inside your browser; zero compensation data is transmitted or stored.
    </p>
  </footer>

  <canvas id="cardCanvas" hidden></canvas>
  <script src="config.js"></script>
  <script src="engine.js"></script>
  <script src="app.js"></script>
</body>
</html>
"""

APP_JS = r"""// RaiseCode 2027 — UI Controller, Bilingual i18n, and 9:16 / 16:9 Editorial PNG Card Renderer
(function () {
  "use strict";

  const Engine = window.RaiseCodeEngine;
  const Config = window.RAISECODE_CONFIG || {};

  const I18N = {
    en: {
      brandTag: "Comp & Leverage Dossier",
      peerCta: "Run your own 60s audit ↓",
      kicker: "2027 Performance Review & Merit Cycle Edition",
      heroTitle: "Find out how much money you're leaving on the table in 2027.",
      heroSub: "A 60-second private-banking style compensation audit. Calculate your estimated underpaid gap, 5-year compounding loss, negotiation archetype, and exact opener script—100% client-side, zero data uploaded.",
      ledger1Label: "Audit runtime",
      ledger1Val: "60 sec · 100% local",
      ledger2Label: "Archetype matrix",
      ledger2Val: "8 Leverage Profiles",
      ledger3Label: "Shareable cards",
      ledger3Val: "9:16 & 16:9 PNG (Masked)",
      ledger4Label: "Full 2027 Playbook Kit",
      formTitle: "Compensation Profile",
      formStep: "Private · Browser Only",
      labelTrack: "Role Track",
      labelLevel: "Experience Level",
      labelTier: "Market Tier",
      labelMonths: "Months Since Last Raise",
      labelSignals: "Active Leverage Signals (Check all that apply)",
      sigWinTitle: "Quantified Revenue / Cost Win",
      sigWinSub: "Shipped work that measurably grew revenue, saved budget, or cut hours",
      sigDepTitle: "High Team / Manager Dependency",
      sigDepSub: "Core systems, clients, or deadlines would stall if you left next month",
      sigExtTitle: "External Market Demand",
      sigExtSub: "Recruiter outreach, active interviews, or competing offer benchmarks",
      sigSkillTitle: "Scarce AI / Domain Skillset",
      sigSkillSub: "Hard-to-hire technical, regulatory, or revenue specialization",
      btnDecode: "Decode My 2027 Leverage →",
      dossierStamp: "2027 LEVERAGE DOSSIER",
      kpiScore: "Leverage Score",
      kpiGap: "Est. Annual Gap",
      kpiAsk: "2027 Target Ask",
      bandLabel: "Current Pay vs. Market p50–p75 Band",
      diagSummary: "Executive Readout",
      diagMistake: "Fatal Mistake to Avoid",
      diagMove: "Recommended 2027 Move",
      scriptTitle: "Free Tailored Raise Opener",
      btnCopy: "Copy",
      maskLabel: "Privacy Mode: Hide exact salary on exported PNG cards (show Score, Archetype & % Gap only)",
      btn916: "Download 9:16 Card",
      btn169: "Download 16:9 Card",
      btnShare: "Copy Peer Link",
      offerKicker: "The Complete 2027 Execution Bundle",
      offerTitle: "Turn a 60-second diagnosis into +$6,000 to +$20,000 in 2027 cash.",
      offerSub: "One awkward conversation costs professionals $10,000+ every year. Get the exact word-for-word playbook, objection scripts, and financial comparison workbook built for Q1 2027 reviews.",
      deliv1: "<strong>RaiseCode 2027 Editorial Playbook (PDF)</strong> — All 8 archetypes, 30-day pre-review campaign, counter-offer math &amp; 10 manager objection rebuttals.",
      deliv2: "<strong>4-Sheet Total Comp &amp; 5-Year Loss Workbook (Excel / Google Sheets)</strong> — Auto-calculating underpaid gap, offer comparison, Brag-Doc ROI log &amp; tracker.",
      deliv3: "<strong>48 Copy-Paste Negotiation Scripts (Notion / CSV, EN + KO)</strong> — Email, Slack, 1:1 opener, frozen-budget pivot, equity &amp; remote-work trade-offs.",
      deliv4: "<strong>1-Page Pre-Meeting Desk Cheat Sheet (PDF)</strong> — Keep open during live calls so you never fold under pressure.",
      cyberPill: "Cyber Week 40% Off · Code CYBER40",
      roiNote: "One-time purchase · Instant ZIP download (PDF + XLSX + CSV) · EN &amp; KO bilingual scripts included.",
      buyCta: "Get the Full 2027 Raise Playbook Kit →",
      guarantee: "Secure Gumroad checkout · Instant files · Zero subscriptions",
      disclaimer: "Methodology Note: Benchmark ranges are directional market-band models for educational & negotiation preparation purposes, not formal financial or legal advice. All inputs stay strictly inside your browser; zero compensation data is transmitted or stored.",
      levels: ["Entry (0–2 yrs)", "Mid-Level (3–5 yrs)", "Senior (6–9 yrs)", "Staff / Lead (10+ yrs)", "Manager / Director"],
      payLabelUsd: "Current Total Cash ($ / yr)",
      payLabelKrw: "Current Total Cash (만원 / yr)",
      copiedScript: "Opener script copied to clipboard.",
      copiedLink: "Peer challenge link copied—send to a coworker or friend.",
      downloadedCard: "Editorial dossier PNG exported."
    },
    ko: {
      brandTag: "2027 연봉·레버리지 리포트",
      peerCta: "내 2027 몸값 60초 진단하기 ↓",
      kicker: "2027 연봉협상 · 성과평가 시즌 에디션",
      heroTitle: "2027년, 지금 연봉으로 얼마를 손해 보고 있는지 60초 만에 확인하세요.",
      heroSub: "프라이빗 뱅킹 리포트 스타일의 연봉 레버리지 진단기. 시장 대비 저평가 격차, 5년 복리 손실액, 8가지 협상 아키타입과 맞춤 첫 마디 스크립트를 브라우저 안에서 100% 비공개로 계산합니다.",
      ledger1Label: "진단 소요 시간",
      ledger1Val: "60초 · 서버 전송 0%",
      ledger2Label: "협상 아키타입",
      ledger2Val: "8가지 레버리지 유형",
      ledger3Label: "SNS 공유 카드",
      ledger3Val: "9:16 · 16:9 PNG (금액 마스킹)",
      ledger4Label: "2027 풀 협상 플레이북",
      formTitle: "현재 보상 및 레버리지 입력",
      formStep: "완전 비공개 · 로컬 계산",
      labelTrack: "직군 트랙",
      labelLevel: "연차 / 직급 레벨",
      labelTier: "근무 지역 / 시장 티어",
      labelMonths: "마지막 연봉 인상 후 경과 개월",
      labelSignals: "보유한 협상 레버리지 (해당 항목 모두 체크)",
      sigWinTitle: "숫자로 증명된 매출·비용 성과",
      sigWinSub: "매출 증가, 비용 절감, 업무 시간 단축 등 정량 성과 보유",
      sigDepTitle: "높은 팀·리더 의존도",
      sigDepSub: "내가 다음 달 빠지면 핵심 프로젝트·고객·시스템이 흔들림",
      sigExtTitle: "외부 시장 수요 / 이직 시그널",
      sigExtSub: "헤드헌터 제안, 면접 진행, 또는 경쟁사 연봉 벤치마크 확보",
      sigSkillTitle: "희소 AI·도메인 전문 역량",
      sigSkillSub: "단기간 대체 채용이 어려운 핵심 기술·규제·세일즈 역량",
      btnDecode: "내 2027 연봉 레버리지 해독하기 →",
      dossierStamp: "2027 LEVERAGE DOSSIER",
      kpiScore: "협상 레버리지 점수",
      kpiGap: "추정 연간 저평가 격차",
      kpiAsk: "2027 권장 인상 목표",
      bandLabel: "현재 연봉 vs 시장 p50–p75 밴드",
      diagSummary: "핵심 진단 요약",
      diagMistake: "가장 치명적인 실수",
      diagMove: "2027 추천 협상 전략",
      scriptTitle: "무료 맞춤 협상 첫 마디 스크립트",
      btnCopy: "복사",
      maskLabel: "프라이버시 모드: 공유 PNG 카드에서 정확한 연봉 금액 숨김 (점수·유형·격차%만 표시)",
      btn916: "9:16 스토리 카드 저장",
      btn169: "16:9 피드 카드 저장",
      btnShare: "동료 비교 링크 복사",
      offerKicker: "2027 연봉협상 실전 실행 번들",
      offerTitle: "60초 진단을 2027년 연봉 +600만~2,000만 원 인상으로 바꾸세요.",
      offerSub: "준비 없는 10분 면담이 매년 수백만~수천만 원의 복리 손실을 만듭니다. 2027 연봉협상·카운터오퍼 실전 스크립트 48종과 총보상 계산 워크북을 한 번에 확보하세요.",
      deliv1: "<strong>RaiseCode 2027 협상 플레이북 (PDF)</strong> — 8대 아키타입별 전략, 협상 30일 전 사전 캠페인, '예산 동결' 등 10대 거절 반박 공식.",
      deliv2: "<strong>4시트 총보상·5년 복리 손실 계산기 (Excel / 구글시트)</strong> — 저평가 격차 자동 계산, 이직 오퍼 vs 잔류 비교, 성과 Brag-Doc 트래커.",
      deliv3: "<strong>복사해서 쓰는 48종 협상 스크립트 (Notion / CSV, 영문+국문)</strong> — 이메일·슬랙·1:1 오프너, 예산 동결 돌파, 스톡·리모트 조건 협상.",
      deliv4: "<strong>협상 직전 1페이지 치트시트 (PDF)</strong> — 면담 직전 책상·화면에 띄워두고 흔들리지 않는 5단계 체크리스트.",
      cyberPill: "사이버위크 40% 할인 · 코드 CYBER40",
      roiNote: "1회 결제 · 즉시 ZIP 다운로드 (PDF + XLSX + CSV) · 영문+국문 스크립트 모두 포함",
      buyCta: "2027 연봉협상 풀 플레이북 키트 받기 ($7.20) →",
      guarantee: "Gumroad 안전 결제 · 즉시 파일 다운로드 · 정기구독 없음",
      disclaimer: "안내: 제시된 시장 밴드는 연봉 협상 준비를 위한 교육용 참고 모델이며 법률·세무·재무 자문이 아닙니다. 입력하신 모든 연봉 정보는 브라우저 내부에서만 계산되며 외부 서버로 전송·저장되지 않습니다.",
      levels: ["주니어 (0~2년차)", "미드레벨 (3~5년차)", "시니어 (6~9년차)", "스태프 / 리드 (10년차+)", "매니저 / 디렉터"],
      payLabelUsd: "현재 연봉 총액 (USD $ / 년)",
      payLabelKrw: "현재 연봉 총액 (만원 / 년)",
      copiedScript: "맞춤 오프너 스크립트가 클립보드에 복사되었습니다.",
      copiedLink: "동료 비교 링크가 복사되었습니다. 지인·동료에게 공유해보세요.",
      downloadedCard: "프라이빗 뱅킹 스타일 PNG 결과 카드가 저장되었습니다."
    }
  };

  let state = {
    lang: (navigator.language || "").toLowerCase().startsWith("ko") ? "ko" : "en",
    currency: (navigator.language || "").toLowerCase().startsWith("ko") ? "KRW" : "USD",
    lastResult: null
  };

  const els = {
    btnLangEn: document.getElementById("btnLangEn"),
    btnLangKo: document.getElementById("btnLangKo"),
    curUsd: document.getElementById("curUsd"),
    curKrw: document.getElementById("curKrw"),
    track: document.getElementById("track"),
    level: document.getElementById("level"),
    tier: document.getElementById("tier"),
    currentPay: document.getElementById("currentPay"),
    labelCurrentPay: document.getElementById("labelCurrentPay"),
    monthsSinceRaise: document.getElementById("monthsSinceRaise"),
    sigWin: document.getElementById("sigWin"),
    sigDep: document.getElementById("sigDep"),
    sigExt: document.getElementById("sigExt"),
    sigSkill: document.getElementById("sigSkill"),
    auditForm: document.getElementById("auditForm"),
    resCode: document.getElementById("resCode"),
    resName: document.getElementById("resName"),
    resTagline: document.getElementById("resTagline"),
    resScore: document.getElementById("resScore"),
    resMarketPos: document.getElementById("resMarketPos"),
    resGap: document.getElementById("resGap"),
    resFiveYr: document.getElementById("resFiveYr"),
    resAsk: document.getElementById("resAsk"),
    resBand: document.getElementById("resBand"),
    resBandNumbers: document.getElementById("resBandNumbers"),
    bandFill: document.getElementById("bandFill"),
    resSummary: document.getElementById("resSummary"),
    resMistake: document.getElementById("resMistake"),
    resMove: document.getElementById("resMove"),
    resOpener: document.getElementById("resOpener"),
    maskSalary: document.getElementById("maskSalary"),
    btnCopyScript: document.getElementById("btnCopyScript"),
    btnCard916: document.getElementById("btnCard916"),
    btnCard169: document.getElementById("btnCard169"),
    btnShareLink: document.getElementById("btnShareLink"),
    copyToast: document.getElementById("copyToast"),
    buyCta: document.getElementById("buyCta"),
    peerBanner: document.getElementById("peerBanner"),
    peerText: document.getElementById("peerText"),
    cardCanvas: document.getElementById("cardCanvas")
  };

  function populateSelects() {
    const prevTrack = els.track.value || "engineering";
    const prevLevel = els.level.value || "2";
    const prevTier = els.tier.value || "tier1";

    els.track.innerHTML = "";
    Object.keys(Engine.TRACKS).forEach((k) => {
      const opt = document.createElement("option");
      opt.value = k;
      opt.textContent = Engine.TRACKS[k][state.lang];
      els.track.appendChild(opt);
    });
    els.track.value = prevTrack;

    els.level.innerHTML = "";
    I18N[state.lang].levels.forEach((lbl, idx) => {
      const opt = document.createElement("option");
      opt.value = String(idx);
      opt.textContent = lbl;
      els.level.appendChild(opt);
    });
    els.level.value = prevLevel;

    els.tier.innerHTML = "";
    Object.keys(Engine.MARKET_MULTIPLIERS).forEach((k) => {
      const opt = document.createElement("option");
      opt.value = k;
      opt.textContent = Engine.MARKET_MULTIPLIERS[k][state.lang];
      els.tier.appendChild(opt);
    });
    els.tier.value = prevTier;
  }

  function applyI18n() {
    const dict = I18N[state.lang];
    document.documentElement.lang = state.lang;
    els.btnLangEn.classList.toggle("active", state.lang === "en");
    els.btnLangKo.classList.toggle("active", state.lang === "ko");

    document.querySelectorAll("[data-i18n]").forEach((node) => {
      const key = node.getAttribute("data-i18n");
      if (dict[key]) {
        if (key.startsWith("deliv")) node.innerHTML = dict[key];
        else node.textContent = dict[key];
      }
    });

    els.labelCurrentPay.textContent = state.currency === "KRW" ? dict.payLabelKrw : dict.payLabelUsd;
    populateSelects();
    renderPeerBanner();
    runAudit();
  }

  function setCurrency(cur) {
    if (state.currency === cur) return;
    state.currency = cur;
    els.curUsd.classList.toggle("active", cur === "USD");
    els.curKrw.classList.toggle("active", cur === "KRW");
    els.currentPay.value = cur === "KRW" ? 7200 : 142000;
    els.currentPay.step = cur === "KRW" ? 100 : 1000;
    els.labelCurrentPay.textContent = cur === "KRW" ? I18N[state.lang].payLabelKrw : I18N[state.lang].payLabelUsd;
    runAudit();
  }

  function runAudit() {
    const res = Engine.evaluate({
      currency: state.currency,
      track: els.track.value,
      level: parseInt(els.level.value, 10),
      tier: els.tier.value,
      currentPay: parseFloat(els.currentPay.value),
      monthsSinceRaise: parseInt(els.monthsSinceRaise.value, 10),
      quantifiedWin: els.sigWin.checked,
      teamDependency: els.sigDep.checked,
      externalDemand: els.sigExt.checked,
      scarceSkill: els.sigSkill.checked
    });
    state.lastResult = res;

    const copy = res[state.lang];
    els.resCode.textContent = `${res.archetypeCode} · 2027`;
    els.resName.textContent = copy.name;
    els.resTagline.textContent = copy.tagline;
    els.resScore.textContent = `${res.score}/100`;
    els.resMarketPos.textContent = state.lang === "ko"
      ? `시장 p50 대비 ${res.marketPositionPct}%`
      : `${res.marketPositionPct}% of market p50`;

    els.resGap.textContent = res.gapAmount > 0 ? copy.gapFormatted : (state.lang === "ko" ? "시장 상위권" : "At/Above Band");
    els.resFiveYr.textContent = res.gapAmount > 0
      ? (state.lang === "ko" ? `5년 복리 손실: ${copy.fiveYearFormatted}` : `5-yr loss: ${copy.fiveYearFormatted}`)
      : (state.lang === "ko" ? "총보상(TC) 최적화 구간" : "Optimize total comp");

    els.resAsk.textContent = `+${res.askLow}%–${res.askHigh}%`;
    els.resBand.textContent = state.lang === "ko" ? "2027 권장 인상폭" : "2027 target ask";

    els.resBandNumbers.textContent = `${copy.p50Formatted} – ${copy.p75Formatted}`;
    const fillPct = Math.max(12, Math.min(100, Math.round((res.currentPay / res.marketP75) * 100)));
    els.bandFill.style.width = `${fillPct}%`;
    els.bandFill.classList.toggle("underpaid", res.gapPct >= 8);

    els.resSummary.textContent = copy.summary;
    els.resMistake.textContent = copy.mistake;
    els.resMove.textContent = copy.move;
    els.resOpener.textContent = copy.opener;
  }

  function renderPeerBanner() {
    const peer = Engine.parseShareParams(window.location.search);
    if (!peer) {
      els.peerBanner.hidden = true;
      return;
    }
    els.peerBanner.hidden = false;
    if (state.lang === "ko") {
      els.peerText.innerHTML = `동료 진단 결과: <strong>${peer.koName} (${peer.code})</strong> · 레버리지 <strong>${peer.score}/100</strong> · 시장 격차 <strong>${peer.gapPct}%</strong>`;
    } else {
      els.peerText.innerHTML = `Peer Dossier: <strong>${peer.enName} (${peer.code})</strong> · Leverage <strong>${peer.score}/100</strong> · Gap <strong>${peer.gapPct}%</strong>`;
    }
  }

  function wrapLines(ctx, text, maxWidth) {
    const words = text.split(/\s+/);
    const lines = [];
    let current = "";
    for (const w of words) {
      const test = current ? `${current} ${w}` : w;
      if (ctx.measureText(test).width > maxWidth && current) {
        lines.push(current);
        current = w;
      } else {
        current = test;
      }
    }
    if (current) lines.push(current);
    return lines;
  }

  function exportCard(format) {
    if (!state.lastResult) return;
    const res = state.lastResult;
    const copy = res[state.lang];
    const masked = els.maskSalary.checked;

    const isVertical = format === "9:16";
    const W = isVertical ? 1080 : 1200;
    const H = isVertical ? 1920 : 675;

    const canvas = els.cardCanvas;
    canvas.width = W;
    canvas.height = H;
    const ctx = canvas.getContext("2d");

    // Warm alabaster paper background
    ctx.fillStyle = "#F7F4ED";
    ctx.fillRect(0, 0, W, H);

    // Outer double editorial border
    const pad = isVertical ? 64 : 44;
    ctx.strokeStyle = "#141413";
    ctx.lineWidth = 4;
    ctx.strokeRect(pad, pad, W - pad * 2, H - pad * 2);
    ctx.lineWidth = 1;
    ctx.strokeStyle = "#D6CFC2";
    ctx.strokeRect(pad + 12, pad + 12, W - (pad + 12) * 2, H - (pad + 12) * 2);

    // Top accent bar
    ctx.fillStyle = "#A63429";
    ctx.fillRect(pad, pad, W - pad * 2, isVertical ? 14 : 10);

    const innerX = pad + (isVertical ? 54 : 46);
    const innerW = W - innerX * 2;
    let y = pad + (isVertical ? 96 : 64);

    // Masthead line
    ctx.fillStyle = "#A63429";
    ctx.font = `700 ${isVertical ? 26 : 18}px "IBM Plex Mono", monospace`;
    ctx.fillText(`RAISECODE 2027  //  ${res.archetypeCode}`, innerX, y);

    ctx.fillStyle = "#57534B";
    ctx.textAlign = "right";
    ctx.fillText(masked ? "PRIVACY MASKED" : "FULL DOSSIER", W - innerX, y);
    ctx.textAlign = "left";

    y += isVertical ? 36 : 22;
    ctx.strokeStyle = "#141413";
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(innerX, y);
    ctx.lineTo(W - innerX, y);
    ctx.stroke();

    // Archetype Title
    y += isVertical ? 115 : 74;
    ctx.fillStyle = "#141413";
    ctx.font = `700 ${isVertical ? 76 : 52}px "Fraunces", Georgia, serif`;
    const titleLines = wrapLines(ctx, copy.name, innerW);
    titleLines.forEach((line) => {
      ctx.fillText(line, innerX, y);
      y += isVertical ? 88 : 58;
    });

    // Tagline
    y += isVertical ? 10 : 4;
    ctx.fillStyle = "#57534B";
    ctx.font = `500 ${isVertical ? 34 : 22}px "Instrument Sans", sans-serif`;
    const tagLines = wrapLines(ctx, copy.tagline, innerW);
    tagLines.forEach((line) => {
      ctx.fillText(line, innerX, y);
      y += isVertical ? 48 : 30;
    });

    // KPI Ledger Box
    y += isVertical ? 56 : 26;
    const boxH = isVertical ? 310 : 148;
    ctx.fillStyle = "#FDFBF7";
    ctx.fillRect(innerX, y, innerW, boxH);
    ctx.strokeStyle = "#141413";
    ctx.lineWidth = 2;
    ctx.strokeRect(innerX, y, innerW, boxH);

    const cols = 3;
    const colW = innerW / cols;
    const kpis = [
      {
        label: state.lang === "ko" ? "레버리지 점수" : "LEVERAGE SCORE",
        val: `${res.score}/100`,
        color: "#141413"
      },
      {
        label: state.lang === "ko" ? "추정 저평가 격차" : "EST. PAY GAP",
        val: masked ? (res.gapPct > 0 ? `-${res.gapPct}%` : "AT BAND") : (res.gapAmount > 0 ? copy.gapFormatted : "AT BAND"),
        color: "#A63429"
      },
      {
        label: state.lang === "ko" ? "2027 권장 인상" : "2027 ASK TARGET",
        val: `+${res.askLow}%–${res.askHigh}%`,
        color: "#1E5A3E"
      }
    ];

    kpis.forEach((k, i) => {
      const cx = innerX + i * colW + (isVertical ? 28 : 26);
      if (i > 0) {
        ctx.strokeStyle = "#D6CFC2";
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(innerX + i * colW, y + 18);
        ctx.lineTo(innerX + i * colW, y + boxH - 18);
        ctx.stroke();
      }
      ctx.fillStyle = "#57534B";
      ctx.font = `600 ${isVertical ? 22 : 14}px "IBM Plex Mono", monospace`;
      ctx.fillText(k.label, cx, y + (isVertical ? 82 : 44));

      ctx.fillStyle = k.color;
      ctx.font = `700 ${isVertical ? 52 : 34}px "IBM Plex Mono", monospace`;
      ctx.fillText(k.val, cx, y + (isVertical ? 185 : 104));
    });

    // Key Move Box (more room on vertical)
    y += boxH + (isVertical ? 70 : 30);
    ctx.fillStyle = "#A63429";
    ctx.font = `700 ${isVertical ? 24 : 15}px "IBM Plex Mono", monospace`;
    ctx.fillText(state.lang === "ko" ? "2027 핵심 전략" : "2027 NEGOTIATION MOVE", innerX, y);

    y += isVertical ? 48 : 28;
    ctx.fillStyle = "#141413";
    ctx.font = `500 ${isVertical ? 34 : 21}px "Instrument Sans", sans-serif`;
    const moveLines = wrapLines(ctx, copy.move, innerW);
    moveLines.slice(0, isVertical ? 5 : 2).forEach((line) => {
      ctx.fillText(line, innerX, y);
      y += isVertical ? 50 : 28;
    });

    // Footer stamp
    const footY = H - pad - (isVertical ? 64 : 34);
    ctx.strokeStyle = "#D6CFC2";
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(innerX, footY - (isVertical ? 48 : 30));
    ctx.lineTo(W - innerX, footY - (isVertical ? 48 : 30));
    ctx.stroke();

    ctx.fillStyle = "#57534B";
    ctx.font = `600 ${isVertical ? 24 : 15}px "IBM Plex Mono", monospace`;
    ctx.fillText("quietstack-labs.github.io/raisecode-2027", innerX, footY);
    ctx.textAlign = "right";
    ctx.fillStyle = "#141413";
    ctx.fillText("DECODE YOUR 2027 WORTH", W - innerX, footY);
    ctx.textAlign = "left";

    const link = document.createElement("a");
    link.download = `raisecode-2027-${res.archetypeId}-${isVertical ? "9x16" : "16x9"}.png`;
    link.href = canvas.toDataURL("image/png");
    link.click();
    showToast(I18N[state.lang].downloadedCard);
  }

  function showToast(msg) {
    els.copyToast.textContent = msg;
    clearTimeout(showToast._t);
    showToast._t = setTimeout(() => { els.copyToast.textContent = ""; }, 3400);
  }

  async function copyText(text, toastMsg) {
    try {
      await navigator.clipboard.writeText(text);
    } catch (_) {
      const ta = document.createElement("textarea");
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      document.body.removeChild(ta);
    }
    showToast(toastMsg);
  }

  // Event wiring
  els.btnLangEn.addEventListener("click", () => { state.lang = "en"; applyI18n(); });
  els.btnLangKo.addEventListener("click", () => { state.lang = "ko"; applyI18n(); });
  els.curUsd.addEventListener("click", () => setCurrency("USD"));
  els.curKrw.addEventListener("click", () => setCurrency("KRW"));

  els.auditForm.addEventListener("submit", (e) => {
    e.preventDefault();
    runAudit();
    document.getElementById("resultPanel").scrollIntoView({ behavior: "smooth", block: "nearest" });
  });

  ["track", "level", "tier", "currentPay", "monthsSinceRaise", "sigWin", "sigDep", "sigExt", "sigSkill"].forEach((id) => {
    const el = document.getElementById(id);
    el.addEventListener("change", runAudit);
    if (el.tagName === "INPUT" && el.type === "number") el.addEventListener("input", runAudit);
  });

  els.btnCopyScript.addEventListener("click", () => {
    if (state.lastResult) copyText(state.lastResult[state.lang].opener, I18N[state.lang].copiedScript);
  });

  els.btnCard916.addEventListener("click", () => exportCard("9:16"));
  els.btnCard169.addEventListener("click", () => exportCard("16:9"));

  els.btnShareLink.addEventListener("click", () => {
    if (!state.lastResult) return;
    const base = Config.siteUrl || window.location.origin + window.location.pathname;
    const url = `${base}?${Engine.encodeShareParams(state.lastResult)}`;
    copyText(url, I18N[state.lang].copiedLink);
  });

  if (Config.buyUrl && els.buyCta) {
    els.buyCta.href = Config.buyUrl;
  }

  // Initial currency & default input sync
  els.curUsd.classList.toggle("active", state.currency === "USD");
  els.curKrw.classList.toggle("active", state.currency === "KRW");
  els.currentPay.value = state.currency === "KRW" ? 7200 : 142000;
  applyI18n();
})();
"""

WORKFLOW_YML = """name: Deploy RaiseCode 2027 Pages

on:
  push:
    branches: ["main"]
  workflow_dispatch:

permissions:
  contents: read
  pages: write
  id-token: write

concurrency:
  group: "pages"
  cancel-in-progress: false

jobs:
  deploy:
    environment:
      name: github-pages
      url: ${{ steps.deployment.outputs.page_url }}
    runs-on: ubuntu-latest
    steps:
      - name: Checkout
        uses: actions/checkout@v4
      - name: Setup Pages
        uses: actions/configure-pages@v5
      - name: Upload artifact
        uses: actions/upload-pages-artifact@v3
        with:
          path: "site"
      - name: Deploy to GitHub Pages
        id: deployment
        uses: actions/deploy-pages@v4
"""


# ---------------------------------------------------------------------------
# 2. SELLABLE DIGITAL BUNDLE: 48 SCRIPTS CSV, 4-SHEET XLSX, 2 PDFS
# ---------------------------------------------------------------------------

SCRIPTS_DATA = [
    ("Pre-Review Seed", "30-Day Alignment Ping", "Leverage Architect", "Slack / Email", "Day -30",
     "Quick sync before 2027 goals & comp planning",
     "Hi [Manager], ahead of 2027 planning I'd love 15 minutes next week to align on my 2026 impact and what next-level scope looks like for Q1.",
     "[팀장님], 2027년 목표·보상 계획 확정 전에 올해 핵심 성과와 내년 확장 역할을 15분 정도 사전 정렬하고 싶습니다."),
    ("Pre-Review Seed", "Brag-Doc Executive Memo", "Rainmaker", "Email", "Day -21",
     "2026 Impact Summary — [Your Name]",
     "Sharing a crisp 1-page summary of the 3 initiatives I led this year ($[X] revenue/savings, [Y]% efficiency gain) so you have concrete data ahead of calibration.",
     "연말 평가·보상 논의에 참고하실 수 있도록 올해 주도한 핵심 3대 과제(매출/비용 기여 [X], 효율 개선 [Y]%)를 1페이지로 정리해 공유드립니다."),
    ("Pre-Review Seed", "Silent Ownership Visibility", "Silent Backbone", "Email", "Day -21",
     "2026 Core Systems Ownership & 2027 Continuity",
     "I put together a brief overview of the critical workflows and escalations I've owned this year, plus proposed 2027 reliability milestones for our review chat.",
     "올해 담당해 온 핵심 운영·장애 대응 오너십과 2027년 안정화 마일스톤을 간략히 정리했습니다. 다가오는 리뷰 미팅에서 함께 논의하고 싶습니다."),
    ("Pre-Review Seed", "External Benchmark Calibration", "Quiet Giant", "Email", "Day -14",
     "Market Benchmark Context for 2027 Review",
     "As we prepare for 2027 compensation cycles, I pulled current peer market data for my scope—happy to walk through it constructively in our 1:1.",
     "2027년 보상 논의를 앞두고 동일 직무·연차 시장 벤치마크를 정리해 두었습니다. 1:1에서 건설적으로 함께 살펴보고 싶습니다."),
    ("Pre-Review Seed", "Title-to-Band Audit", "Over-Titled Underpaid", "Email", "Day -14",
     "Aligning [Title] Scope & 2027 Band",
     "Since stepping into [Title] scope, my responsibilities have expanded significantly. I'd like to review how my current pay maps to the external [Title] band.",
     "[직함] 역할을 맡은 이후 책임 범위가 크게 확대되었습니다. 현재 보상이 대외 [직함] 밴드와 어떻게 정렬되는지 논의하고 싶습니다."),
    ("Pre-Review Seed", "Fast-Track Re-Leveling Seed", "Early Rocket", "1:1 / Slack", "Day -21",
     "2027 Leveling & Growth Path Check-in",
     "I've hit every milestone from my initial hire plan ahead of schedule—what concrete evidence would you need to support a level & comp reset for 2027?",
     "입사 당시 기대 목표를 조기 달성했는데, 2027년 레벨 재평가와 연봉 조정을 지원받으려면 어떤 추가 근거가 필요할지 여쭙고 싶습니다."),
    ("Pre-Review Seed", "Total Comp Expansion Seed", "Golden Handcuff", "Email", "Day -18",
     "2027 Total Compensation & Scope Proposal",
     "Looking ahead to our 2027 priorities, I'd like to discuss expanding my total compensation mix—including performance bonus upside and equity refresher options.",
     "2027년 핵심 과제를 맡는 만큼 기본급뿐 아니라 성과급·스톡 리프레시를 포함한 총보상(TC) 확장 방안을 논의하고 싶습니다."),
    ("Pre-Review Seed", "Market Demand Warm Signal", "Flight Risk", "1:1 Meeting", "Day -14",
     "Long-term commitment & market alignment",
     "I'm genuinely invested in shipping our 2027 roadmap here. Because external demand for this skillset has jumped 15-20%, I want to proactively solve comp alignment now.",
     "이 팀에서 2027 로드맵을 끝까지 완성하고 싶습니다. 다만 최근 이 분야 외부 시장 보상이 15~20% 올라, 장기 집중을 위해 보상 정렬을 먼저 상의드리고 싶습니다."),
    ("Raise Opener", "ROI-Anchored Direct Ask", "Rainmaker", "1:1 Meeting", "Day 0",
     "Direct 2027 Compensation Reset",
     "Given the $[X] measurable impact from projects A and B—roughly 8x this adjustment—I am asking for a base reset to $[Target] (+[Pct]%) effective Q1.",
     "프로젝트 A·B에서 만든 정량 성과([X] 규모)가 인상 요청액의 8배를 넘는 만큼, 1분기부터 기본급 [목표액](+[Pct]%) 조정을 요청드립니다."),
    ("Raise Opener", "Calm Market Re-Anchoring", "Quiet Giant", "1:1 Meeting", "Day 0",
     "Market Re-Benchmarking Request",
     "I'm not asking for a routine merit bump—current market p50 for this scope sits $[Gap] above my base. I'd like to align my salary to $[Target] for 2027.",
     "일반적인 정기 인상이 아니라 구조적 시장 재정렬을 요청드리고 싶습니다. 시장 중위값 대비 [격차] 차이가 있어 [목표액]으로 맞추는 방안을 논의하고자 합니다."),
    ("Raise Opener", "Continuity Value Opener", "Silent Backbone", "1:1 Meeting", "Day 0",
     "Ownership & Retention Alignment",
     "Over the past [M] months I've been the single point of continuity for [Core Area]. To reflect that ownership, I'm proposing a +[Pct]% adjustment to $[Target].",
     "지난 [M]개월간 [핵심 영역]의 연속성을 책임져 온 기여를 반영해, [목표액](+[Pct]%)으로의 보상 조정을 제안드립니다."),
    ("Raise Opener", "Executive Scope Opener", "Over-Titled Underpaid", "1:1 Meeting", "Day 0",
     "Senior Band Calibration",
     "I'm operating at [Senior/Lead] scope every week, while my pay reflects my prior level. Let's close that $[Gap] spread with a +[Pct]% adjustment this cycle.",
     "매주 상위 직급 스코프로 일하고 있지만 보상은 이전 레벨에 머물러 있습니다. 이번 사이클에 +[Pct]% 조정으로 [격차]를 좁히고 싶습니다."),
    ("Raise Opener", "Total Comp Multi-Lever Ask", "Golden Handcuff", "1:1 Meeting", "Day 0",
     "2027 Total Comp Package",
     "If base band flexibility is tight at +[Low]%, can we bridge the remaining +[Delta]% via a performance bonus target increase or an equity refresher?",
     "기본급 밴드 여력이 +[Low]%로 제한된다면, 나머지 +[Delta]%는 성과급 비율 상향이나 스톡 리프레시로 채우는 패키지를 검토해 주실 수 있을까요?"),
    ("Raise Opener", "Promotion + Pay Floor Ask", "Early Rocket", "1:1 Meeting", "Day 0",
     "Re-Leveling to [Next Level]",
     "Based on the [Next Level] rubric items I've consistently delivered over two quarters, I'd like to formalize my promotion and move into the $[Target] band.",
     "지난 2개 분기 동안 [다음 레벨] 기준을 지속 충족해 온 만큼, 공식 승진과 함께 [목표액] 밴드로의 이동을 요청드립니다."),
    ("Raise Opener", "Written Follow-Up Summary", "All Archetypes", "Email", "Day +1",
     "Recap: 2027 Compensation Alignment Conversation",
     "Thanks for the thoughtful discussion today. Summarizing the 3 wins and $[Target] benchmark we reviewed so you have an easy brief for leadership/HR.",
     "오늘 의미 있는 면담 감사드립니다. 임원·HR 공유에 활용하실 수 있도록 오늘 나눈 3대 성과와 [목표액] 벤치마크를 간략히 정리해 드립니다."),
    ("Raise Opener", "Off-Cycle Mid-Year Reset", "Flight Risk", "Email", "Off-Cycle",
     "Off-Cycle Comp Calibration Request",
     "Since my scope doubled after the Q3 reorg without a pay adjustment, I'd like to request an off-cycle calibration before 2027 budgets close.",
     "조직 개편 이후 업무 범위가 두 배로 확대되었으나 보상은 그대로여서, 2027 예산 마감 전 수시 조정을 요청드리고자 합니다."),
    ("Objection Rebuttal", "Budget Is Frozen", "All Archetypes", "1:1 Meeting", "Live",
     "Handling 'Budget is frozen'",
     "I understand Q1 cash is tight. Let's lock two things today: (1) a written milestone for a Q3 reset to $[Target], and (2) an immediate non-cash lever (equity/bonus/4-day flex).",
     "1분기 현금 예산이 빠듯한 점 이해합니다. 대신 오늘 두 가지만 확정했으면 합니다: 3분기 [목표액] 재정렬 서면 마일스톤과 즉각 가능한 비현금 보상(스톡·유연근무)입니다."),
    ("Objection Rebuttal", "Everyone Got 3%", "Rainmaker", "1:1 Meeting", "Live",
     "Handling 'Everyone got 3%'",
     "3% tracks inflation, not the [X]x ROI and expanded scope I delivered. I'm asking for an exception review backed by the 1-page Impact Memo.",
     "3%는 물가 반영 수준이지 올해 만든 [X]배 ROI와 확대된 역할에 대한 평가가 아닙니다. 성과 메모를 근거로 예외 심사 상정을 부탁드립니다."),
    ("Objection Rebuttal", "You Are At Top of Band", "Golden Handcuff", "1:1 Meeting", "Live",
     "Handling 'Top of band'",
     "That tells me my impact has outgrown this band. Let's evaluate either moving to the next level band or adding a retention equity grant / sign-on style bonus.",
     "그 말씀은 제 성과가 이미 현재 밴드를 넘어섰다는 뜻이기도 합니다. 상위 레벨 이동 또는 리텐션 보너스·스톡 추가 부여를 검토해 주시면 좋겠습니다."),
    ("Objection Rebuttal", "Wait Until Next Cycle", "Silent Backbone", "1:1 Meeting", "Live",
     "Handling 'Wait 6 months'",
     "I'm happy to hit clear targets over the next 90 days—if we put the exact metrics and the $[Target] payout in writing today with a calendar check-in on [Date].",
     "90일간 명확한 목표를 달성하는 것은 좋습니다. 다만 달성 지표와 [목표액] 인상 조건을 오늘 서면으로 합의하고 [날짜]에 점검 미팅을 잡아두고 싶습니다."),
    ("Objection Rebuttal", "HR Controls The Numbers", "Quiet Giant", "1:1 Meeting", "Live",
     "Handling 'HR decides'",
     "I know HR needs a strong business case from you. What specific metrics or peer benchmarks can I prepare by Friday so you can champion an exception?",
     "HR 승인을 위해 팀장님의 강력한 비즈니스 케이스가 필요하다는 점 압니다. 예외 승인을 밀어주실 수 있게 금요일까지 어떤 수치·근거를 준비해 드릴까요?"),
    ("Objection Rebuttal", "Others Make Less", "Over-Titled Underpaid", "1:1 Meeting", "Live",
     "Handling 'Internal equity'",
     "I want to keep the focus strictly on my external market benchmark and measurable scope rather than peers. Replacing this output externally costs $[MarketP75].",
     "동료 비교보다 제 역할의 대외 시장 기준과 정량 성과에 집중하고 싶습니다. 현재 산출물을 외부에서 대체 채용하려면 [MarketP75] 수준이 필요합니다."),
    ("Objection Rebuttal", "Need More Tenure First", "Early Rocket", "1:1 Meeting", "Live",
     "Handling 'Not enough tenure'",
     "Compensation should track output velocity rather than calendar months. Over the last 6 months I delivered [Next-Level Win]—let's anchor on measurable impact.",
     "보상은 재직 개월 수가 아니라 성과 속도를 따라가야 한다고 생각합니다. 최근 6개월간 상위 레벨 성과를 증명한 만큼 결과 기준으로 평가받고 싶습니다."),
    ("Objection Rebuttal", "Company Missed Targets", "Leverage Architect", "1:1 Meeting", "Live",
     "Handling 'Tough macro year'",
     "I respect the macro constraints. In tighter years retaining high-ROI contributors matters most—could we pair a +[Low]% base bump now with a Q3 revenue-triggered kicker?",
     "거시적 제약은 충분히 이해합니다. 어려운 시기일수록 고효율 핵심 인력 유지가 중요하므로, 우선 +[Low]% 기본급 조정 + 3분기 목표 연동 보너스를 제안드립니다."),
    ("Objection Rebuttal", "Give Me A Number First", "All Archetypes", "1:1 Meeting", "Live",
     "Handling 'What number do you want?'",
     "Based on p50–p75 benchmarks for this scope and my 2026 impact, I'm targeting $[TargetHigh]—and I'd like to land firmly inside the $[TargetLow]–$[TargetHigh] range.",
     "동일 스코프 시장 p50~p75 기준과 올해 성과를 고려해 [상한 목표]를 기준점으로 보고 있으며, [하한]~[상한] 구간에서 합의하길 희망합니다."),
    ("Objection Rebuttal", "Let's Revisit After Project X", "Rainmaker", "1:1 Meeting", "Live",
     "Handling 'After launch'",
     "Love that clarity. Let's send a 3-line recap email confirming that shipping Project X by [Date] triggers the $[Target] comp adjustment automatically.",
     "명확한 기준 감사합니다. [날짜]까지 프로젝트 X 런칭 완료 시 [목표액] 조정이 확정된다는 내용을 3줄 요약 메일로 남겨두겠습니다."),
    ("Counter-Offer", "External Offer Disclosure (Graceful)", "Flight Risk", "1:1 Meeting", "Offer Stage",
     "Transparent Update — Staying vs External Offer",
     "I'm sharing this transparently because staying here is my first choice: I've received an offer at $[Offer] (+[Pct]%). Is there a path to get close enough that staying is an easy yes?",
     "이곳에 남는 것이 1순위이기에 투명하게 공유드립니다. 외부에서 [오퍼액](+[Pct]%) 제안을 받았는데, 잔류를 쉽게 결정할 수 있을 만큼 격차를 좁힐 방법이 있을까요?"),
    ("Counter-Offer", "Countering a New Job Offer (Base)", "All Archetypes", "Email", "Offer Stage",
     "Excited about [Company] — Quick Compensation Question",
     "Thank you for the offer—I'm genuinely excited to join the team. Given my [X] experience and competing market bands, if we can move base from $[Offer] to $[Ask], I'm ready to sign today.",
     "오퍼 감사드리며 팀 합류가 매우 기대됩니다. 보유한 [X] 역량과 시장 밴드를 고려해 기본급을 [오퍼액]에서 [요청액]으로 맞춰주시면 오늘 바로 서명하겠습니다."),
    ("Counter-Offer", "Sign-On Bonus Bridge", "Golden Handcuff", "Email", "Offer Stage",
     "Bridging Unvested Bonus / Equity",
     "If the base band is fixed at $[Offer], a $[SignOn] sign-on bonus would offset the unvested Q1 bonus I'm leaving behind and let me accept immediately.",
     "기본급 밴드가 [오퍼액]으로 고정이라면, 포기해야 하는 1분기 성과급을 보전할 수 있도록 [사이닝액] 사이닝 보너스를 추가해 주시면 즉시 수락하겠습니다."),
    ("Counter-Offer", "Equity / RSU Uplift Ask", "Flight Risk", "Email", "Offer Stage",
     "Aligning Long-Term Equity Upside",
     "I'm thrilled about the long-term upside here. If cash is capped at $[Offer], moving the equity grant from [A] to [B] aligns our incentives for the next 4 years.",
     "장기 성장성을 높게 보고 있습니다. 현금 상한이 [오퍼액]이라면 스톡/RSU 부여 규모를 [A]에서 [B]로 상향해 주시면 4년 장기 인센티브가 완벽히 맞습니다."),
    ("Counter-Offer", "Handling Exploding Offer Deadline", "All Archetypes", "Email", "Offer Stage",
     "Requesting 48h to Review Offer Thoughtfully",
     "I'm very excited about this role and want to make a committed long-term decision. Could we extend the decision window by 48 hours to [Date] so I can review the full package carefully?",
     "이 포지션에 큰 매력을 느끼고 있으며 신중한 장기 결정을 내리고 싶습니다. 패키지 전체를 꼼꼼히 검토할 수 있게 [날짜]까지 48시간만 여유를 주실 수 있을까요?"),
    ("Counter-Offer", "Evaluating Retention Counter-Offer", "Flight Risk", "Internal Checklist", "Offer Stage",
     "Retention Counter-Offer Safety Test",
     "Before accepting a retention counter: verify (1) written effective date, (2) zero resentment from manager, (3) real scope change, not just a 90-day replacement delay.",
     "잔류 카운터오퍼 수락 전 필수 체크: (1) 적용일 서면 확정, (2) 리더의 감정적 앙금 여부, (3) 대체자 뽑을 시간 벌기가 아닌 실질적 역할 격상 여부."),
    ("Non-Cash Levers", "Remote / Hybrid Days Trade-Off", "Golden Handcuff", "1:1 / Email", "Fallback",
     "Flexibility as Part of 2027 Package",
     "Since base increases are capped at [Low]%, moving to 3-day remote saves ~$4,500/yr in commute time & costs and makes this package genuinely competitive for me.",
     "기본급 인상이 [Low]%로 제한된다면, 주 3회 재택 전환을 포함해 주시면 연간 통근 비용·시간 절감 효과가 커서 충분히 만족스러운 패키지가 됩니다."),
    ("Non-Cash Levers", "Performance Bonus Target Kicker", "Rainmaker", "Email", "Fallback",
     "Upside Tied to Measurable 2027 KPIs",
     "Let's keep fixed payroll lean: keep base at $[Low], and add a $[Bonus] performance kicker triggered when we hit [Specific Metric] by Q3.",
     "고정 인건비 부담을 줄이면서 맞추는 방안입니다. 기본급은 [Low]로 두되, 3분기까지 [구체 지표] 달성 시 [보너스] 성과급을 지급하는 구조를 제안드립니다."),
    ("Non-Cash Levers", "Education / AI Tooling Stipend", "Early Rocket", "Email", "Fallback",
     "2027 Upskilling & Tooling Budget",
     "Alongside the base adjustment, could we include a $2,500 annual learning & AI tooling stipend so I can bring new automation workflows directly back to the team?",
     "기본급 조정과 함께 연 300만 원 규모의 교육·AI 툴링 지원금을 포함해 주시면, 학습한 자동화 역량을 팀 생산성에 바로 환원하겠습니다."),
    ("Non-Cash Levers", "Title Upgrade With 6-Month Cash Review", "Over-Titled Underpaid", "Email", "Fallback",
     "Formalizing Title + 6-Month Band Check",
     "If Q1 budget only permits +[Low]%, let's formalize the [Next Title] now and calendar a binding 6-month band alignment review for [Date].",
     "1분기 예산상 +[Low]%만 가능하다면, [상위 직함]을 지금 공식 부여하고 [날짜]에 6개월 밴드 정렬 리뷰를 확정해 두면 좋겠습니다."),
    ("Non-Cash Levers", "Extra Paid Time Off (PTO)", "Silent Backbone", "1:1 / Email", "Fallback",
     "Additional 5 Days PTO in Lieu of Cash",
     "To close part of the gap without hitting payroll caps, adding 5 extra paid days off in 2027 has high personal value and keeps me sustainably sharp.",
     "급여 예산 상한을 넘지 않고 격차를 보완하는 방법으로, 2027년 유급휴가 5일 추가 부여를 제안드립니다."),
    ("Non-Cash Levers", "Spot Bonus for Completed Sprint", "Silent Backbone", "Email", "Fallback",
     "One-Time Spot Bonus for Q4 Delivery",
     "If recurring base is locked until mid-year, would a one-time $[Spot] spot bonus for the Q4 launch be feasible from discretionary budget?",
     "정기 기본급 변경이 상반기까지 어렵다면, 4분기 핵심 런칭 기여에 대한 일회성 [스팟 보너스] 지급이 가능한지 검토 부탁드립니다."),
    ("Recruiter Scripts", "Deflecting Early Salary Question", "All Archetypes", "Email / Call", "Screening",
     "Keeping Anchor High in Recruiter Screen",
     "I'd love to learn more about the exact scope first—could you share the budgeted compensation range for this level so we ensure we're aligned early?",
     "정확한 직무 범위를 먼저 이해하고 싶습니다. 초반 미스매치를 줄이기 위해 이 포지션의 책정 연봉 밴드를 먼저 공유해 주실 수 있을까요?"),
    ("Recruiter Scripts", "Refusing Current Salary Disclosure", "Quiet Giant", "Call / Email", "Screening",
     "Anchoring on Market Value, Not Past Pay",
     "My current compensation reflects an earlier scope, so I'm benchmarking strictly on the market value of this role—targeting $[TargetLow]–$[TargetHigh] total comp.",
     "현재 연봉은 이전 역할 기준이라, 이번 포지션의 시장 가치 기준으로 총보상 [하한]~[상한] 구간을 희망하고 있습니다."),
    ("Recruiter Scripts", "Creating Competing-Offer Urgency", "Flight Risk", "Email", "Final Round",
     "Timeline Update — Final Stages Elsewhere",
     "Quick heads-up: I'm entering final rounds with two other teams next week, though your role remains my top choice. Sharing so we can keep our timeline aligned.",
     "진행 상황 공유드립니다. 다음 주 타사 두 곳과 최종 면접을 앞두고 있으나 이곳이 1순위라, 일정 조율이 가능할지 미리 말씀드립니다."),
    ("Recruiter Scripts", "Asking About Bonus / Equity Structure", "Golden Handcuff", "Call / Email", "Final Round",
     "Clarifying Total Compensation Components",
     "To evaluate the full package accurately, could you share how annual bonus targets, equity vesting, and refresher grants are structured at this level?",
     "패키지를 정확히 검토할 수 있도록 이 레벨의 연간 성과급 기준, 스톡 베스팅 주기 및 리프레시 정책을 공유해 주실 수 있을까요?"),
    ("Follow-Up & Close", "48-Hour Polite Nudge After Ask", "Leverage Architect", "Slack / Email", "Day +3",
     "Checking in on 2027 Comp Alignment",
     "Hi [Manager], following up gently on our conversation—let me know if any extra ROI numbers or benchmark links would help your discussion with leadership.",
     "[팀장님], 지난번 나눈 2027 보상 논의 진행 상황 확인차 연락드립니다. 임원·HR 공유에 추가로 필요한 성과 수치나 자료가 있다면 바로 보내드리겠습니다."),
    ("Follow-Up & Close", "Accepting a Win Graciously", "All Archetypes", "Email", "Close",
     "Thank You — Excited for 2027",
     "Thank you for advocating for the $[Final] adjustment. I genuinely appreciate the trust and am excited to deliver [Top 2027 Goal] in Q1.",
     "[최종액] 조정을 위해 애써주셔서 진심으로 감사드립니다. 신뢰해 주신 만큼 1분기 [핵심 목표] 성과로 확실히 보답하겠습니다."),
    ("Follow-Up & Close", "Written Confirmation of Verbal Promise", "All Archetypes", "Email", "Close",
     "Confirming Our Q3 Comp Milestone Plan",
     "Appreciate our alignment today. Writing down the exact terms we agreed on: hitting [Metric A & B] by [Date] moves base to $[Target]. Let me know if I missed anything!",
     "오늘 합의 내용 감사드립니다. [날짜]까지 [지표 A·B] 달성 시 기본급 [목표액] 조정으로 이해했는데, 빠진 부분이 있다면 알려주세요!"),
    ("Follow-Up & Close", "Graceful Decline of Lowball Offer", "Flight Risk", "Email", "Close",
     "Thank You & Decision on [Role]",
     "Thank you sincerely for the time and offer. Because the final package sits well below my market target, I won't be able to move forward right now—hope our paths cross again.",
     "귀한 시간과 제안에 감사드립니다. 다만 최종 패키지가 제 시장 목표와 큰 차이가 있어 이번에는 합류가 어렵게 되었습니다. 향후 좋은 인연으로 다시 뵙길 바랍니다."),
    ("Freelance / Side", "Annual Retainer Rate Increase (+15%)", "Rainmaker", "Email", "Dec 1–15",
     "2027 Rate Schedule & Priority Retainer Notice",
     "Thanks for an awesome 2026 partnership! Effective Jan 1, 2027, my standard rate moves to $[NewRate]. Existing partners can lock a 10% loyalty discount by confirming Q1 before Dec 20.",
     "2026년 함께해 주셔서 감사드립니다. 2027년 1월 1일부터 신규 단가가 [신규 단가]로 조정됩니다. 기존 파트너사께는 12월 20일까지 1분기 확정 시 10% 우대 혜택을 드립니다."),
    ("Freelance / Side", "Scope-Creep Paid Change Order", "Leverage Architect", "Email", "Active Project",
     "Quick Scope Addition Quote — [Feature]",
     "Happy to add [New Request]! Since it sits outside our original SOW, I can fold it into Sprint 2 for $[AddFee] (+[Days] days). Reply 'approved' and I'll kick it off today.",
     "[신규 요청] 기꺼이 반영 가능합니다. 기존 계약 범위 외 항목이라 [추가 금액](+[일수]일)으로 스프린트 2에 포함해 진행해 드릴 수 있습니다. 승인 회신 주시면 바로 착수하겠습니다.")
]

assert len(SCRIPTS_DATA) == 48, f"Expected 48 scripts, got {len(SCRIPTS_DATA)}"


def build_csv(path: Path):
    headers = [
        "ID", "Category", "Scenario", "Primary Archetype", "Channel",
        "Timing", "Subject / Hook", "Script (English)", "Script (Korean)"
    ]
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(headers)
        for idx, row in enumerate(SCRIPTS_DATA, 1):
            w.writerow([f"RC-S{idx:02d}", *row])


def build_xlsx(path: Path):
    wb = Workbook()

    # Palette
    INK = "141413"
    CREAM = "F7F4ED"
    ALT = "EFEAE0"
    ACCENT = "A63429"
    GREEN = "1E5A3E"
    INPUT_BG = "FFF9E6"
    BORDER_COLOR = "D6CFC2"

    thin = Side(border_style="thin", color=BORDER_COLOR)
    thick_bottom = Side(border_style="medium", color=INK)
    box_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=thin, right=thin, top=thin, bottom=thick_bottom)

    f_title = Font(name="Georgia", size=15, bold=True, color=INK)
    f_sub = Font(name="Calibri", size=10, italic=True, color="57534B")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_bold = Font(name="Calibri", size=10, bold=True, color=INK)
    f_reg = Font(name="Calibri", size=10, color=INK)
    f_accent = Font(name="Calibri", size=11, bold=True, color=ACCENT)
    f_green = Font(name="Calibri", size=11, bold=True, color=GREEN)

    fill_ink = PatternFill("solid", fgColor=INK)
    fill_cream = PatternFill("solid", fgColor=CREAM)
    fill_alt = PatternFill("solid", fgColor=ALT)
    fill_input = PatternFill("solid", fgColor=INPUT_BG)

    # --- Sheet 1: Underpaid Gap & 5-Year Compounding Loss ---
    ws1 = wb.active
    ws1.title = "01_Gap_5Yr_Loss"
    ws1.views.sheetView[0].showGridLines = True

    ws1["A1"] = "RAISECODE 2027 — UNDERPAID GAP & 5-YEAR COMPOUNDING LOSS CALCULATOR"
    ws1["A1"].font = f_title
    ws1["A2"] = "Edit yellow cells only. All formulas auto-calculate in USD (or enter KRW in 만원 consistently)."
    ws1["A2"].font = f_sub

    inputs_s1 = [
        ("Current Annual Base Salary", 112000, "$#,##0", True),
        ("Current Annual Cash Bonus", 8000, "$#,##0", True),
        ("Current Total Cash Compensation", "=B4+B5", "$#,##0", False),
        ("Market p50 Benchmark (Total Cash)", 142000, "$#,##0", True),
        ("Market p75 Benchmark (Total Cash)", 168000, "$#,##0", True),
        ("Your Target Benchmark (Weighted)", "=ROUND(B7+(B8-B7)*0.35,0)", "$#,##0", False),
        ("Estimated Annual Underpaid Gap", "=MAX(0,B9-B6)", "$#,##0", False),
        ("Underpaid Gap (%)", "=IF(B6>0,B10/B6,0)", "0.0%", False),
        ("Expected Annual Raise Growth Rate", 0.04, "0.0%", True),
        ("Opportunity Investment Return Rate", 0.06, "0.0%", True),
        ("Recommended 2027 Ask (Low)", "=ROUND(B6*(1+MAX(0.08,B11*0.75)),0)", "$#,##0", False),
        ("Recommended 2027 Ask (High)", "=ROUND(B6*(1+MAX(0.14,B11*1.12)),0)", "$#,##0", False),
    ]

    ws1["A3"] = "Parameter"
    ws1["B3"] = "Value"
    ws1["C3"] = "Notes"
    for col in ("A", "B", "C"):
        ws1[f"{col}3"].font = f_hdr
        ws1[f"{col}3"].fill = fill_ink
        ws1[f"{col}3"].border = hdr_border

    notes_s1 = [
        "Your current annual base",
        "Expected/actual annual bonus",
        "Auto-sum of base + bonus",
        "Midpoint for your track & tier",
        "Top-quartile peer band",
        "Blended target based on strong wins",
        "Money left on the table every year",
        "Gap relative to current cash",
        "Compounding effect on future raises",
        "Compounded S&P/index opportunity cost",
        "Conservative floor to accept",
        "Confident anchor to open with"
    ]

    for i, ((lbl, val, numfmt, is_in), note) in enumerate(zip(inputs_s1, notes_s1), start=4):
        ws1[f"A{i}"] = lbl
        ws1[f"B{i}"] = val
        ws1[f"C{i}"] = note
        ws1[f"A{i}"].font = f_bold if not is_in else f_reg
        ws1[f"B{i}"].font = f_accent if i == 10 else (f_green if i in (14, 15) else f_bold)
        ws1[f"C{i}"].font = f_sub
        ws1[f"B{i}"].number_format = numfmt
        ws1[f"A{i}"].fill = fill_cream if i % 2 == 0 else fill_alt
        ws1[f"B{i}"].fill = fill_input if is_in else (fill_cream if i % 2 == 0 else fill_alt)
        ws1[f"C{i}"].fill = fill_cream if i % 2 == 0 else fill_alt
        for col in ("A", "B", "C"):
            ws1[f"{col}{i}"].border = box_border

    ws1["A17"] = "5-YEAR COMPOUNDING COST OF STAYING SILENT"
    ws1["A17"].font = f_bold
    headers_yr = ["Year", "Projected Current Track", "Projected Market Track", "Annual Lost Cash", "Compounded Wealth Impact"]
    for idx, h in enumerate(headers_yr, 1):
        c = ws1.cell(row=18, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_ink
        c.border = hdr_border

    for yr in range(1, 6):
        r = 18 + yr
        ws1[f"A{r}"] = f"Year {yr} (202{6+yr})"
        ws1[f"B{r}"] = f"=ROUND($B$6*(1+$B$12)^{yr-1},0)"
        ws1[f"C{r}"] = f"=ROUND($B$9*(1+$B$12)^{yr-1},0)"
        ws1[f"D{r}"] = f"=MAX(0,C{r}-B{r})"
        ws1[f"E{r}"] = f"=ROUND(D{r}*(1+$B$13)^{5-yr},0)"
        for col in ("A", "B", "C", "D", "E"):
            ws1[f"{col}{r}"].border = box_border
            ws1[f"{col}{r}"].font = f_reg
            if col != "A":
                ws1[f"{col}{r}"].number_format = "$#,##0"

    ws1["A24"] = "5-YEAR TOTAL"
    ws1["A24"].font = f_bold
    ws1["B24"] = "=SUM(B19:B23)"
    ws1["C24"] = "=SUM(C19:C23)"
    ws1["D24"] = "=SUM(D19:D23)"
    ws1["E24"] = "=SUM(E19:E23)"
    for col in ("A", "B", "C", "D", "E"):
        ws1[f"{col}24"].border = hdr_border
        ws1[f"{col}24"].fill = fill_alt
        ws1[f"{col}24"].font = f_accent if col in ("D", "E") else f_bold
        if col != "A":
            ws1[f"{col}24"].number_format = "$#,##0"

    for col, w in [("A", 36), ("B", 22), ("C", 34), ("D", 20), ("E", 26)]:
        ws1.column_dimensions[col].width = w

    # --- Sheet 2: Offer vs Counter-Offer Comparison ---
    ws2 = wb.create_sheet("02_Offer_Compare")
    ws2["A1"] = "TOTAL COMPENSATION & COUNTER-OFFER COMPARISON MATRIX"
    ws2["A1"].font = f_title
    ws2["A2"] = "Compare Current Role vs. Negotiated Raise vs. External Offer on true annualized value."
    ws2["A2"].font = f_sub

    hdr2 = ["Compensation Component", "Current Role", "Negotiated Raise", "External Offer", "Delta (Offer vs Current)"]
    for idx, h in enumerate(hdr2, 1):
        c = ws2.cell(row=4, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_ink
        c.border = hdr_border

    rows2 = [
        ("Annual Base Salary", 112000, 128000, 145000),
        ("Expected Annual Bonus", 8000, 12000, 14500),
        ("Annualized Equity / RSU Value", 10000, 15000, 22000),
        ("Sign-On Bonus (Amortized / 2 yrs)", 0, 2500, 7500),
        ("401k / Pension Employer Match", 4480, 5120, 5800),
        ("Commute & Remote Savings Value", 1500, 3500, 4500),
        ("Learning / Stipend / Wellness", 1000, 2500, 2000),
    ]
    for i, (lbl, v1, v2, v3) in enumerate(rows2, start=5):
        ws2[f"A{i}"] = lbl
        ws2[f"B{i}"] = v1
        ws2[f"C{i}"] = v2
        ws2[f"D{i}"] = v3
        ws2[f"E{i}"] = f"=D{i}-B{i}"
        for col in ("A", "B", "C", "D", "E"):
            ws2[f"{col}{i}"].border = box_border
            ws2[f"{col}{i}"].font = f_reg
            if col in ("B", "C", "D"):
                ws2[f"{col}{i}"].fill = fill_input
                ws2[f"{col}{i}"].number_format = "$#,##0"
            elif col == "E":
                ws2[f"{col}{i}"].number_format = "+$#,##0;-$#,##0;$0"

    ws2["A12"] = "TOTAL ANNUALIZED PACKAGE"
    ws2["B12"] = "=SUM(B5:B11)"
    ws2["C12"] = "=SUM(C5:C11)"
    ws2["D12"] = "=SUM(D5:D11)"
    ws2["E12"] = "=D12-B12"
    ws2["A13"] = "% Uplift vs Current"
    ws2["B13"] = 0
    ws2["C13"] = "=IF(B12>0,(C12-B12)/B12,0)"
    ws2["D13"] = "=IF(B12>0,(D12-B12)/B12,0)"
    ws2["E13"] = "=D13-C13"
    ws2["A14"] = "Effective Hourly Rate (2,000 hrs)"
    ws2["B14"] = "=B12/2000"
    ws2["C14"] = "=C12/2000"
    ws2["D14"] = "=D12/2000"
    ws2["E14"] = "=D14-B14"

    for r in (12, 13, 14):
        for col in ("A", "B", "C", "D", "E"):
            ws2[f"{col}{r}"].border = hdr_border if r == 12 else box_border
            ws2[f"{col}{r}"].fill = fill_alt if r == 12 else fill_cream
            ws2[f"{col}{r}"].font = f_green if (r == 12 and col in ("C", "D", "E")) else f_bold
            if col != "A":
                ws2[f"{col}{r}"].number_format = "$#,##0" if r == 12 else ("0.0%" if r == 13 else "$#,##0.00")

    for col, w in [("A", 34), ("B", 18), ("C", 18), ("D", 18), ("E", 24)]:
        ws2.column_dimensions[col].width = w

    # --- Sheet 3: Brag-Doc Impact Log ---
    ws3 = wb.create_sheet("03_Brag_Doc_ROI")
    ws3["A1"] = "2026–2027 BRAG-DOC IMPACT & ROI EVIDENCE LOG"
    ws3["A1"].font = f_title
    ws3["A2"] = "Log 5–8 measurable wins before your review. Total ROI automatically feeds your negotiation anchor."
    ws3["A2"].font = f_sub

    hdr3 = ["Quarter", "Initiative / Ownership", "Metric Type", "Before", "After", "Est. Annual $ Impact", "Stakeholder Witness"]
    for idx, h in enumerate(hdr3, 1):
        c = ws3.cell(row=4, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_ink
        c.border = hdr_border

    sample_wins = [
        ("2026 Q1", "Automated onboarding / reporting workflow", "Cost & Time Saved", "14 hrs/wk manual", "2 hrs/wk automated", 32000, "VP Operations"),
        ("2026 Q2", "Key enterprise account retention rescue", "Revenue Protected", "At-risk churn", "Renewed +15% upsell", 85000, "Head of Sales"),
        ("2026 Q3", "Core checkout / funnel conversion lift", "Revenue Growth", "2.4% CVR", "3.1% CVR", 110000, "Product Director"),
        ("2026 Q4", "Vendor contract renegotiation & tooling audit", "Direct Budget Cut", "$96k/yr spend", "$68k/yr spend", 28000, "Finance Lead"),
        ("2027 Q1", "[Add your next measurable win here]", "Revenue / Cost", "-", "-", 0, "-"),
    ]
    for i, row in enumerate(sample_wins, start=5):
        for j, val in enumerate(row, 1):
            cell = ws3.cell(row=i, column=j, value=val)
            cell.border = box_border
            cell.font = f_reg
            if j == 6:
                cell.fill = fill_input
                cell.number_format = "$#,##0"

    ws3["A11"] = "TOTAL DOCUMENTED ANNUAL IMPACT"
    ws3["A11"].font = f_bold
    ws3["F11"] = "=SUM(F5:F10)"
    ws3["F11"].font = f_green
    ws3["F11"].number_format = "$#,##0"
    ws3["F11"].fill = fill_alt
    ws3["F11"].border = hdr_border
    ws3["A12"] = "ROI MULTIPLE ON YOUR TARGET RAISE"
    ws3["A12"].font = f_bold
    ws3["F12"] = "=IF('01_Gap_5Yr_Loss'!B10>0,F11/'01_Gap_5Yr_Loss'!B10,0)"
    ws3["F12"].font = f_accent
    ws3["F12"].number_format = '0.0"x"'
    ws3["F12"].border = box_border

    for col, w in [("A", 14), ("B", 38), ("C", 18), ("D", 18), ("E", 20), ("F", 22), ("G", 20)]:
        ws3.column_dimensions[col].width = w

    # --- Sheet 4: 30-Day Pre-Review Campaign Tracker ---
    ws4 = wb.create_sheet("04_30Day_Campaign")
    ws4["A1"] = "30-DAY PRE-REVIEW RAISE CAMPAIGN TRACKER"
    ws4["A1"].font = f_title
    ws4["A2"] = "Budgets lock 3-4 weeks BEFORE your formal review meeting. Start on Day -30."
    ws4["A2"].font = f_sub

    hdr4 = ["Milestone", "Window", "Action Step", "Deliverable / Script ID", "Status (Done/Pending)", "Notes"]
    for idx, h in enumerate(hdr4, 1):
        c = ws4.cell(row=4, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_ink
        c.border = hdr_border

    steps4 = [
        ("1. Audit", "Day -30", "Run RaiseCode 2027 audit & fill Sheet 01 + Sheet 03", "Sheet 01 & 03", "Pending", "Anchor on p50–p75"),
        ("2. Market Proof", "Day -25", "Gather 3 external job posts / recruiter comp ranges", "Benchmark PDF/Links", "Pending", "Same tier & scope"),
        ("3. Seed Plant", "Day -21", "Send 1-page Brag-Doc Impact Memo ahead of planning", "RC-S02 / RC-S03", "Pending", "Zero ultimatum tone"),
        ("4. External Option", "Day -18", "Take 2 discreet external intro calls to calibrate true BATNA", "RC-S39 / RC-S40", "Pending", "Confidence multiplier"),
        ("5. Calibration Ask", "Day -14", "Open dedicated 15-min comp alignment conversation", "RC-S09..RC-S14", "Pending", "State target range cleanly"),
        ("6. Written Brief", "Day -13", "Send crisp 5-line recap email manager can forward to HR", "RC-S15", "Pending", "Make championing easy"),
        ("7. Rebuttal Prep", "Day -7", "Print 1-Page Cheat Sheet & rehearse top 3 objections", "RC-S17..RC-S26", "Pending", "Practice 5-sec silence"),
        ("8. Decision / Pivot", "Day 0", "Confirm cash reset OR lock non-cash levers + Q3 written date", "RC-S33..RC-S38", "Pending", "Get effective date in writing"),
    ]
    for i, row in enumerate(steps4, start=5):
        for j, val in enumerate(row, 1):
            c = ws4.cell(row=i, column=j, value=val)
            c.border = box_border
            c.font = f_reg
            if j == 5:
                c.fill = fill_input

    ws4["A14"] = "COMPLETION PROGRESS"
    ws4["A14"].font = f_bold
    ws4["E14"] = '=COUNTIF(E5:E12,"Done")/COUNTA(E5:E12)'
    ws4["E14"].font = f_green
    ws4["E14"].number_format = "0%"
    ws4["E14"].border = hdr_border

    for col, w in [("A", 18), ("B", 12), ("C", 46), ("D", 20), ("E", 20), ("F", 28)]:
        ws4.column_dimensions[col].width = w

    wb.save(path)


def build_playbook_pdf(path: Path):
    doc = SimpleDocTemplate(
        str(path),
        pagesize=letter,
        leftMargin=0.8 * inch,
        rightMargin=0.8 * inch,
        topMargin=0.8 * inch,
        bottomMargin=0.8 * inch,
        title="RaiseCode 2027 — The Complete Salary, Bonus & Counter-Offer Playbook",
        author="QuietStack Labs"
    )

    ink = colors.HexColor("#141413")
    muted = colors.HexColor("#57534B")
    accent = colors.HexColor("#A63429")
    cream = colors.HexColor("#F7F4ED")
    rule = colors.HexColor("#D6CFC2")

    styles = getSampleStyleSheet()
    s_kicker = ParagraphStyle("Kicker", parent=styles["Normal"], fontName="Courier-Bold", fontSize=9, textColor=accent, spaceAfter=6)
    s_cover_title = ParagraphStyle("CoverTitle", parent=styles["Title"], fontName="Times-Bold", fontSize=30, leading=34, textColor=ink, alignment=0, spaceAfter=14)
    s_cover_sub = ParagraphStyle("CoverSub", parent=styles["Normal"], fontName="Helvetica", fontSize=12.5, leading=18, textColor=muted, spaceAfter=18)
    s_h1 = ParagraphStyle("H1", parent=styles["Heading1"], fontName="Times-Bold", fontSize=18, leading=22, textColor=ink, spaceBefore=10, spaceAfter=8)
    s_h2 = ParagraphStyle("H2", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=12, leading=16, textColor=accent, spaceBefore=10, spaceAfter=4)
    s_body = ParagraphStyle("Body", parent=styles["Normal"], fontName="Helvetica", fontSize=10, leading=15, textColor=ink, spaceAfter=7)
    s_quote = ParagraphStyle("Quote", parent=styles["Normal"], fontName="Times-Italic", fontSize=10.5, leading=15, textColor=ink, leftIndent=14, rightIndent=10, backColor=cream, borderPadding=8, spaceAfter=10)

    story = []

    # Page 1: Editorial Cover
    story.append(Spacer(1, 0.5 * inch))
    story.append(Paragraph("QUIETSTACK LABS // 2027 EDITION", s_kicker))
    story.append(Paragraph("RaiseCode 2027:<br/>The Complete Salary, Bonus &amp; Counter-Offer Playbook", s_cover_title))
    story.append(Paragraph(
        "A pragmatic, zero-fluff executive dossier for closing underpaid gaps, anchoring 10%–25% raises, "
        "dismantling 'budget is frozen' objections, and structuring multi-lever total compensation packages in 2027.",
        s_cover_sub
    ))
    story.append(Spacer(1, 0.25 * inch))

    toc_data = [
        ["SECTION", "WHAT YOU WILL EXECUTE"],
        ["01 · The Compounding Math", "Why staying 15% underpaid costs $80,000–$180,000 over 5 years"],
        ["02 · The 8 Leverage Archetypes", "Exact diagnosis, fatal mistakes & tailored opening play for every profile"],
        ["03 · The 30-Day Pre-Review Campaign", "How to win BEFORE budgets lock in December–January"],
        ["04 · The 10 Toughest Objections", "Word-for-word calm rebuttals for frozen budgets, 3% caps & HR walls"],
        ["05 · Counter-Offers & Non-Cash Levers", "Turning external offers, bonuses, equity & remote flex into real value"],
        ["06 · Quick-Reference Scripts Index", "How to pair this PDF with the 48-Script CSV & 4-Sheet Excel Workbook"],
    ]
    toc = Table(toc_data, colWidths=[2.2 * inch, 4.7 * inch])
    toc.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), ink),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Courier-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (1, 1), (1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 9.5),
        ("BACKGROUND", (0, 1), (-1, -1), cream),
        ("GRID", (0, 0), (-1, -1), 0.5, rule),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.append(toc)
    story.append(PageBreak())

    # Section 1: The Compounding Math
    story.append(Paragraph("SECTION 01 // COMPENSATION ECONOMICS", s_kicker))
    story.append(Paragraph("Why One Uncomfortable 15-Minute Conversation Is Worth $100,000+", s_h1))
    story.append(Paragraph(
        "Most professionals underestimate the true cost of being underpaid because they look at a single paycheck. "
        "Corporate compensation is a compounding ledger: every future 4% merit raise, annual bonus percentage, 401(k)/pension match, "
        "and even future recruiter anchor stacks on top of your current base.",
        s_body
    ))
    story.append(Paragraph(
        "<b>The 5-Year Silence Penalty:</b> A $15,000 annual gap at 4% annual raises and 6% invested opportunity return does not cost $75,000 over five years—"
        "it costs roughly <b>$91,500</b> in pre-tax wealth. Closing even half of that gap this Q1 yields a 1,000x+ return on a single afternoon of structured preparation.",
        s_body
    ))
    story.append(Paragraph(
        "<b>Core Principle #1 — Price Replacement Cost, Not Personal Need:</b> Never negotiate from rent, inflation, or effort. "
        "Companies price roles on two numbers only: (1) measurable ROI delivered, and (2) what it costs to recruit, onboard, and ramp your replacement in 2027.",
        s_quote
    ))

    # Section 2: All 8 Leverage Archetypes
    story.append(Paragraph("SECTION 02 // THE 8 LEVERAGE ARCHETYPES", s_kicker))
    story.append(Paragraph("Diagnose Your Exact Posture Before Speaking", s_h1))

    archetypes_summary = [
        ("RC-01 · The Prime Flight Risk", "External market demand outruns your current pay band.",
         "Waiting passively for a 3% annual merit cycle.",
         "Run a calm 21-day market calibration anchored on replacement cost. Keep 1-2 external interviews warm as silent BATNA."),
        ("RC-02 · The Unbilled Rainmaker", "You generate measurable revenue or cost savings, priced like overhead.",
         "Listing busy tasks instead of dollar ROI multipliers.",
         "Open with a 1-page Impact Memo proving 5x-10x ROI between your 2026 wins and your requested raise."),
        ("RC-03 · The Silent Backbone", "Core operations break without you, yet pay stayed frozen.",
         "Assuming leadership remembers invisible fires you extinguished.",
         "Document continuity ownership objectively and request a dedicated comp review 3 weeks prior to cycle lock."),
        ("RC-04 · The Quiet Giant", "Sitting 15%+ below market p50 with compounding losses.",
         "Asking for a timid 5% merit bump that locks in the discount.",
         "Reframe as a structural 'market re-benchmarking', not a routine merit raise. Open external loops as insurance."),
        ("RC-05 · The Over-Titled Underpaid", "Senior title and scope paired with mid-level compensation.",
         "Accepting another title promotion with a verbal 'later' cash promise.",
         "Map your exact job rubric against external p50-p75 salary bands and tie 2027 scope directly to a cash floor."),
        ("RC-06 · The Golden Handcuff", "Base already near/above p50; cash-only asks hit HR ceilings.",
         "Fighting rigid base caps while leaving bonus/equity/flex untapped.",
         "Negotiate a 3-lever package: modest base calibration + bonus cap uplift + equity refresher or 3-day remote."),
        ("RC-07 · The Early Rocket", "Skill velocity outgrew your initial entry offer in 12-24 months.",
         "Believing low tenure disqualifies you from re-leveling.",
         "Anchor on next-level rubric proof delivered over 2 quarters; request formal re-leveling or a written 90-day trigger."),
        ("RC-08 · The Leverage Architect", "Balanced posture; outcome depends on timing & framing.",
         "Bringing up salary for the first time inside the final review meeting.",
         "Execute the 30-Day Pre-Review Campaign cleanly: Impact Memo Day -21, Alignment Ask Day -14, Written Recap Day -13."),
    ]
    for title, desc, mistake, move in archetypes_summary:
        story.append(Paragraph(title, s_h2))
        story.append(Paragraph(f"<b>Diagnosis:</b> {desc} <b>Avoid:</b> {mistake} <b>Winning Move:</b> {move}", s_body))

    story.append(PageBreak())

    # Section 3: The 30-Day Pre-Review Campaign
    story.append(Paragraph("SECTION 03 // EXECUTION TIMELINE", s_kicker))
    story.append(Paragraph("The 30-Day Pre-Review Campaign (Win Before Budgets Lock)", s_h1))
    story.append(Paragraph(
        "By the time your manager sits down in your formal annual review meeting, compensation spreadsheets were approved by Finance "
        "three to four weeks earlier. Negotiating on Review Day is negotiating with a locked vault. Use this exact 4-week cadence instead:",
        s_body
    ))

    cadence = [
        ["WINDOW", "OBJECTIVE", "EXACT ACTION"],
        ["Day -30 to -25", "Build Proof Ledger", "Complete Sheet 01 (Gap) & Sheet 03 (Brag-Doc ROI). Pull 3 peer external ranges."],
        ["Day -21", "Plant the Impact Memo", "Email a clean 1-page summary of 3 quantified 2026 wins (Script RC-S02). Zero ultimatum."],
        ["Day -18", "Calibrate External BATNA", "Take 2 discreet recruiter/hiring manager intro calls. Real options transform your tone."],
        ["Day -14", "Dedicated Alignment Ask", "Book a 15-min comp sync. State your target range calmly anchored on market + ROI."],
        ["Day -13", "Arm Your Champion", "Send a 5-line recap email your manager can forward straight to VP/HR (Script RC-S15)."],
        ["Day -7 to 0", "Close or Pivot Levers", "Hold 5 seconds of silence after stating numbers. If cash stalls, lock non-cash levers + written Q3 date."],
    ]
    t_cad = Table(cadence, colWidths=[1.25 * inch, 1.55 * inch, 4.1 * inch])
    t_cad.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), ink),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Courier-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8.5),
        ("FONTNAME", (0, 1), (1, -1), "Helvetica-Bold"),
        ("FONTNAME", (2, 1), (2, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 9),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, cream]),
        ("GRID", (0, 0), (-1, -1), 0.5, rule),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.append(t_cad)
    story.append(Spacer(1, 0.18 * inch))

    # Section 4: Top 10 Manager Objections & Rebuttals
    story.append(Paragraph("SECTION 04 // OBJECTION MATRIX", s_kicker))
    story.append(Paragraph("The 10 Toughest Manager Objections — & Exact Calm Rebuttals", s_h1))

    objections = [
        ("1. 'Budgets are completely frozen this cycle.'",
         "Pivot immediately to two concrete locks: (a) a written 90-day/Q3 milestone tied to your exact target number, and (b) immediate non-budget levers (equity refresh, title upgrade, 3-day remote, extra PTO)."),
        ("2. 'Everyone is getting the standard 3% merit increase.'",
         "Separate inflation adjustments from scope resets: '3% tracks cost-of-living, not the 8x ROI and expanded ownership I delivered. Can we submit my 1-page Impact Memo for an exception review?'"),
        ("3. 'You're already near the top of your pay band.'",
         "Treat this as promotion proof: 'That confirms my output has outgrown the current band. Let's evaluate moving into the next level band or bridging via retention equity/bonus.'"),
        ("4. 'Let's revisit this in six months.'",
         "Never accept an unmeasured 'later': 'I'm happy to earn it over 90 days—let's put the 2 exact metrics, the dollar target, and a calendar review date in a 3-line email today.'"),
        ("5. 'HR sets the numbers; my hands are tied.'",
         "Turn your manager into an ally: 'I know HR needs an airtight business case from you. What specific ROI numbers or external benchmarks can I send by Friday to make approval effortless?'"),
        ("6. 'Other people on the team make less than that.'",
         "Refuse peer gossip; re-anchor externally: 'I want to stay focused solely on my external market benchmark and measurable impact rather than internal comparisons.'"),
        ("7. 'You haven't been in this role long enough.'",
         "Anchor on output velocity over calendar time: 'In 6 months I delivered next-level outcomes [Win A & B]. Let's evaluate compensation on measurable impact rather than tenure.'"),
        ("8. 'The company missed revenue targets this year.'",
         "Acknowledge reality, then propose variable upside: 'In tighter years retaining high-ROI builders matters most. Let's pair a smaller base move with a Q3 KPI-triggered bonus kicker.'"),
        ("9. 'Give me a number—what do you want?'",
         "Always anchor slightly above your real target using a crisp range: 'Based on p50–p75 benchmarks and 2026 impact, I'm targeting $X—specifically landing within $Low–$High.' Then stop talking."),
        ("10. 'Let's talk again once Project X ships.'",
         "Convert conditional hope into a binding trigger: 'Great—I'll send a short confirmation email noting that shipping Project X by [Date] triggers our agreed $Target adjustment.'"),
    ]
    for obj, reb in objections:
        story.append(Paragraph(f"<b>{obj}</b><br/>{reb}", s_body))

    story.append(PageBreak())

    # Section 5: Counter-Offers & Non-Cash Levers
    story.append(Paragraph("SECTION 05 // ADVANCED LEVERAGE", s_kicker))
    story.append(Paragraph("External Offers, Counter-Offer Math & The 6 Non-Cash Levers", s_h1))
    story.append(Paragraph(
        "<b>The Golden Rule of External Offers:</b> Never bluff an offer you don't hold, and never present a real offer as a threat. "
        "Frame it as loyalty seeking alignment: <i>'Staying here is my first choice, which is why I'm sharing this transparently. "
        "Is there a path to get close enough that staying is an easy yes?'</i>",
        s_body
    ))
    story.append(Paragraph(
        "<b>The Counter-Offer Trap Check:</b> Before accepting a retention match from a current employer, score 3 criteria: "
        "(1) Is the new salary effective date in writing this week? (2) Does your manager show genuine relief rather than resentment? "
        "(3) Did the underlying reason you looked externally (scope, growth, autonomy) also improve?",
        s_body
    ))
    story.append(Paragraph(
        "<b>The 6 Non-Cash Value Levers (When Base Caps Are Rigid):</b><br/>"
        "• <b>Sign-On / Spot Bonus:</b> Comes from a separate one-time discretionary pool (easier for HR to approve than recurring base).<br/>"
        "• <b>Equity / RSU Refresher:</b> High leverage at growth-stage & public companies; negotiate refresh size alongside base.<br/>"
        "• <b>Performance Bonus Kicker:</b> Tie a +5% to +10% cash payout to an explicit Q3 revenue or delivery KPI.<br/>"
        "• <b>Hybrid / Remote Days:</b> Converting 2 commute days/week to remote is worth ~$3,000–$6,000/yr in time & transport.<br/>"
        "• <b>Formal Title + Written 6-Month Band Check:</b> Upgrades your external marketability immediately while locking the next cash review.<br/>"
        "• <b>PTO + AI/Learning Stipend:</b> 5 extra paid days off (~2% of annual pay) + $2,500 upskilling stipend.",
        s_body
    ))

    # Section 6: Bilingual Quick-Start Appendix
    story.append(Paragraph("SECTION 06 // INCLUDED FILES & BILINGUAL WORKFLOW", s_kicker))
    story.append(Paragraph("How to Use Your Complete RaiseCode 2027 Kit", s_h1))
    story.append(Paragraph(
        "1. Open <b>RaiseCode_2027_Comp_Calculator.xlsx</b> in Excel or Google Sheets. Enter your numbers in the yellow cells on Sheet 01 to compute your exact 5-year silence penalty, and log 5 measurable wins on Sheet 03.<br/>"
        "2. Import <b>RaiseCode_2027_48_Scripts_Notion.csv</b> into Notion, Airtable, or Sheets. Filter by your Archetype or Scenario (Pre-Review, Raise Opener, Objection Rebuttal, Counter-Offer, Recruiter, Freelance) in both English and Korean.<br/>"
        "3. Print or pin <b>RaiseCode_2027_QuickStart_CheatSheet.pdf</b> right beside your monitor during live 1:1 or recruiter calls so you hold silence after stating your anchor.",
        s_body
    ))
    story.append(Paragraph(
        "<b>Korean Quick-Check Tip (한국 직장인 협상 핵심):</b> 한국 기업 환경에서는 '시장 시세' 단독 제시보다 "
        "'올해 정량 성과(매출·비용·핵심 프로젝트 안정화) + 2027 핵심 과제 책임 범위 확장 + 시장 밴드 참고'의 3단 논리가 "
        "팀장·임원·HR 결재선 통과율이 가장 높습니다. 포함된 CSV 파일의 48종 국문 스크립트를 상황에 맞게 바로 복사해 활용하세요.",
        s_quote
    ))

    doc.build(story)


def build_cheatsheet_pdf(path: Path):
    doc = SimpleDocTemplate(
        str(path),
        pagesize=letter,
        leftMargin=0.65 * inch,
        rightMargin=0.65 * inch,
        topMargin=0.55 * inch,
        bottomMargin=0.55 * inch,
        title="RaiseCode 2027 — 1-Page Pre-Meeting Negotiation Cheat Sheet",
        author="QuietStack Labs"
    )
    ink = colors.HexColor("#141413")
    accent = colors.HexColor("#A63429")
    cream = colors.HexColor("#F7F4ED")
    rule = colors.HexColor("#D6CFC2")
    styles = getSampleStyleSheet()

    s_k = ParagraphStyle("CK", parent=styles["Normal"], fontName="Courier-Bold", fontSize=8.5, textColor=accent, spaceAfter=3)
    s_t = ParagraphStyle("CT", parent=styles["Title"], fontName="Times-Bold", fontSize=20, leading=23, textColor=ink, alignment=0, spaceAfter=10)
    s_b = ParagraphStyle("CB", parent=styles["Normal"], fontName="Helvetica", fontSize=9.2, leading=13.5, textColor=ink, spaceAfter=6)

    story = [
        Paragraph("RAISECODE 2027 // LIVE CALL DESK CARD", s_k),
        Paragraph("1-Page Pre-Meeting Salary Negotiation Cheat Sheet", s_t),
    ]

    rows = [
        ["PHASE", "YOUR EXACT MOVE (KEEP VISIBLE ON SCREEN)"],
        ["1. Frame (30 sec)", "Lead with 2027 commitment + 2 quantified 2026 wins (revenue, cost, or continuity ROI). Never lead with rent, inflation, or complaints."],
        ["2. Anchor (15 sec)", "State your crisp target number/range (10–20% above your true floor): 'Based on market benchmarks and this scope, I'm targeting $X–$Y.'"],
        ["3. The 5-Sec Silence", "STOP TALKING immediately after naming your number. Do not apologize, soften, or negotiate against yourself while they think."],
        ["4. If 'Budget Frozen'", "Pivot calmly: 'I understand Q1 cash is tight. Let's lock a written Q3 milestone for $X today, plus an immediate non-cash lever (bonus/equity/remote).'"],
        ["5. If 'Wait 6 Months'", "Never leave with a verbal maybe: 'Happy to earn it in 90 days—let's confirm the 2 metrics, the $X target, and a review date in a 3-line email.'"],
        ["6. Fallback Ladder", "1) Base Reset → 2) Sign-On/Spot Bonus → 3) Equity/Bonus Kicker → 4) 3-Day Remote / +5 PTO → 5) Written 6-Month Trigger + Title."],
        ["7. Close & Recap", "Within 2 hours, send a crisp 5-line recap email summarizing wins, agreed target, and next checkpoint so your manager can forward it to HR."],
    ]
    tbl = Table(rows, colWidths=[1.5 * inch, 5.7 * inch])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), ink),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Courier-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8.5),
        ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (1, 1), (1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 9.2),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, cream]),
        ("GRID", (0, 0), (-1, -1), 0.5, rule),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.append(tbl)
    story.append(Spacer(1, 0.16 * inch))
    story.append(Paragraph(
        "<b>Emergency Reset Line (When Caught Off Guard):</b> <i>'I appreciate you sharing that transparently. Let me take 24 hours to review the full numbers thoughtfully, and I'll follow up tomorrow morning with a constructive proposal.'</i>",
        s_b
    ))
    story.append(Paragraph(
        "<b>My Numbers (Fill Before Call):</b>   Current: $__________   |   Market p50: $__________   |   Opening Anchor: $__________   |   Walk-Away Floor: $__________",
        s_b
    ))
    doc.build(story)


# ---------------------------------------------------------------------------
# 3. GUMROAD COVER (1280x720) & THUMBNAIL (600x600) — Editorial Swiss Style
# ---------------------------------------------------------------------------

def load_font(size: int, bold: bool = False, serif: bool = False, mono: bool = False):
    candidates = []
    if serif:
        candidates = ["C:/Windows/Fonts/georgiab.ttf" if bold else "C:/Windows/Fonts/georgia.ttf",
                      "C:/Windows/Fonts/timesbd.ttf" if bold else "C:/Windows/Fonts/times.ttf"]
    elif mono:
        candidates = ["C:/Windows/Fonts/consolab.ttf" if bold else "C:/Windows/Fonts/consola.ttf",
                      "C:/Windows/Fonts/courbd.ttf" if bold else "C:/Windows/Fonts/cour.ttf"]
    else:
        candidates = ["C:/Windows/Fonts/segoeuib.ttf" if bold else "C:/Windows/Fonts/segoeui.ttf",
                      "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf"]
    for p in candidates:
        if os.path.exists(p):
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()


def build_cover_images():
    # Cover 1280x720
    W, H = 1280, 720
    img = Image.new("RGB", (W, H), "#F7F4ED")
    draw = ImageDraw.Draw(img)

    # Outer editorial frame & oxblood top bar
    draw.rectangle([28, 28, W - 28, H - 28], outline="#141413", width=3)
    draw.rectangle([28, 28, W - 28, 42], fill="#A63429")
    draw.rectangle([38, 48, W - 38, H - 38], outline="#D6CFC2", width=1)

    # Left editorial copy
    f_kicker = load_font(18, bold=True, mono=True)
    f_title = load_font(62, bold=True, serif=True)
    f_sub = load_font(24, bold=False)
    f_badge = load_font(17, bold=True, mono=True)
    f_kpi_lbl = load_font(15, bold=True, mono=True)
    f_kpi_val = load_font(34, bold=True, mono=True)

    draw.text((76, 86), "QUIETSTACK LABS  //  2027 COMPENSATION DOSSIER", fill="#A63429", font=f_kicker)
    draw.line([(76, 118), (740, 118)], fill="#141413", width=2)

    draw.text((76, 146), "RaiseCode", fill="#141413", font=f_title)
    draw.text((76, 218), "2027 Playbook", fill="#141413", font=f_title)
    draw.text((76, 308), "Salary Leverage Decoder, 48 EN/KO Scripts,", fill="#57534B", font=f_sub)
    draw.text((76, 342), "4-Sheet Comp Calculator & Counter-Offer Kit", fill="#57534B", font=f_sub)

    # Deliverables tags
    tags = ["PLAYBOOK PDF", "4-SHEET XLSX", "48 NOTION SCRIPTS", "1-PAGE CHEATSHEET"]
    tx, ty = 76, 412
    for idx, t in enumerate(tags):
        tw = 205 if idx % 2 == 0 else 235
        x0 = tx + (0 if idx % 2 == 0 else 220)
        y0 = ty + (0 if idx < 2 else 52)
        draw.rectangle([x0, y0, x0 + tw, y0 + 38], fill="#FDFBF7", outline="#141413", width=2)
        draw.text((x0 + 14, y0 + 9), t, fill="#141413", font=f_badge)

    # Footer note
    draw.text((76, 616), "SPEND $12 TO NEGOTIATE +$6,000 TO +$20,000 IN 2027", fill="#1E5A3E", font=f_kicker)

    # Right Dossier Card Preview
    rx0, ry0, rx1, ry1 = 800, 84, 1214, 636
    draw.rectangle([rx0, ry0, rx1, ry1], fill="#FDFBF7", outline="#141413", width=3)
    draw.rectangle([rx0, ry0, rx1, ry0 + 48], fill="#141413")
    draw.text((rx0 + 22, ry0 + 14), "DOSSIER  //  RC-03", fill="#F7F4ED", font=f_kicker)

    draw.text((rx0 + 26, ry0 + 74), "The Silent", fill="#141413", font=load_font(42, bold=True, serif=True))
    draw.text((rx0 + 26, ry0 + 122), "Backbone", fill="#141413", font=load_font(42, bold=True, serif=True))
    draw.line([(rx0 + 26, ry0 + 186), (rx1 - 26, ry0 + 186)], fill="#D6CFC2", width=2)

    draw.text((rx0 + 26, ry0 + 206), "LEVERAGE SCORE", fill="#57534B", font=f_kpi_lbl)
    draw.text((rx0 + 26, ry0 + 228), "84 / 100", fill="#141413", font=f_kpi_val)

    draw.text((rx0 + 26, ry0 + 292), "EST. ANNUAL PAY GAP", fill="#57534B", font=f_kpi_lbl)
    draw.text((rx0 + 26, ry0 + 314), "-$18,500 / yr", fill="#A63429", font=f_kpi_val)

    draw.text((rx0 + 26, ry0 + 378), "2027 TARGET ASK", fill="#57534B", font=f_kpi_lbl)
    draw.text((rx0 + 26, ry0 + 400), "+14% to +22%", fill="#1E5A3E", font=f_kpi_val)

    draw.rectangle([rx0 + 26, ry0 + 468, rx1 - 26, ry0 + 522], fill="#A63429")
    draw.text((rx0 + 62, ry0 + 484), "INSTANT ZIP DOWNLOAD", fill="#FDFBF7", font=f_badge)

    img.save(IMAGES_DIR / "cover-1280x720.png", "PNG")

    # Thumbnail 600x600
    S = 600
    thumb = Image.new("RGB", (S, S), "#F7F4ED")
    td = ImageDraw.Draw(thumb)
    td.rectangle([20, 20, S - 20, S - 20], outline="#141413", width=4)
    td.rectangle([20, 20, S - 20, 34], fill="#A63429")
    td.text((52, 64), "RAISECODE 2027 // KIT", fill="#A63429", font=load_font(18, bold=True, mono=True))
    td.line([(52, 96), (S - 52, 96)], fill="#141413", width=2)

    td.text((52, 126), "Are You", fill="#141413", font=load_font(56, bold=True, serif=True))
    td.text((52, 192), "Underpaid?", fill="#A63429", font=load_font(56, bold=True, serif=True))
    td.text((52, 274), "2027 Salary Negotiation &", fill="#141413", font=load_font(24, bold=True))
    td.text((52, 308), "Counter-Offer Playbook", fill="#141413", font=load_font(24, bold=True))

    td.rectangle([52, 368, S - 52, 466], fill="#FDFBF7", outline="#141413", width=2)
    td.text((74, 386), "48 EN/KO SCRIPTS  ·  4-SHEET XLSX", fill="#141413", font=load_font(17, bold=True, mono=True))
    td.text((74, 422), "PLAYBOOK PDF  ·  1-PAGE DESK CARD", fill="#1E5A3E", font=load_font(17, bold=True, mono=True))

    td.rectangle([52, 496, S - 52, 552], fill="#141413")
    td.text((134, 513), "NEGOTIATE +10% TO +25%", fill="#F7F4ED", font=load_font(20, bold=True, mono=True))

    thumb.save(IMAGES_DIR / "thumbnail-600.png", "PNG")


# ---------------------------------------------------------------------------
# 4. LISTING.MD, README.MD, AND AUTOMATED TEST SUITES
# ---------------------------------------------------------------------------

LISTING_MD = """# Gumroad Listing — RaiseCode 2027

- **Product Name:** RaiseCode 2027 — Complete Salary Negotiation, Raise & Counter-Offer Playbook Kit
- **Slug:** `raisecode-2027`
- **URL:** `https://playmaster72.gumroad.com/l/raisecode-2027`
- **Price:** `$12` (Cyber Week `CYBER40` = `$7.20`)
- **Cover:** `images/cover-1280x720.png`
- **Thumbnail:** `images/thumbnail-600.png`
- **Release ZIP:** `release/raisecode-2027-v1.0.zip`
- **Live Free Diagnostic Funnel:** `https://quietstack-labs.github.io/raisecode-2027/`

## Summary
One awkward 15-minute review conversation costs professionals $8,000–$20,000 every year—and $90,000+ over 5 years in compounded wealth loss.

**RaiseCode 2027** gives you the exact executive negotiation system built for Q1 2027 merit cycles, promotions, and external counter-offers—complete with bilingual **English + Korean** scripts.

## What's Inside (Instant ZIP Download)
1. **RaiseCode 2027 Editorial Playbook (PDF)** — Deep strategy for all 8 Leverage Archetypes, the 30-Day Pre-Review Campaign (win before budgets lock), counter-offer safety tests, and word-for-word rebuttals to the 10 toughest manager objections (*"budget is frozen"*, *"everyone got 3%"*, *"top of band"*, *"wait 6 months"*).
2. **4-Sheet Total Comp & 5-Year Loss Calculator (Excel / Google Sheets `.xlsx`)** — Auto-calculating underpaid gap & 5-year compounding silence penalty, Offer vs. Counter-Offer side-by-side matrix, Brag-Doc ROI Impact Log, and 30-Day Campaign Tracker.
3. **48 Copy-Paste Negotiation Scripts (`.csv`, Notion/Airtable/Sheets Ready, EN + KO)** — Pre-review seeds, direct raise openers, frozen-budget pivots, recruiter deflections, non-cash levers (equity/bonus/remote/PTO), and freelance retainer rate bumps.
4. **1-Page Pre-Meeting Desk Cheat Sheet (PDF)** — Keep open beside your screen during live calls so you anchor cleanly and never negotiate against yourself.

## Try the Free 60-Second Diagnostic First
Decode your Leverage Score, estimated pay gap, and free custom opener script at:
https://quietstack-labs.github.io/raisecode-2027/
"""

README_MD = """# RaiseCode 2027 — Salary Leverage Decoder & Negotiation Playbook

Live interactive diagnostic (EN / KO, 100% client-side, zero data uploaded):
**https://quietstack-labs.github.io/raisecode-2027/**

Full 2027 Salary Negotiation & Counter-Offer Kit ($12, Cyber Week 40% off with `CYBER40`):
**https://playmaster72.gumroad.com/l/raisecode-2027?offer_code=CYBER40**

## Features
- 8 distinct salary negotiation archetypes (`RC-01` through `RC-08`)
- Bilingual English & Korean UI + USD / KRW (만원) compensation models
- Privacy-masked 9:16 (Story) & 16:9 (Feed/LinkedIn/X) editorial PNG dossier card export
- Shareable peer challenge link (`?ref=...`)
- Zero backend, zero tracking, zero external API keys required
"""

TEST_ENGINE_MJS = r"""import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const Engine = require("../site/engine.js");

let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log(`PASS: ${name}`);
}

test("All 8 archetypes defined with EN and KO copy", () => {
  const keys = Object.keys(Engine.ARCHETYPES);
  assert.equal(keys.length, 8);
  for (const k of keys) {
    assert.ok(Engine.ARCHETYPES[k].en.name.length > 3);
    assert.ok(Engine.ARCHETYPES[k].ko.name.length > 2);
    assert.equal(typeof Engine.ARCHETYPES[k].en.opener, "function");
    assert.equal(typeof Engine.ARCHETYPES[k].ko.opener, "function");
  }
});

test("Underpaid silent backbone classification (USD)", () => {
  const res = Engine.evaluate({
    currency: "USD",
    track: "engineering",
    level: 2,
    tier: "tier1",
    currentPay: 145000,
    monthsSinceRaise: 18,
    quantifiedWin: false,
    teamDependency: true,
    externalDemand: false,
    scarceSkill: false
  });
  assert.equal(res.archetypeId, "silent-backbone");
  assert.ok(res.gapAmount > 30000);
  assert.ok(res.fiveYearLoss > res.gapAmount * 5);
  assert.ok(res.score >= 50 && res.score <= 98);
});

test("Prime flight risk classification", () => {
  const res = Engine.evaluate({
    currency: "USD",
    track: "engineering",
    level: 2,
    tier: "tier1",
    currentPay: 155000,
    monthsSinceRaise: 14,
    quantifiedWin: true,
    teamDependency: true,
    externalDemand: true,
    scarceSkill: true
  });
  assert.equal(res.archetypeId, "flight-risk");
  assert.ok(res.score >= 85);
});

test("Golden handcuff classification when paid above market", () => {
  const res = Engine.evaluate({
    currency: "USD",
    track: "marketing",
    level: 2,
    tier: "tier2",
    currentPay: 195000,
    monthsSinceRaise: 8,
    quantifiedWin: true,
    teamDependency: false,
    externalDemand: false,
    scarceSkill: false
  });
  assert.equal(res.archetypeId, "golden-handcuff");
  assert.equal(res.gapAmount, 0);
});

test("KRW currency formatting & early rocket classification", () => {
  const res = Engine.evaluate({
    currency: "KRW",
    track: "data",
    level: 0,
    tier: "tier1",
    currentPay: 4000,
    monthsSinceRaise: 12,
    quantifiedWin: false,
    teamDependency: false,
    externalDemand: true,
    scarceSkill: false
  });
  assert.equal(res.archetypeId, "early-rocket");
  assert.ok(res.ko.gapFormatted.includes("만원"));
  assert.ok(res.ko.opener.includes("%"));
});

test("Over-titled underpaid classification (Senior/Staff)", () => {
  const res = Engine.evaluate({
    currency: "USD",
    track: "product",
    level: 3,
    tier: "tier2",
    currentPay: 155000,
    monthsSinceRaise: 10,
    quantifiedWin: false,
    teamDependency: false,
    externalDemand: false,
    scarceSkill: true
  });
  assert.equal(res.archetypeId, "over-titled");
});

test("Unbilled rainmaker classification", () => {
  const res = Engine.evaluate({
    currency: "USD",
    track: "sales",
    level: 2,
    tier: "tier2",
    currentPay: 125000,
    monthsSinceRaise: 10,
    quantifiedWin: true,
    teamDependency: false,
    externalDemand: false,
    scarceSkill: false
  });
  assert.equal(res.archetypeId, "rainmaker");
});

test("Quiet giant classification", () => {
  const res = Engine.evaluate({
    currency: "USD",
    track: "finance",
    level: 2,
    tier: "tier1",
    currentPay: 120000,
    monthsSinceRaise: 10,
    quantifiedWin: false,
    teamDependency: false,
    externalDemand: false,
    scarceSkill: false
  });
  assert.equal(res.archetypeId, "quiet-giant");
});

test("Edge cases: zero/negative/NaN salary handled gracefully", () => {
  const res = Engine.evaluate({ currency: "USD", track: "bad", level: 99, tier: "bad", currentPay: -500 });
  assert.ok(res.currentPay >= 20000);
  assert.ok(res.score >= 22 && res.score <= 98);
});

test("Share link encode/decode round-trip & invalid rejection", () => {
  const res = Engine.evaluate({ currency: "USD", track: "engineering", level: 2, tier: "tier1", currentPay: 140000 });
  const qs = Engine.encodeShareParams(res);
  const parsed = Engine.parseShareParams(qs);
  assert.equal(parsed.archetypeId, res.archetypeId);
  assert.equal(parsed.score, res.score);
  assert.equal(Engine.parseShareParams("ref=unknown"), null);
});

test("HTML & config integrity check", () => {
  const html = fs.readFileSync(path.join(process.cwd(), "site", "index.html"), "utf8");
  assert.ok(html.includes("RaiseCode 2027"));
  assert.ok(html.includes("playmaster72.gumroad.com/l/raisecode-2027"));
  assert.ok(html.includes("CYBER40"));
  assert.ok(html.includes("maskSalary"));
});

console.log(`ALL_NODE_TESTS_PASSED (${passed}/${passed})`);
"""

VERIFY_BUNDLE_PY = r"""#!/usr/bin/env python3
'''Verify RaiseCode 2027 release ZIP, PDFs, XLSX formulas, CSV rows, and PNG dimensions.'''
import csv
import io
import zipfile
from pathlib import Path
from PIL import Image
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
ZIP_PATH = ROOT / "release" / "raisecode-2027-v1.0.zip"
COVER_PATH = ROOT / "images" / "cover-1280x720.png"
THUMB_PATH = ROOT / "images" / "thumbnail-600.png"

assert ZIP_PATH.exists() and ZIP_PATH.stat().st_size > 15000, "ZIP missing or too small"

with zipfile.ZipFile(ZIP_PATH, "r") as zf:
    names = set(zf.namelist())
    expected = {
        "RaiseCode_2027_Negotiation_Playbook.pdf",
        "RaiseCode_2027_QuickStart_CheatSheet.pdf",
        "RaiseCode_2027_Comp_Calculator.xlsx",
        "RaiseCode_2027_48_Scripts_Notion.csv",
    }
    assert expected.issubset(names), f"Missing files in ZIP: {expected - names}"

    # Verify PDFs start with %PDF and have substantial bytes
    for pdf_name in ("RaiseCode_2027_Negotiation_Playbook.pdf", "RaiseCode_2027_QuickStart_CheatSheet.pdf"):
        raw = zf.read(pdf_name)
        assert raw.startswith(b"%PDF"), f"{pdf_name} invalid PDF header"
        assert len(raw) > 3000, f"{pdf_name} unexpectedly small ({len(raw)} bytes)"

    # Verify CSV has 48 scripts + header = 49 rows, bilingual
    csv_text = zf.read("RaiseCode_2027_48_Scripts_Notion.csv").decode("utf-8-sig")
    rows = list(csv.reader(io.StringIO(csv_text)))
    assert len(rows) == 49, f"Expected 49 CSV rows (header+48), got {len(rows)}"
    assert all(len(r) == 9 and r[7].strip() and r[8].strip() for r in rows[1:]), "Empty EN/KO cells in CSV"

    # Verify XLSX has 4 sheets & >= 30 live formulas
    wb = load_workbook(io.BytesIO(zf.read("RaiseCode_2027_Comp_Calculator.xlsx")), data_only=False)
    assert len(wb.sheetnames) == 4, f"Expected 4 sheets, got {wb.sheetnames}"
    formula_count = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    assert "#REF!" not in val, f"Broken formula: {val}"
    assert formula_count >= 30, f"Expected >= 30 formulas, found {formula_count}"

# Verify Gumroad cover & thumbnail dimensions
with Image.open(COVER_PATH) as im:
    assert im.size == (1280, 720), f"Cover size mismatch: {im.size}"
with Image.open(THUMB_PATH) as im:
    assert im.size == (600, 600), f"Thumbnail size mismatch: {im.size}"

print(f"PYTHON_BUNDLE_VERIFY_OK (ZIP={ZIP_PATH.stat().st_size}B, CSV=48 scripts, XLSX=4 sheets/{formula_count} formulas, PNGs OK)")
"""


def main():
    # Write web app & workflow
    (SITE_DIR / "config.js").write_text(CONFIG_JS, encoding="utf-8")
    (SITE_DIR / "engine.js").write_text(ENGINE_JS, encoding="utf-8")
    (SITE_DIR / "styles.css").write_text(STYLES_CSS, encoding="utf-8")
    (SITE_DIR / "index.html").write_text(INDEX_HTML, encoding="utf-8")
    (SITE_DIR / "app.js").write_text(APP_JS, encoding="utf-8")
    (WORKFLOW_DIR / "pages.yml").write_text(WORKFLOW_YML, encoding="utf-8")

    # Write docs & tests
    (RELEASE_DIR / "LISTING.md").write_text(LISTING_MD, encoding="utf-8")
    (ROOT / "README.md").write_text(README_MD, encoding="utf-8")
    (TESTS_DIR / "test_engine.mjs").write_text(TEST_ENGINE_MJS, encoding="utf-8")
    (TESTS_DIR / "verify_bundle.py").write_text(VERIFY_BUNDLE_PY, encoding="utf-8")

    # Build sellable assets
    csv_path = RELEASE_DIR / "RaiseCode_2027_48_Scripts_Notion.csv"
    xlsx_path = RELEASE_DIR / "RaiseCode_2027_Comp_Calculator.xlsx"
    playbook_path = RELEASE_DIR / "RaiseCode_2027_Negotiation_Playbook.pdf"
    cheat_path = RELEASE_DIR / "RaiseCode_2027_QuickStart_CheatSheet.pdf"

    build_csv(csv_path)
    build_xlsx(xlsx_path)
    build_playbook_pdf(playbook_path)
    build_cheatsheet_pdf(cheat_path)
    build_cover_images()

    zip_path = RELEASE_DIR / "raisecode-2027-v1.0.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in (playbook_path, cheat_path, xlsx_path, csv_path):
            zf.write(f, arcname=f.name)

    print(f"BUILD_OK: {zip_path} ({zip_path.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
