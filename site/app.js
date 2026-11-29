// RaiseCode 2027 — UI Controller, Bilingual i18n, and 9:16 / 16:9 Editorial PNG Card Renderer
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
      heroSub: "A 60-second private-banking style compensation audit. Calculate your estimated underpaid gap, 5-year compounding loss, negotiation archetype, and exact opener script—your salary inputs stay in your browser.",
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
      btnShareX: "Share on X ↗",
      btnShareThreads: "Share on Threads ↗",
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
      ledger1Val: "60초 · 연봉 입력값은 브라우저에서 처리",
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
      btnShareX: "X에 결과 공유 ↗",
      btnShareThreads: "Threads에 공유 ↗",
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
    btnShareX: document.getElementById("btnShareX"),
    btnShareThreads: document.getElementById("btnShareThreads"),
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

  if (els.btnShareX) {
    els.btnShareX.addEventListener("click", () => {
      if (!state.lastResult) return;
      const base = Config.siteUrl || window.location.origin + window.location.pathname;
      const url = `${base}?${Engine.encodeShareParams(state.lastResult)}`;
      const r = state.lastResult;
      const arch = (r.archetype && (r.archetype.name?.[state.lang] || r.archetype.name?.en || r.archetype.title?.[state.lang] || r.archetype.title?.en)) || r.archetypeId || "2027 RaiseCode";
      const score = r.leverageScore ?? r.score ?? "";
      const text = state.lang === "ko"
        ? `내 2027 연봉 협상 레버리지: ${arch} (${score}점) — 60초 무료 시장가치 진단`
        : `My 2027 RaiseCode salary leverage: ${arch} (Score ${score}/100) — check your underpaid gap in 60s`;
      window.open(`https://twitter.com/intent/tweet?text=${encodeURIComponent(text)}&url=${encodeURIComponent(url)}`, "_blank", "noopener,noreferrer");
    });
  }

  if (els.btnShareThreads) {
    els.btnShareThreads.addEventListener("click", () => {
      if (!state.lastResult) return;
      const base = Config.siteUrl || window.location.origin + window.location.pathname;
      const url = `${base}?${Engine.encodeShareParams(state.lastResult)}`;
      const r = state.lastResult;
      const arch = (r.archetype && (r.archetype.name?.[state.lang] || r.archetype.name?.en || r.archetype.title?.[state.lang] || r.archetype.title?.en)) || r.archetypeId || "2027 RaiseCode";
      const score = r.leverageScore ?? r.score ?? "";
      const text = state.lang === "ko"
        ? `내 2027 연봉 협상 레버리지: ${arch} (${score}점) — 60초 무료 시장가치 진단 ${url}`
        : `My 2027 RaiseCode salary leverage: ${arch} (Score ${score}/100) — check your underpaid gap in 60s ${url}`;
      window.open(`https://www.threads.net/intent/post?text=${encodeURIComponent(text)}`, "_blank", "noopener,noreferrer");
    });
  }

  if (Config.buyUrl && els.buyCta) {
    els.buyCta.href = Config.buyUrl;
  }
  const starterCtaEl = document.getElementById("starterCta");
  if (Config.starterKitUrl && starterCtaEl) {
    starterCtaEl.href = Config.starterKitUrl;
  }

  // EXP-03: Interactive Peek Inside the Kit (Comp Calc + 1p Desk Sheet + Verbatim Scripts)
  let rcBump = 0.14;
  function renderRcPeekCalc() {
    const baseInput = document.getElementById("rcPeekBase");
    if (!baseInput) return;
    const base = Number(baseInput.value) || 120000;
    const yr1 = Math.round(base * rcBump);
    // 5-year compounding gain assuming 5% baseline annual merit growth
    let yr5 = 0;
    for (let y = 0; y < 5; y++) yr5 += yr1 * Math.pow(1.05, y);
    yr5 = Math.round(yr5);
    const monthlyNet = Math.round((yr1 * 0.75) / 12);
    const roi = Math.round(yr1 / 7.2);
    document.getElementById("rcPeekBaseVal").textContent = `$${base.toLocaleString("en-US")}`;
    document.getElementById("rcPeekYr1").textContent = `+$${yr1.toLocaleString("en-US")}`;
    document.getElementById("rcPeekYr5").textContent = `+$${yr5.toLocaleString("en-US")}`;
    document.getElementById("rcPeekMo").textContent = `+$${monthlyNet.toLocaleString("en-US")}/mo`;
    document.getElementById("rcPeekRoi").textContent = `${roi.toLocaleString("en-US")}×`;
  }

  function syncRcPeekI18n() {
    const isKo = state.lang === "ko";
    const set = (id, text) => { const el = document.getElementById(id); if (el) el.textContent = text; };
    set("rcPeekEyebrow", isKo ? "키트 내부 미리보기 · 1페이지 인터랙티브 샘플" : "PEEK INSIDE THE KIT · LIVE 1-PAGE SAMPLE PREVIEW");
    set("rcTabCalc", isKo ? "01 · 보상 계산기 XLSX" : "01 · Comp Calc XLSX");
    set("rcTabSheet", isKo ? "02 · 1페이지 미팅 치트시트" : "02 · 1-Page Desk Sheet");
    set("rcTabScripts", isKo ? "03 · 한·영 협상 스크립트" : "03 · Verbatim EN/KO Scripts");
    set("rcStarterOr", isKo ? "또는 $0+ 무료 스타터로 먼저 시작 ($5 권장)" : "OR START FREE ($0+ PWYW · $5 SUGGESTED)");
    set("starterCta", isKo ? "$0+ 무료 스타터 키트 받기 (XLSX + 1p PDF) →" : "Get $0+ Free Starter Kit (XLSX + 1p PDF) →");
    set("rcStarterNote", isKo ? "잠금 수식 10-오퍼 사이드인컴 계산기 + 48시간 런칭 시트 · 연봉 협상과 병행하는 수익 레버리지." : "Locked 10-Offer Side-Income Calculator + 48H Launch Sheet · Build backup leverage while negotiating your raise.");
  }

  document.querySelectorAll("[data-rc-tab]").forEach((tab) => {
    tab.addEventListener("click", () => {
      const target = tab.getAttribute("data-rc-tab");
      document.querySelectorAll("[data-rc-tab]").forEach((b) => {
        const active = b.getAttribute("data-rc-tab") === target;
        b.classList.toggle("active", active);
        b.setAttribute("aria-selected", String(active));
      });
      const map = { calc: "rcPaneCalc", sheet: "rcPaneSheet", scripts: "rcPaneScripts" };
      Object.entries(map).forEach(([k, id]) => {
        const pane = document.getElementById(id);
        if (pane) pane.hidden = k !== target;
      });
    });
  });

  document.querySelectorAll(".rc-preset").forEach((btn) => {
    btn.addEventListener("click", () => {
      rcBump = Number(btn.getAttribute("data-bump")) || 0.14;
      document.querySelectorAll(".rc-preset").forEach((b) => b.classList.toggle("active", b === btn));
      renderRcPeekCalc();
    });
  });

  const rcBaseSlider = document.getElementById("rcPeekBase");
  if (rcBaseSlider) rcBaseSlider.addEventListener("input", renderRcPeekCalc);

  document.querySelectorAll(".rc-mini-copy").forEach((btn) => {
    btn.addEventListener("click", () => {
      copyText(btn.getAttribute("data-rc-copy") || "", I18N[state.lang].copiedScript);
    });
  });

  if (els.btnLangEn) els.btnLangEn.addEventListener("click", syncRcPeekI18n);
  if (els.btnLangKo) els.btnLangKo.addEventListener("click", syncRcPeekI18n);

  // Initial currency & default input sync
  els.curUsd.classList.toggle("active", state.currency === "USD");
  els.curKrw.classList.toggle("active", state.currency === "KRW");
  els.currentPay.value = state.currency === "KRW" ? 7200 : 142000;
  applyI18n();
  renderRcPeekCalc();
  syncRcPeekI18n();
})();
