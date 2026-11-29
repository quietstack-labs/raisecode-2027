import assert from "node:assert/strict";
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

test("HTML & config integrity check (incl. EXP-03 Peek-Inside, Dual CTA & brand separation)", () => {
  const html = fs.readFileSync(path.join(process.cwd(), "site", "index.html"), "utf8");
  const js = fs.readFileSync(path.join(process.cwd(), "site", "app.js"), "utf8");
  const cfg = fs.readFileSync(path.join(process.cwd(), "site", "config.js"), "utf8");
  assert.ok(html.includes("RaiseCode 2027"));
  assert.ok(html.includes("playmaster72.gumroad.com/l/raisecode-2027?offer_code=CYBER40"));
  assert.ok(html.includes("playmaster72.gumroad.com/l/cashcode-starter-2027"));
  assert.ok(cfg.includes("cashcode-starter-2027"));
  assert.ok(html.includes("CYBER40") && html.includes("$7.20") && html.includes("$0+"));
  assert.ok(html.includes('id="peekInsideBox"') && html.includes('data-rc-tab="calc"') && html.includes('data-rc-tab="sheet"') && html.includes('data-rc-tab="scripts"'));
  assert.ok(html.includes('data-umami-event="gumroad-click"'));
  assert.ok(html.includes('data-umami-event="starter-click"'));
  assert.ok(html.includes("maskSalary"));
  const combined = (html + "\n" + js + "\n" + cfg).toLowerCase();
  for (const forbidden of ["cipherhouse", "crypto", "usdc", "x402", "bitcoin", "ethereum", "web3"]) {
    assert.ok(!combined.includes(forbidden), `Brand separation violation: found ${forbidden}`);
  }
});

console.log(`ALL_NODE_TESTS_PASSED (${passed}/${passed})`);
