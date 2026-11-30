// Build the 5-slide strategy deck from outputs/facts.json.
// Usage: node src/06_deck.js   (run from repo root)
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");

const ROOT = path.resolve(__dirname, "..");
const F = JSON.parse(fs.readFileSync(path.join(ROOT, "outputs/facts.json"), "utf8"));
const OUT = path.join(ROOT, "outputs/expansion_deck.pptx");
const APPLY_THEME = process.env.PPTX_APPLY_THEME; // path to apply_theme.js (optional)

const THEME = {
  name: "Mental Health Expansion",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "191919", lt1: "FFFFFF", dk2: "16324A", lt2: "EEF3F6",
    accent1: "257DE0", accent2: "F47230", accent3: "00B894",
    accent4: "F2A600", accent5: "EE7FAC", accent6: "6A4CE2",
    hlink: "257DE0", folHlink: "6A4CE2",
  },
};
const HEX = { navy: "16324A", ice: "EEF3F6", ink2: "5E6B75", grid: "E7E7E7", orange: "F47230",
              blue: "257DE0", mid: "2370CD", light: "9DC8F7" };

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "Mental health expansion: county opportunity assessment";
const C = pres.SchemeColor;

const $m = (v, d = 1) => `$${(v / 1e6).toFixed(d)}M`;
const k = (v) => `${Math.round(v / 1000).toLocaleString("en-US")}k`;
const pct = (v, d = 0) => `${(100 * v).toFixed(d)}%`;
const SRC = "Sources: CDC PLACES 2025 release (BRFSS 2023; KY/PA from 2024 release); HRSA Mental Health HPSA file (Nov 2026 pull); Census ACS 2019-2023 5-yr.";

// ------------------------------------------------------------------ layouts
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: C.text2 },
  objects: [
    { placeholder: { options: { name: "kicker", type: "body", x: 0.5, y: 0.4, w: 9, h: 0.35, fontSize: 12,
        color: C.accent2, bold: true, margin: 0 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.75, w: 9, h: 1.1, fontSize: 26,
        bold: true, color: C.background1, fontFace: THEME.headFontFace, valign: "top", align: "left", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  margin: [0.4, 0.5, 0.45, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9, h: 0.75, fontSize: 22,
        bold: true, color: C.text2, fontFace: THEME.headFontFace, valign: "top", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "source", type: "body", x: 0.5, y: 5.2, w: 8.4, h: 0.3, fontSize: 8,
        color: "5E6B75", margin: 0, valign: "bottom" }, text: "" } },
  ],
  slideNumber: { x: 9.2, y: 5.2, w: 0.3, h: 0.3, fontSize: 8, color: "5E6B75", align: "right" },
});

const sections = ["Answer", "Unmet need", "Ranking", "Market size", "Recommendation"];
let si = 0;
function newSlide(master) {
  pres.addSection({ title: sections[si] });
  return pres.addSlide({ masterName: master, sectionTitle: sections[si++] });
}
const T = (opts) => Object.assign({ isTextBox: true, margin: 0, fontFace: THEME.bodyFontFace }, opts);

// ================================================================== 1. Answer
{
  const s = newSlide("TITLE_DARK");
  s.addText("MENTAL HEALTH EXPANSION  |  COUNTY OPPORTUNITY ASSESSMENT", { placeholder: "kicker" });
  s.addText("Launch telehealth-first in Washington from a Spokane hub: the best mix of unmet need, coverage and scale",
            { placeholder: "title" });
  const tiles = [
    [`${F.adults_dep_m.toFixed(1)}M`, `U.S. adults diagnosed with depression (${pct(F.dep_rate)} of adults)`],
    [`${Math.round(F.hpsa_pop_m)}M`, `people (${pct(F.hpsa_pop_share)}) live in a mental-health shortage area`],
    [`${$m(F.total.tam, 0)}`, "TAM across the top-5 county markets"],
    [`${$m(F.total.som)}`, `Year-3 obtainable revenue, base case (${$m(F.scenarios.Bear.som)}-${$m(F.scenarios.Bull.som)} range)`],
  ];
  tiles.forEach(([big, lab], i) => {
    const x = 0.5 + i * 2.3;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.05, w: 2.1, h: 1.35, rectRadius: 0.08,
      fill: { color: C.background1, transparency: 90 }, line: { color: C.background1, transparency: 75, width: 0.75 },
      objectName: `stat-tile-${i + 1}` });
    s.addText(big, T({ x: x + 0.15, y: 2.15, w: 1.8, h: 0.6, fontSize: 28, bold: true, color: C.accent2,
      fontFace: THEME.headFontFace }));
    s.addText(lab, T({ x: x + 0.15, y: 2.75, w: 1.85, h: 0.6, fontSize: 10.5, color: C.background1, valign: "top" }));
  });
  const m = F.markets;
  s.addText([
    { text: "Where: ", options: { bold: true, color: C.accent2 } },
    { text: `${m.map((x) => x.name).join("; ")} score highest of ${F.n_viable} viable county markets. All five are fully inside a mental-health shortage area.`, options: { breakLine: true } },
    { text: "Why Washington first: ", options: { bold: true, color: C.accent2 } },
    { text: "two of the top three markets (and Thurston at #8) sit under one state license and one payer landscape, so a single telehealth build serves all of them.", options: { breakLine: true } },
    { text: "Ask: ", options: { bold: true, color: C.accent2 } },
    { text: "approve a 90-day validation of payer contracting and clinician supply in WA before committing hub capex." },
  ], T({ x: 0.5, y: 3.65, w: 9, h: 1.5, fontSize: 13, color: C.background1, paraSpaceAfter: 6, valign: "top" }));
  s.addNotes("Answer first. The gap is national (144M people in MH shortage areas). The top five county markets hold a ~$322M TAM, and the base case for a new entrant is ~$5M of revenue by Year 3. Washington gives the cleanest first move: three of the top eight markets under one license.");
}

// ================================================================== 2. Unmet need
{
  const s = newSlide("CONTENT");
  s.addText("Unmet need is largest in big Western and Midwest metros by volume, and most intense per person in the rural South",
            { placeholder: "title" });
  s.addImage({ path: path.join(ROOT, "outputs/figures/map_unmet_need.png"), x: 0.4, y: 1.15, w: 5.4, h: 3.4,
               altText: "U.S. county map of unmet-need adults per 1,000 adults, darker = larger gap; top-5 markets marked." });
  s.addText("Severity-weighted adults with depression in shortage areas, per 1,000 adults", T({ x: 0.5, y: 4.6, w: 5.2,
    h: 0.3, fontSize: 10, italic: true, color: "5E6B75" }));
  const top = F.unmet_top10.slice(0, 8).reverse();
  s.addChart(pres.charts.BAR, [{ name: "Unmet-need adults (000s)", labels: top.map((x) => x.name),
    values: top.map((x) => Math.round(x.unmet / 1000)) }], {
    x: 6.0, y: 1.35, w: 3.6, h: 2.75, barDir: "bar", chartColors: [HEX.mid], barGapWidthPct: 45,
    showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 9, dataLabelColor: "191919",
    dataLabelFormatCode: '#,##0"k"', catAxisLabelFontSize: 9, catAxisLabelColor: "5E6B75",
    catAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt", valAxisHidden: true,
    valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
    catAxisLineShow: false,
  });
  s.addText("Largest absolute gap (adults, 000s)", T({ x: 6.0, y: 1.1, w: 3.6, h: 0.3, fontSize: 12, bold: true, color: C.text2 }));
  s.addText([
    { text: `${F.unmet_m.toFixed(1)}M adults`, options: { bold: true } },
    { text: ` with depression sit in shortage areas (severity-weighted). The top 10 counties hold only ${pct(F.top10_unmet_share)} of that, so the need is spread out, which suits a telehealth model.` },
  ], T({ x: 6.0, y: 4.2, w: 3.6, h: 0.9, fontSize: 11, color: C.text1, valign: "top" }));
  s.addText(SRC + " Unmet need = adults with depression x HPSA population share x HPSA score/25.", { placeholder: "source" });
  s.addNotes(`Highest per-person intensity: ${F.percap_top.map((x) => `${x.name} (${Math.round(x.per1k)}/1k)`).join("; ")}. These are small rural counties: high need but thin scale, so they suit telehealth reach rather than a clinic hub.`);
}

// ================================================================== 3. Ranking
{
  const s = newSlide("CONTENT");
  s.addText("Five counties lead once need, shortage, payer coverage and demographics are weighed together",
            { placeholder: "title" });
  const t = F.opp_top10.slice().reverse();
  const keys = [["need_scale", "Need scale 25%"], ["supply_gap", "Supply gap 25%"], ["prevalence", "Prevalence 10%"],
                ["insured", "Insured 15%"], ["income", "Income 10%"], ["working_age", "Working age 15%"]];
  s.addChart(pres.charts.BAR, keys.map(([kk, nm]) => ({ name: nm, labels: t.map((x) => `${x.name}  ${x.score.toFixed(1)}`),
    values: t.map((x) => +x[kk].toFixed(1)) })), {
    x: 0.4, y: 1.1, w: 5.9, h: 4.0, barDir: "bar", barGrouping: "stacked", barGapWidthPct: 40,
    chartColors: ["257DE0", "F47230", "00B894", "F2A600", "EE7FAC", "6A4CE2"],
    showLegend: true, legendPos: "b", legendFontSize: 9, legendFontFace: "+mn-lt", legendColor: "5E6B75",
    catAxisLabelFontSize: 9.5, catAxisLabelColor: "191919", catAxisLabelFontFace: "+mn-lt",
    valAxisMaxVal: 100, valAxisMinVal: 0, valAxisMajorUnit: 20, valAxisLabelFontSize: 8, valAxisLabelColor: "5E6B75",
    valAxisLabelFontFace: "+mn-lt", valGridLine: { color: "E7E7E7", size: 0.5 }, catGridLine: { style: "none" },
  });
  // method card
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.55, y: 1.15, w: 3.0, h: 2.05, rectRadius: 0.06,
    fill: { color: C.background2 }, line: { type: "none" }, objectName: "method-card" });
  s.addText([
    { text: "How the score works", options: { bold: true, fontSize: 12, color: C.text2, breakLine: true } },
    { text: "Each factor becomes a national percentile rank across 3,143 counties, then is weighted to a 0-100 score. ", options: { breakLine: false } },
    { text: `Screen: at least 25k adults with depression (${F.n_viable} viable markets), enough scale for an outpatient hub.` },
  ], T({ x: 6.7, y: 1.25, w: 2.75, h: 1.9, fontSize: 10.5, color: C.text1, valign: "top", paraSpaceAfter: 4 }));
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.55, y: 3.35, w: 3.0, h: 1.75, rectRadius: 0.06,
    fill: { color: C.background2 }, line: { type: "none" }, objectName: "robustness-card" });
  const m = Object.fromEntries(F.markets.map((x) => [x.name.split(",")[0], x.ranks]));
  s.addText([
    { text: "Robust to the weights?", options: { bold: true, fontSize: 12, color: C.text2, breakLine: true } },
    { text: "Spokane, Kenton and Kitsap stay in the top 6 under all five weight sets tested. ", options: {} },
    { text: `Salt Lake drops to #${m["Salt Lake"].payer_led} when payer mix is weighted up (12% uninsured), and Santa Cruz to #${m["Santa Cruz"].need_led} under need-led weights.` },
  ], T({ x: 6.7, y: 3.45, w: 2.75, h: 1.6, fontSize: 10.5, color: C.text1, valign: "top" }));
  s.addText(SRC + " Supply gap = HPSA population share x HPSA score/25.", { placeholder: "source" });
  s.addNotes("Weight sets tested: Base, Equal, Need-led, Payer-led, Scale-led (see data/processed/weight_sensitivity.csv). Weights can be changed live on the Scoring tab of the model.");
}

// ================================================================== 4. Market size
{
  const s = newSlide("CONTENT");
  s.addText(`The top five hold a ${$m(F.total.tam, 0)} TAM; a new entrant can realistically capture about ${$m(F.total.som)} a year by Year 3`,
            { placeholder: "title" });
  // funnel
  const fun = [["TAM", F.total.tam, "Adults with diagnosed depression x 40% with active annual need x $1,600 per patient", 3.1, HEX.light],
               ["SAM", F.total.sam, "Working-age, insured, seeking treatment (55%), reachable by telehealth/outpatient (85%)", 2.45, HEX.mid],
               ["SOM", F.total.som, `4% share by Year 3, raised in shortage areas: ${Math.round(F.total.som_pts).toLocaleString("en-US")} patients, ~${Math.round(F.total.ftes)} clinicians`, 1.8, HEX.orange]];
  fun.forEach(([lab, v, desc, w, col], i) => {
    const y = 1.2 + i * 1.12;
    const x = 0.5 + (3.1 - w) / 2;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.62, rectRadius: 0.06, fill: { color: col },
      line: { type: "none" }, objectName: `funnel-${lab}` });
    s.addText(`${lab}  ${$m(v, v < 1e7 ? 1 : 0)}`, T({ x, y, w, h: 0.62, align: "center", valign: "middle", fontSize: 15,
      bold: true, color: i === 0 ? "16324A" : "FFFFFF" }));
    s.addText(desc, T({ x: 0.5, y: y + 0.65, w: 3.1, h: 0.42, fontSize: 9, color: "5E6B75", align: "center", valign: "top" }));
  });
  // table
  const hdr = ["County", "TAM", "SAM", "SOM", "Patients", "Clinicians"].map((h) => ({ text: h,
    options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy }, align: h === "County" ? "left" : "right" } }));
  const rows = F.markets.map((x) => [x.name + (x.data_year === 2022 ? "*" : ""), $m(x.tam), $m(x.sam), $m(x.som, 2),
    Math.round(x.som_pts).toLocaleString("en-US"), x.ftes.toFixed(1)]);
  rows.push(["Total", $m(F.total.tam), $m(F.total.sam), $m(F.total.som, 2),
    Math.round(F.total.som_pts).toLocaleString("en-US"), F.total.ftes.toFixed(1)]);
  const body = rows.map((r, i) => r.map((c, j) => ({ text: String(c), options: { align: j ? "right" : "left",
    bold: i === rows.length - 1, fill: { color: i === rows.length - 1 ? "EEF3F6" : "FFFFFF" } } })));
  s.addTable([hdr, ...body], { x: 4.0, y: 1.2, w: 5.5, colW: [1.55, 0.8, 0.8, 0.8, 0.8, 0.75], fontSize: 10.5,
    fontFace: THEME.bodyFontFace, color: "191919", border: { type: "solid", pt: 0.5, color: "D9D9D9" }, rowH: 0.3,
    margin: [0, 0.06, 0, 0.06], valign: "middle" });
  // scenario strip
  s.addText("Scenarios (Year-3 SOM, top-5 total)", T({ x: 4.0, y: 3.55, w: 5.5, h: 0.3, fontSize: 12, bold: true, color: C.text2 }));
  ["Bear", "Base", "Bull"].forEach((nm, i) => {
    const sc = F.scenarios[nm];
    const x = 4.0 + i * 1.88;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 3.9, w: 1.74, h: 1.05, rectRadius: 0.06,
      fill: { color: nm === "Base" ? "FDE3D5" : "EEF3F6" }, line: { type: "none" }, objectName: `scenario-${nm}` });
    s.addText([
      { text: nm, options: { bold: true, fontSize: 11, color: "16324A", breakLine: true } },
      { text: $m(sc.som), options: { bold: true, fontSize: 18, color: "191919", breakLine: true } },
      { text: `${Math.round(sc.pts).toLocaleString("en-US")} patients`, options: { fontSize: 9.5, color: "5E6B75" } },
    ], T({ x: x + 0.12, y: 3.95, w: 1.5, h: 0.95, valign: "middle" }));
  });
  s.addText("Bear / Base / Bull: active need 30/40/50%, $1,200/$1,600/$2,000 per patient, seeking care 45/55/65%, share 2/4/6%. *Kenton uses 2022 BRFSS. Model: outputs/market_model.xlsx",
            { placeholder: "source" });
  s.addNotes("TAM counts all adults with diagnosed depression who have an active care need in a given year. SAM narrows that to the 18-64, insured, treatment-seeking population that a telehealth or outpatient model can reach. SOM applies a new entrant's Year-3 share, lifted in proportion to shortage intensity. Salt Lake alone is about half of the SOM.");
}

// ================================================================== 5. Sensitivity + recommendation
{
  const s = newSlide("CONTENT");
  s.addText("Share and the active-need rate swing the answer most, so phase the rollout and validate before scaling",
            { placeholder: "title" });
  s.addText("Year-3 SOM ($M, top-5): market share x revenue per patient", T({ x: 0.5, y: 1.1, w: 4.9, h: 0.3,
    fontSize: 12, bold: true, color: C.text2 }));
  const ss = F.sens_share_rev;
  const all = ss.vals.flat(); const lo = Math.min(...all), hi = Math.max(...all);
  const shade = (v) => { // light -> mid blue sequential, text stays ink
    const t = (v - lo) / (hi - lo); const a = [238, 243, 246], b = [157, 200, 247];
    return a.map((c, i) => Math.round(c + t * (b[i] - c)).toString(16).padStart(2, "0")).join("").toUpperCase(); };
  const head = [{ text: "Share \\ $/pt", options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy } } },
    ...ss.cols.map((c) => ({ text: `$${(c / 1000).toFixed(1)}k`, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy }, align: "center" } }))];
  const grid = ss.rows.map((r, i) => [{ text: pct(r), options: { bold: true, fill: { color: "EEF3F6" } } },
    ...ss.vals[i].map((v, j) => ({ text: (v / 1e6).toFixed(1), options: { align: "center", fill: { color: shade(v) },
      bold: r === 0.04 && ss.cols[j] === 1600, color: "191919",
      border: r === 0.04 && ss.cols[j] === 1600 ? { type: "solid", pt: 2, color: HEX.orange } : undefined } }))]);
  s.addTable([head, ...grid], { x: 0.5, y: 1.45, w: 4.9, colW: [0.98, ...Array(7).fill(0.56)], fontSize: 10.5,
    fontFace: THEME.bodyFontFace, rowH: 0.3, border: { type: "solid", pt: 0.5, color: "FFFFFF" }, valign: "middle",
    margin: [0, 0.04, 0, 0.04] });
  s.addText([
    { text: "Each point of share is worth ~", options: {} },
    { text: `${$m(F.total.som / 4, 2)}`, options: { bold: true } },
    { text: `. The active-need conversion (25-55%) alone moves SOM between ${$m(F.sens_need_seek_min)} and ${$m(F.sens_need_seek_max)}. Orange box = base case.` },
  ], T({ x: 0.5, y: 3.4, w: 4.9, h: 0.75, fontSize: 10.5, color: C.text1, valign: "top" }));
  // recommendation steps
  const steps = [
    ["1", "Washington (months 0-12)", "Spokane outpatient hub plus WA-wide telehealth into Kitsap and Thurston. One license, three top-8 markets."],
    ["2", "Salt Lake City (months 9-18)", "Largest prize (about half of SOM), but its rank depends on payer weighting. Confirm rates first."],
    ["3", "Kenton KY and Santa Cruz CA (18+)", "Kenton via the Cincinnati metro (KY + OH licenses); Santa Cruz telehealth-only, given CA real-estate costs."],
  ];
  s.addText("Recommended sequence", T({ x: 5.75, y: 1.1, w: 3.8, h: 0.3, fontSize: 12, bold: true, color: C.text2 }));
  steps.forEach(([n, h, d], i) => {
    const y = 1.45 + i * 0.92;
    s.addShape(pres.shapes.OVAL, { x: 5.75, y, w: 0.4, h: 0.4, fill: { color: HEX.orange }, line: { type: "none" }, objectName: `step-${n}` });
    s.addText(n, T({ x: 5.75, y, w: 0.4, h: 0.4, align: "center", valign: "middle", fontSize: 13, bold: true, color: "FFFFFF" }));
    s.addText([{ text: h, options: { bold: true, breakLine: true, color: "16324A" } }, { text: d, options: { color: "191919" } }],
      T({ x: 6.3, y: y - 0.04, w: 3.25, h: 0.88, fontSize: 10.5, valign: "top" }));
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 4.25, w: 9.05, h: 0.8, rectRadius: 0.06, fill: { color: "EEF3F6" },
    line: { type: "none" }, objectName: "next-steps" });
  s.addText([
    { text: "Next 90 days: ", options: { bold: true, color: "16324A" } },
    { text: "(1) payer-rate and network-gap diligence in WA and UT; (2) competitor and provider census (NPPES, CMS telehealth claims) to replace the HPSA proxy; (3) clinician recruiting test, since the base case needs about 27 FTEs. Go/no-go on the Spokane hub at day 90." },
  ], T({ x: 0.65, y: 4.3, w: 8.75, h: 0.7, fontSize: 10.5, color: C.text1, valign: "middle" }));
  s.addText("Sensitivity holds all other inputs at Base. Full grids (need x seeking, share x shortage uplift): Sensitivity tab of outputs/market_model.xlsx.",
            { placeholder: "source" });
  s.addNotes("The model is linear in share and price, so the risk lies in the inputs, not the math. The biggest unknowns are how much of the PLACES lifetime-diagnosis population needs care in a given year, and the share achievable against telehealth incumbents. Both are testable within 90 days.");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (APPLY_THEME) {
    const { applyTheme } = require(APPLY_THEME);
    await applyTheme(OUT, THEME);
  }
  console.log("wrote", OUT);
})();
