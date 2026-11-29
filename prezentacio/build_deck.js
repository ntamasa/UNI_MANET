// Prezentáció generátor (pptxgenjs).  Futtatás:  node build_deck.js
// Ábrák: ../riport/figures (make_figures.py állítja elő).
const path = require("path");
const pptxgen = require("pptxgenjs");
const isz = require("image-size");
const sizeOf = isz.imageSize || isz.default || isz;
const { applyTheme } = require(process.env.PPTX_SKILL
  ? path.join(process.env.PPTX_SKILL, "scripts", "apply_theme.js")
  : "./apply_theme.js");

const FIG = path.join(__dirname, "..", "riport", "figures");
const OUT = process.env.DECK_OUT || path.join(__dirname, "prezentacio.pptx");

const THEME = {
  name: "MANET coverage",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1A2230", lt1: "FFFFFF", dk2: "14202E", lt2: "F1F3F6",
    accent1: "257DE0", accent2: "F47230", accent3: "00A88A", accent4: "F2C230",
    accent5: "8A94A0", accent6: "EC4647", hlink: "257DE0", folHlink: "6A4CE2",
  },
};
const HEX = THEME.colors;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.author = "Horánszki Patrik, Nagy Tamás";
pres.title = "MANET-ek részlegesen megfigyelhető világok lefedésére";
const C = pres.SchemeColor;
const ALG = { CADENCE: C.accent1, DADENCE: C.accent2, ISDA: C.accent3 };

const W = 13.333, H = 7.5, MX = 0.6;

// ------------------------------------------------------------------ layouts
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: HEX.dk2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 2.0, w: 8.2, h: 2.0,
      fontSize: 40, bold: true, color: C.background1, valign: "bottom", align: "left", fontFace: THEME.headFontFace },
      text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: MX, y: 4.15, w: 8.2, h: 1.0,
      fontSize: 20, color: C.accent4, valign: "top" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "SECTION_DARK",
  background: { color: HEX.dk2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 2.6, w: 11.5, h: 1.5,
      fontSize: 40, bold: true, color: C.background1, valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: MX, y: 4.2, w: 11.5, h: 0.9,
      fontSize: 20, color: C.accent4, valign: "top" }, text: "" } },
  ],
  slideNumber: { x: W - 1.1, y: H - 0.5, w: 0.6, h: 0.3, fontSize: 10, color: "8A94A0", align: "right" },
});
pres.defineSlideMaster({
  title: "CLOSING_DARK",
  background: { color: HEX.dk2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 0.5, w: 11.5, h: 1.0,
      fontSize: 40, bold: true, color: C.background1, valign: "middle", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: MX, y: 5.9, w: 11.5, h: 0.8,
      fontSize: 26, bold: true, color: C.accent4, valign: "middle" }, text: "" } },
  ],
  slideNumber: { x: W - 1.1, y: H - 0.5, w: 0.6, h: 0.3, fontSize: 10, color: "8A94A0", align: "right" },
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: HEX.lt1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 0.35, w: W - 2 * MX, h: 0.85,
      fontSize: 30, bold: true, color: C.text1, valign: "middle", align: "left" }, text: "" } },
    { text: { text: "Meriaux et al. · arXiv:2512.09495 · MANET demo", options: {
      x: MX, y: H - 0.45, w: 6, h: 0.3, fontSize: 10, color: "8A94A0", margin: 0 } } },
  ],
  slideNumber: { x: W - 1.1, y: H - 0.45, w: 0.5, h: 0.3, fontSize: 10, color: "8A94A0", align: "right" },
});

// ------------------------------------------------------------------ helpers
function img(slide, file, x, y, maxW, maxH, align = "center") {
  const p = path.join(FIG, file);
  const d = sizeOf(p);
  const r = d.width / d.height;
  let w = maxW, h = maxW / r;
  if (h > maxH) { h = maxH; w = maxH * r; }
  const ox = align === "center" ? x + (maxW - w) / 2 : align === "right" ? x + maxW - w : x;
  slide.addImage({ path: p, x: ox, y: y + (maxH - h) / 2, w, h, altText: file });
  return { x: ox, y: y + (maxH - h) / 2, w, h };
}
function badge(slide, x, y, d, label, color, fs = 16) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color }, line: { color, width: 0 } });
  slide.addText(label, { x, y, w: d, h: d, fontSize: fs, bold: true, color: C.background1,
    align: "center", valign: "middle", margin: 0, isTextBox: true });
}
function card(slide, x, y, w, h, fill = C.background2) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08,
    fill: { color: fill }, line: { color: fill, width: 0 } });
}
function title(slide, t) { slide.addText(t, { placeholder: "title" }); }
function content(t, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  title(s, t);
  return s;
}
// numbered step rows: [{h: header, t: text}]
function steps(slide, items, x, y, w, rowH, color) {
  items.forEach((it, i) => {
    const yy = y + i * rowH;
    badge(slide, x, yy + 0.05, 0.5, String(i + 1), color);
    slide.addText([
      { text: it.h, options: { bold: true, breakLine: true, fontSize: 16, color: C.text1 } },
      { text: it.t, options: { fontSize: 14, color: C.text1 } },
    ], { x: x + 0.7, y: yy - 0.02, w: w - 0.7, h: rowH - 0.08, valign: "top", margin: 0, isTextBox: true,
      paraSpaceAfter: 2 });
  });
}
function chip(slide, x, y, w, h, text, color) {
  card(slide, x, y, w, h, C.background2);
  slide.addShape(pres.shapes.OVAL, { x: x + 0.18, y: y + h / 2 - 0.09, w: 0.18, h: 0.18,
    fill: { color }, line: { color, width: 0 } });
  slide.addText(text, { x: x + 0.48, y, w: w - 0.6, h, fontSize: 14, color: C.text1, valign: "middle",
    margin: 0, isTextBox: true });
}

// ================================================================== SLIDES
const S1 = "Bevezetés", S2 = "1. rész – Recap", S3 = "2. rész – Miért jobb?", S4 = "Zárás";

// 1 ---------------------------------------------------------------- title
pres.addSection({ title: S1 });
{
  const s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: S1 });
  s.addText("Mobil ad hoc hálózatok részlegesen megfigyelhető világok lefedésére", { placeholder: "title" });
  s.addText("CADENCE és DADENCE – recap, összevetés, demó", { placeholder: "body" });
  s.addText("Horánszki Patrik · Nagy Tamás · ELTE IK MSc\nCikk: E. Meriaux, S. Wen et al., arXiv:2512.09495 (2025)", {
    x: MX, y: 6.2, w: 8.2, h: 0.75, fontSize: 14, color: "C9D1DC", margin: 0, isTextBox: true });
  img(s, "final_dadence.png", 9.0, 0.6, 3.9, 6.3);
  s.addNotes(
`ÜDVÖZLÉS (≈1 perc)
• Bemutatkozás. A téma Meriaux, Wen és szerzőtársaik 2025-ös cikke: „On Mobile Ad Hoc Networks for Coverage of Partially Observable Worlds” (McGill / MILA / CNRS).
• A kérdés: hogyan telepítsünk mobil robotokat egy ISMERETLEN épületbe / bányába úgy, hogy közösen az egész teret lássák, és közben végig összefüggő kommunikációs hálózatot alkossanak.
• Felépítés: (1) rövid recap a két algoritmusról – CADENCE és DADENCE; (2) miért jobbak a többi módszernél – a cikk 12 000 szimulációja és a saját méréseink alapján; (3) élő demó.
• A jobb oldali kép a saját demonstrátorunk egy DADENCE-futásának végállapota: sárga = lefedett terület, piros pontok = ágensek, zöld vonalak = láthatósági (kommunikációs) élek, zöld négyzet = telepítési pont.`);
}

// 2 ---------------------------------------------------------------- recap 1: problem + key bound
pres.addSection({ title: S2 });
{
  const s = content("Recap: a feladat és a kulcsképlet", S2);
  const items = [
    { h: "Teljes lefedés", t: "Az ismeretlen tér minden pontját lássa legalább egy ágens." },
    { h: "Összefüggés – minden pillanatban", t: "A láthatósági gráf végig összefüggő, a lefedés sosem csökken." },
    { h: "Korlátok", t: "Legfeljebb Nmax ágens és Tmax lépés." },
  ];
  items.forEach((it, i) => {
    const y = 1.45 + i * 1.08;
    card(s, MX, y, 6.9, 0.92);
    badge(s, MX + 0.25, y + 0.2, 0.52, String(i + 1), [C.accent1, C.accent2, C.accent6][i]);
    s.addText([
      { text: it.h, options: { bold: true, fontSize: 17, breakLine: true } },
      { text: it.t, options: { fontSize: 14 } },
    ], { x: MX + 1.0, y: y + 0.06, w: 5.75, h: 0.8, valign: "middle", margin: 0, color: C.text1, isTextBox: true });
  });
  card(s, MX, 4.8, 6.9, 1.85, HEX.dk2);
  s.addText([
    { text: "M", options: { fontSize: 36, bold: true } },
    { text: "valid", options: { fontSize: 20, bold: true, subscript: true } },
    { text: " = (n + 2h − 4) / 2", options: { fontSize: 36, bold: true } },
  ], { x: MX + 0.35, y: 4.9, w: 6.3, h: 0.85, color: C.accent4, valign: "middle", margin: 0, isTextBox: true,
    fontFace: THEME.headFontFace });
  s.addText("Valid sarok = 270°-os sarok, lyukanként a bal-felső kivételével. Ennyi ágens elég ismeretlen világban is – ugyanannyi, mint ismert világban (CGAGP-korlát).",
    { x: MX + 0.35, y: 5.75, w: 6.3, h: 0.8, fontSize: 14, color: C.background1, valign: "top", margin: 0, isTextBox: true });
  img(s, "world_corners.png", 7.9, 1.3, 4.83, 5.65);
  s.addNotes(
`RECAP 1 – A FELADAT (≈1,5 perc)
• A probléma neve: POCGAGP (Partially Observable Cooperative Guard Art Gallery Problem). Mobil robotokat telepítünk egy ISMERETLEN, ortogonális 2D világba.
• Három követelmény: (1) teljes lefedés – „látás” = akadálymentes egyenes (pl. 360°-os LiDAR); (2) a láthatósági (kommunikációs) gráf MINDEN pillanatban összefüggő, és a lefedés nem csökken; (3) Nmax ágens, Tmax lépés.
• Gyökerek egy mondatban: a klasszikus művészeti galéria probléma (AGP) kooperatív változata (CGAGP) offline, ismert térképpel ad (n + 2h − 4)/2-es korlátot; a cikk ezt viszi át online, ismeretlen világra.
• Elméleti eredmények: Lemma 1 – reflex sarkok száma (n + 4h − 4)/2. Tétel 1 – ha minden VALID sarokba (reflex, kivéve lyukanként a bal-felsőt) ágenst teszünk, az összefüggő, teljes lefedést ad; ezek száma (n + 2h − 4)/2. Bizonyítás: a lyukak bal-felső sarkából vékony falat húzunk a külső határig → lyukanként egy reflex sarok eltűnik.
• Az ábra: a 40×40-es tesztpályánk teljes információval (az ágensek ezt nem ismerik). Piros: valid sarkok, zöld rombusz: a lyukak bal-felső sarka. n = 82, h = 3 → (82 + 6 − 4)/2 = 42.`);
}

// 3 ---------------------------------------------------------------- recap 2: the two algorithms
{
  const s = content("Recap: CADENCE és DADENCE dióhéjban", S2);
  const algs = [
    { a: "CADENCE", tag: "centralizált · valid sarkokra épít",
      steps: ["Minden újonnan látott, szabad valid sarokhoz új ágens indul xd-ből.",
        "Legrövidebb úton megy oda, csak a már látott terepen → a háló végig összefüggő.",
        "Leáll, ha minden látott valid sarok foglalt → Tétel 1: teljes lefedés."],
      pro: "gyors (párhuzamos), ≤ (n+2h−4)/2 ágens – Állítás 1",
      con: "központi tervező, sok ágens egyszerre → deallokáció" },
    { a: "DADENCE", tag: "decentralizált · közös cél, lokális döntések",
      steps: ["Közös cél x*: a lefedés határán, mindenkihez átlagosan legközelebb.",
        "Mindenki egy mohó lépést tesz x* felé; ami szétszakítaná a hálót, azt visszavonják (revert).",
        "Ha senki sem tud lépni → új ágens indul (queue-jump, ha xd foglalt)."],
      pro: "a legkevesebb ágens, nincs egyetlen hibapont – Állítás 2–3",
      con: "több lépés kell" },
  ];
  const cw = 5.9, gap = 0.333, y0 = 1.4, ch = 5.3;
  algs.forEach((k, i) => {
    const x = MX + i * (cw + gap), col = ALG[k.a];
    card(s, x, y0, cw, ch);
    badge(s, x + 0.3, y0 + 0.3, 0.6, k.a[0], col, 20);
    s.addText(k.a, { x: x + 1.1, y: y0 + 0.22, w: cw - 1.3, h: 0.48, fontSize: 24, bold: true, color: col,
      fontFace: THEME.headFontFace, margin: 0, valign: "middle", isTextBox: true });
    s.addText(k.tag, { x: x + 1.1, y: y0 + 0.7, w: cw - 1.3, h: 0.3, fontSize: 13, italic: true, color: "5E6875",
      margin: 0, isTextBox: true });
    k.steps.forEach((t, j) => {
      const yy = y0 + 1.3 + j * 0.88;
      s.addShape(pres.shapes.OVAL, { x: x + 0.38, y: yy + 0.06, w: 0.36, h: 0.36, fill: { color: col }, line: { color: col, width: 0 } });
      s.addText(String(j + 1), { x: x + 0.38, y: yy + 0.06, w: 0.36, h: 0.36, fontSize: 12, bold: true, color: C.background1,
        align: "center", valign: "middle", margin: 0, isTextBox: true });
      s.addText(t, { x: x + 0.95, y: yy, w: cw - 1.25, h: 0.8, fontSize: 15, color: C.text1, margin: 0, valign: "top", isTextBox: true });
    });
    s.addShape(pres.shapes.LINE, { x: x + 0.3, y: y0 + 4.05, w: cw - 0.6, h: 0, line: { color: "D5DAE0", width: 1 } });
    s.addText([
      { text: "+  ", options: { bold: true, color: HEX.accent3 } }, { text: k.pro, options: { breakLine: true } },
      { text: "−  ", options: { bold: true, color: HEX.accent6 } }, { text: k.con },
    ], { x: x + 0.38, y: y0 + 4.15, w: cw - 0.7, h: 1.0, fontSize: 14, color: C.text1, margin: 0, valign: "middle",
      paraSpaceAfter: 4, isTextBox: true });
  });
  s.addNotes(
`RECAP 2 – A KÉT ALGORITMUS (≈2,5 perc)
CADENCE – Centralized Agent-Directed Exploration for Network Coverage
• Egy központi tervező mindent tud, amit bármelyik ágens lát. Ha megjelenik egy szabad valid sarok és xd szabad, új ágenst indít, amely a legrövidebb úton, CSAK a már látott területen át megy oda. Lépésenként legfeljebb 1 új ágens, de egyszerre sokan mozognak.
• Leállás: nincs több látott, szabad valid sarok.
• Állítás 1 (bizonyított): legfeljebb M_valid ágens, véges idő, teljes lefedés, végig összefüggő gráf. Bizonyítás indirekt: ha maradna rejtett valid sarok, kölcsönös láthatóság miatt az sem látná a hálót, de a valid sarkok gráfja összefüggő – ellentmondás.
• Ára: menet közben sok ágens (csúcs ≈ Nmax) → a deallokáció a végén visszaküldi a feleslegeseket xd-be.

DADENCE – Decentralized Agent-Directed Exploration for Network Coverage
• Nincs irányító: mindenki ugyanazt a determinisztikus szabályt futtatja a közös megfigyeléseken → üzenetváltás nélküli konszenzus.
• Közös cél x*: a lefedés határán (lefedett cella, nem lefedett szomszéddal) az a cella, amelynek az ágensektől és xd-től mért összes távolsága minimális.
• Mohó lépés x* felé; revert-ciklus: ha a lépések után a gráf nem összefüggő vagy csökkenne a lefedés, lépéseket vonnak vissza. Ha senki sem tud lépni → új ágens; ha xd foglalt → queue-jump (a sor egy cellával előrecsúszik). Opcionális: korai indítás, ha th lépés óta nem nőtt a lefedés.
• Állítás 2: minden pozíció-módosítás után összefüggő a gráf (indukció). Állítás 3: a lefedés nem csökken és véges lépésben nő → végül teljes.
• Ára: mindenki egy célra fut → több lépés. Előnye: nagyon kevés ágens, nincs egyetlen hibapont.
• Átvezetés: most nézzük meg, miért jobbak ezek a többi módszernél.`);
}

// 4 ---------------------------------------------------------------- section divider
pres.addSection({ title: S3 });
{
  const s = pres.addSlide({ masterName: "SECTION_DARK", sectionTitle: S3 });
  s.addText("Miért jobb ez, mint a többi algoritmus?", { placeholder: "title" });
  s.addText("lefedés · hatékonyság · miért működik · saját mérések", { placeholder: "body" });
  ["CADENCE", "DADENCE", "ISDA"].forEach((a, i) => {
    s.addShape(pres.shapes.OVAL, { x: MX + i * 0.55, y: 1.9, w: 0.38, h: 0.38, fill: { color: ALG[a] },
      line: { color: ALG[a], width: 0 } });
  });
  s.addNotes(
`ÁTKÖTÉS (≈15 mp)
• Eddig: mit csinál a két algoritmus. Most: miért jobbak a versenytársaknál – négy szempont: (1) egyáltalán megoldják-e a feladatot (lefedés), (2) mennyire hatékonyak (lépés, ágensszám), (3) miért működnek, (4) a saját méréseink megerősítik-e.`);
}

// 5 ---------------------------------------------------------------- competitors
{
  const s = content("A versenytársak és gyenge pontjaik", S3);
  const cards = [
    { h: "Négyzetrács", tag: "centralizált", t: "Garanciához sűrű rács kell → nagy világokon elfogy a Tmax." },
    { h: "Háromszögrács", tag: "centralizált", t: "Ortogonális világban nem garantál lefedést." },
    { h: "APF – potenciálmező", tag: "decentralizált", t: "Lokális minimumokban ragad; ágenst is veszíthet." },
    { h: "ISDA – frontier", tag: "centralizált", t: "Lefed, de egyszerre egy ágens, véletlen célpont → lassú." },
    { h: "IDQL, VDN – MARL", tag: "decentralizált", t: "Nincs garancia, rosszul általánosít; csak 50×50-en fut." },
    { h: "CADENCE, DADENCE", tag: "a cikk módszerei", t: "Geometriai absztrakció + explicit invariánsok → bizonyított lefedés és összefüggés." },
  ];
  const cw = 3.85, ch = 2.35, gx = 0.3, gy = 0.3;
  cards.forEach((k, i) => {
    const x = MX + (i % 3) * (cw + gx), y = 1.45 + Math.floor(i / 3) * (ch + gy);
    const hi = i === 5;
    card(s, x, y, cw, ch, hi ? HEX.dk2 : C.background2);
    badge(s, x + 0.25, y + 0.28, 0.42, hi ? "✓" : "!", hi ? C.accent3 : C.accent5, 16);
    s.addText(k.h, { x: x + 0.8, y: y + 0.2, w: cw - 0.95, h: 0.45, fontSize: 18, bold: true,
      color: hi ? C.background1 : C.text1, margin: 0, valign: "middle", isTextBox: true });
    s.addText(k.tag, { x: x + 0.8, y: y + 0.62, w: cw - 0.95, h: 0.3, fontSize: 12, italic: true,
      color: hi ? C.accent4 : "5E6875", margin: 0, isTextBox: true });
    s.addText(k.t, { x: x + 0.25, y: y + 1.05, w: cw - 0.5, h: ch - 1.2, fontSize: 15,
      color: hi ? C.background1 : C.text1, margin: 0, valign: "top", isTextBox: true });
  });
  s.addNotes(
`A 7 REFERENCIA-MÓDSZER (≈2 perc)
• Négyzetrács: szabályos rácspontokra telepít. Lefedést csak elég sűrű rács garantál; a cikk szerint nem az ágensszám, hanem az IDŐ fogy el – a 250×250-es világokon bukik.
• Háromszögrács: ortogonális világban a rácspontok nem esnek egymás alá/fölé, így még végtelen idővel sem garantált a lefedés.
• APF (Artificial Potential Field): taszító erők ágensek és akadályok között. Decentralizált, de lokális minimumokban (erőegyensúlyban) megreked; ráadásul nem tartja az összefüggőséget: ≈3·10^5 telepített ágensből ≈200-at elveszített (≈0,067%).
• ISDA (Howard et al., 2002): mindig a lefedés határának egy véletlen pontjára küld egy új ágenst. Lefed, de soros és rossz célpontválasztású → lassú, és több ágens marad.
• MARL – IDQL (független Deep Q-learning, DTDE) és VDN (Value Decomposition Network, CTDE): jutalom = α·lefedett terület − β·ütközés − δ·szétkapcsolódás. Nincs formális garancia, rosszul általánosít, és számítási okokból csak 50×50-es világokon tudták futtatni.
• A cikk két módszere ezzel szemben a geometriára épít (valid sarkok) és EXPLICIT módon kikényszeríti az invariánsokat (revert) – ezért bizonyítható, hogy működik.`);
}

// 6 ---------------------------------------------------------------- coverage chart
{
  const s = content("Csak három módszer fed le minden világot", S3);
  const labels = ["CADENCE", "DADENCE", "ISDA", "Négyzetrács", "Háromszögrács", "APF", "IDQL", "VDN"];
  const vals = [100, 100, 100, 97.9, 98.6, 67.0, 10.6, 10.7];
  s.addChart(pres.charts.BAR, [{ name: "Átlagos lefedettség (%)", labels: labels.slice().reverse(), values: vals.slice().reverse() }], {
    x: MX, y: 1.3, w: 7.9, h: 5.6, barDir: "bar", barGapWidthPct: 45,
    chartColors: vals.slice().reverse().map(v => (v === 100 ? HEX.accent1 : "A9B1BB")),
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0\"%\"", dataLabelFontSize: 12,
    dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt",
    valAxisMinVal: 0, valAxisMaxVal: 118, valAxisMajorUnit: 25, valAxisLabelFontSize: 11, valAxisHidden: true,
    valAxisLabelColor: "5E6875", catAxisLabelColor: HEX.dk1, catAxisLabelFontSize: 13,
    catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    valGridLine: { color: "E3E6EA", size: 0.75 }, catGridLine: { style: "none" },
    showLegend: false, showTitle: true, title: "Átlagos lefedettség, 1500 teszteset (cikk, Fig. 15)",
    titleFontSize: 14, titleColor: HEX.dk1, titleFontFace: "+mn-lt",
  });
  const x0 = 8.9, cw = W - MX - x0;
  card(s, x0, 1.45, cw, 2.6, HEX.dk2);
  s.addText("3 / 8", { x: x0 + 0.3, y: 1.6, w: cw - 0.6, h: 1.2, fontSize: 60, bold: true, color: C.accent4,
    fontFace: THEME.headFontFace, margin: 0, valign: "middle", isTextBox: true });
  s.addText("módszer ért el minden világon 100%-os lefedést", { x: x0 + 0.3, y: 2.85, w: cw - 0.6, h: 1.0,
    fontSize: 16, color: C.background1, margin: 0, valign: "top", isTextBox: true });
  s.addText([
    { text: "300 dungeon × 5 kezdőpont = 1500 teszt", options: { bullet: true, breakLine: true } },
    { text: "8 algoritmus → 12 000 szimuláció", options: { bullet: true, breakLine: true } },
    { text: "Nmax = (n+2h−4)/2, Tmax = 5k / 10k / 30k lépés", options: { bullet: true } },
  ], { x: x0, y: 4.35, w: cw, h: 2.2, fontSize: 14, color: C.text1, margin: 0, valign: "top",
    paraSpaceAfter: 6, isTextBox: true });
  s.addNotes(
`LEFEDETTSÉG – A CIKK KÍSÉRLETE (≈2 perc)
• Kísérlet: 15 000 véletlen „dungeon” világ 3 méretben (50×50, 100×100, 250×250). Mivel a méret rossz komplexitás-mérték (egy 100×100-as lehet bonyolultabb húsz 250×250-esnél), QUADTREE-csúcsszám szerint rendezték őket: 60 komplexitási szint (15 000–74 000 csúcs), szintenként 5 világ → 300 világ, mindegyiken 5 fix véletlen kezdőpont → 1500 teszt / algoritmus, összesen 12 000 szimuláció.
• Erőforrások: Nmax = a CGAGP-korlát (bőkezű), Tmax = 5 000 / 10 000 / 30 000 lépés a méret szerint.
• Eredmény (a cikk 15. ábrájának μ értékei): CSAK a CADENCE, a DADENCE és az ISDA ér el minden világon 100%-ot. Négyzetrács 97,9%, háromszögrács 98,6% – ez közelinek tűnik, de a feladat a TELJES lefedés, ezt nem teljesítik konzisztensen. APF 67%, IDQL 10,6%, VDN 10,7% (és ezek csak 50×50-en!).
• A cikk szóhasználata: a többiek „unsuccessful” algoritmusok – náluk nincs értelme lépésszámot vagy ágensszámot hasonlítani, mert más (könnyebb) problémát oldanak meg.`);
}

// 7 --------------------------------------------------------------- efficiency stats
{
  const s = content("Hatékonyság: CADENCE gyors, DADENCE takarékos", S3);
  const stats = [
    { n: "≈3100", l: "lépéssel kevesebb", sub: "CADENCE a DADENCE-hez képest (átlag)", c: C.accent1 },
    { n: "≈4", l: "végső ágenssel kevesebb", sub: "DADENCE a CADENCE-hez képest", c: C.accent2 },
    { n: "≈79", l: "csúcs ágenssel kevesebb", sub: "DADENCE a CADENCE-hez képest", c: C.accent2 },
  ];
  const cw = 3.75, gap = 0.45;
  stats.forEach((k, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, 1.5, cw, 2.9);
    s.addText(k.n, { x: x + 0.3, y: 1.65, w: cw - 0.6, h: 1.3, fontSize: 60, bold: true, color: k.c,
      fontFace: THEME.headFontFace, margin: 0, valign: "middle", isTextBox: true });
    s.addText(k.l, { x: x + 0.3, y: 2.95, w: cw - 0.6, h: 0.5, fontSize: 18, bold: true, color: C.text1,
      margin: 0, valign: "top", isTextBox: true });
    s.addText(k.sub, { x: x + 0.3, y: 3.5, w: cw - 0.6, h: 0.75, fontSize: 14, color: "5E6875",
      margin: 0, valign: "top", isTextBox: true });
  });
  card(s, MX, 4.75, W - 2 * MX, 1.85, HEX.dk2);
  badge(s, MX + 0.35, 5.35, 0.6, "✓", C.accent3, 20);
  s.addText([
    { text: "Mindkettő jobb az ISDA-nál: ", options: { bold: true, color: HEX.accent4 } },
    { text: "kevesebb lépés és kevesebb végső ágens. A CADENCE és az ISDA is egyesével tölti fel a teret – a különbség csak az elhelyezés: a valid sarok jobb hely, mint egy véletlen határpont." },
  ], { x: MX + 1.25, y: 4.85, w: W - 2 * MX - 1.6, h: 1.65, fontSize: 17, color: C.background1,
    valign: "middle", margin: 0, isTextBox: true });
  s.addNotes(
`HATÉKONYSÁG A SIKERES MÓDSZEREK KÖZÖTT (≈2 perc)
• A cikk számai (16–18. ábra, VI. fejezet), átlag az 1500 teszten:
  – CADENCE kb. 3100 lépéssel kevesebbet használ, mint a DADENCE → gyorsabb.
  – DADENCE kb. 4-gyel kevesebb végső (deallokáció utáni) és kb. 79-cel kevesebb csúcs ágenst használ → takarékosabb.
• Miért? CADENCE: mindenki a saját sarkába megy, párhuzamosan → kevés lépés, de sok ágens egyszerre. DADENCE: közös cél, folyamatos átrendeződés, nincs csúcsokhoz kötve → kevesebb ágens, de lassabb. Elméleti háttér: a csúcsőrökre (vertex guard, mint a CADENCE) rosszabb legrosszabb-eseti korlátok ismertek, mint a pontőrökre ((n−2)/2), és a DADENCE pontőrként viselkedik.
• Mindkettő jobb az ISDA-nál: kevesebb lépés, kevesebb végső ágens; csúcsban az ISDA a CADENCE-nél kevesebbet, de a DADENCE-nél sokkal többet használ.
• A cikk ajánlása: ha az idő számít → CADENCE; ha az ágensszám vagy a decentralizáció → DADENCE.`);
}

// 8 --------------------------------------------------------------- why it works
{
  const s = content("Miért működik? Három ok", S3);
  const cols = [
    { h: "Geometria", t: "A valid sarkok együtt összefüggő, teljes lefedést adnak. Nincs vak keresgélés: tudjuk, hová érdemes ágenst tenni." },
    { h: "Invariánsok", t: "Minden lépés előtt ellenőrzött: nem szakad a háló, nem csökken a lefedés. Nem ragad be, és nem veszít ágenst." },
    { h: "Deallokáció", t: "A felesleges ágensek visszamennek xd-be. CADENCE: deallokáció nélkül Nmax ágens maradna, így kb. a harmada." },
  ];
  const cw = 3.75, gap = 0.45, y = 1.5, ch = 3.3;
  cols.forEach((k, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, y, cw, ch);
    badge(s, x + 0.3, y + 0.3, 0.6, String(i + 1), [C.accent1, C.accent2, C.accent3][i], 20);
    s.addText(k.h, { x: x + 1.1, y: y + 0.3, w: cw - 1.3, h: 0.6, fontSize: 22, bold: true, color: C.text1,
      fontFace: THEME.headFontFace, margin: 0, valign: "middle", isTextBox: true });
    s.addText(k.t, { x: x + 0.3, y: y + 1.15, w: cw - 0.6, h: ch - 1.3, fontSize: 15, color: C.text1,
      margin: 0, valign: "top", isTextBox: true });
  });
  card(s, MX, 5.15, W - 2 * MX, 1.45, "FFF6D6");
  s.addText([
    { text: "65%", options: { bold: true, fontSize: 36, color: HEX.dk1, fontFace: THEME.headFontFace } },
    { text: "   A DADENCE ágenseinek 65%-a (20-ból 13) magától valid sarokba vagy közvetlenül mellé áll, pedig semmit sem tud a sarkokról. A sarok-alapú elhelyezés tehát közel optimális.", options: { fontSize: 15, color: HEX.dk1 } },
  ], { x: MX + 0.35, y: 5.2, w: W - 2 * MX - 0.7, h: 1.35, valign: "middle", margin: 0, isTextBox: true });
  s.addNotes(
`MIÉRT MŰKÖDIK? (≈1,5 perc)
• 1) Geometriai absztrakció: a valid sarkok halmaza bizonyítottan elég (Tétel 1). A CADENCE közvetlenül ezt használja; a DADENCE implicit módon is ide konvergál.
• 2) Explicit invariánsok: a DADENCE revert-ciklusa és az, hogy mindkét módszer csak már látott terepen tervez, garantálja az összefüggőséget és a nem csökkenő lefedést. Az APF és a MARL ezt csak „reméli” – ezért ragad be vagy esik szét.
• 3) Deallokáció (Alg. 3, mohó): egy terminális ágens felesleges, ha nélküle sem csökken a lefedés és összefüggő marad a gráf. A CADENCE-nél ez a csúcs ≈ Nmax ágensszámot erősen visszavágja (cikk 22. ábra); a rácsoknál nélküle szinte semmit sem fednének le; a DADENCE-nél kicsi a nyereség, mert eleve nem telepít feleslegeset.
• Érdekesség (cikk 23. ábra): egy DADENCE-futásban a 20 ágensből 13 valid sarokba vagy mellé került – a legtakarékosabb módszer „magától” is a sarkokat választja → a sarok-elhelyezés közel optimális.`);
}

// 9 --------------------------------------------------------------- reproduction
{
  const s = content("Saját reprodukció: 45 futás, ugyanaz a minta", S3);
  img(s, "bench.png", MX, 1.25, W - 2 * MX, 3.6);
  const chips = [
    { t: "45/45 futás: 100% lefedés, a korlátokon belül", c: C.accent3 },
    { t: "Végső ágens, DADENCE ≤ CADENCE: 15/15 (p ≈ 0,001)", c: C.accent2 },
    { t: "Lépésszám, CADENCE és DADENCE < ISDA: 15/15 (p ≈ 0,0001)", c: C.accent1 },
  ];
  chips.forEach((k, i) => chip(s, MX, 5.05 + i * 0.58, W - 2 * MX, 0.5, k.t, k.c));
  s.addNotes(
`SAJÁT MINI-BENCHMARK (≈2 perc)
• Beállítás: 3 méret (25×25, 40×40, 60×60) × 5 seed × 3 algoritmus = 45 futás; Nmax = M_valid, Tmax = 100·max(H,W); deallokáció be. Mindegyik algoritmus ugyanazon a világon és kezdőponton fut → páros összehasonlítás.
• Eredmény: mind a 45 futás 100%-os lefedéssel zárult.
• Átlagok 60×60-on: lépés – CADENCE 554, DADENCE 946, ISDA 1976; végső ágens – 29,4 / 23,8 / 30,6; csúcs – 85,6 / 26,2 / 30,6 (Nmax átl. 92,4).
• Előjelpróba (15 páros világ): DADENCE végső ágensszáma 11-szer kevesebb, 4-szer egyenlő, 0-szor több, mint a CADENCE-é (p ≈ 0,001); csúcsban 15/15. Mindkét új módszer 15/15 esetben gyorsabb az ISDA-nál (p ≈ 0,0001).
• Őszintén: CADENCE vs. DADENCE lépésszámban összesítve 9:6, ez nem szignifikáns – kis pályán hasonlóak, de 60×60-on mind az 5 esetben a CADENCE gyorsabb. A cikk nagy világain ez a különbség nő (≈3100 lépés).
• Elmélet ellenőrzése: a CADENCE deallokáció nélkül minden világon PONTOSAN M_valid ágenst indított – ahogy a Tétel 1 / Állítás 1 jósolja –, és a csúcs sosem lépte túl Nmax-ot.`);
}

// 10 ---------------------------------------------------------------- progress grid
{
  const s = content("Ugyanaz a pálya, három stratégia", S3);
  const r = img(s, "progress_grid.png", MX, 1.2, 5.7, 5.75, "left");
  const rows = [
    { a: "CADENCE", n: "215 lépés", t: "Sok ágens egyszerre, mindenki a saját sarkába. Csúcs 39 → deallokáció után 13." },
    { a: "DADENCE", n: "308 lépés", t: "Együtt haladnak egy közös cél felé. Végig csak 13 ágens." },
    { a: "ISDA", n: "787 lépés", t: "Egyszerre egy ágens mozog, véletlen határcélra. 15 ágens marad." },
  ];
  const x0 = r.x + r.w + 0.45, cw = W - MX - x0;
  rows.forEach((k, i) => {
    const y = 1.45 + i * 1.83;
    card(s, x0, y, cw, 1.6);
    badge(s, x0 + 0.25, y + 0.25, 0.42, k.a[0], ALG[k.a], 15);
    s.addText(k.a, { x: x0 + 0.8, y: y + 0.2, w: 2.6, h: 0.5, fontSize: 18, bold: true, color: C.text1,
      margin: 0, valign: "middle", isTextBox: true });
    s.addText(k.n, { x: x0 + cw - 2.25, y: y + 0.2, w: 2.0, h: 0.5, fontSize: 18, bold: true, color: ALG[k.a],
      align: "right", margin: 0, valign: "middle", isTextBox: true });
    s.addText(k.t, { x: x0 + 0.25, y: y + 0.75, w: cw - 0.5, h: 0.75, fontSize: 14, color: C.text1,
      margin: 0, valign: "top", isTextBox: true });
  });
  s.addNotes(
`SAJÁT FUTÁS: 40×40, seed 42 (≈1,5 perc)
• Soronként egy algoritmus, oszloponként: ≈30%-os lefedés, ≈70%-os lefedés, végállapot. Sötét = még nem látott, sárga = lefedett, csillag = cél.
• CADENCE: már 70%-nál 30 aktív ágens – mindenki a saját felfedezett sarkába tart. 215 lépés alatt kész; 42 ágenst indít (pontosan M_valid = 42!), csúcs 39, a deallokáció után 13 marad.
• DADENCE: az ágensek együtt mozognak egy közös csillag felé, „vonatként”. 308 lépés, végig 13 ágens – nincs mit deallokálni.
• ISDA (baseline): egyszerre egy ágens, véletlen határcélra → 787 lépés, 15 ágens.
• Egyetlen pályán is látszik a cikk fő mintája: CADENCE a leggyorsabb, DADENCE a legtakarékosabb, ISDA a leglassabb – ugyanaz, mint a 45 futásos benchmarkban és a cikk 1500 tesztjén.`);
}

// 11 --------------------------------------------------------------- history
{
  const s = content("Egy futás időben: lefedettség és ágensszám", S3);
  img(s, "history.png", MX, 1.25, W - 2 * MX, 4.3);
  const cols = [
    { a: "CADENCE", t: "Meredek felfutás, 100% 215 lépésnél. Csúcs 39 ágens, a deallokáció után 13." },
    { a: "DADENCE", t: "Lépcsős, de egyenletes; 308 lépés. Az ágensszám lassan nő, 13-on áll meg." },
    { a: "ISDA", t: "Hosszú platók: egyszerre egy ágens jár. 787 lépés, 15 ágens." },
  ];
  const cw = 3.85, gx = 0.3;
  cols.forEach((k, i) => {
    const x = MX + i * (cw + gx);
    card(s, x, 5.65, cw, 1.15);
    badge(s, x + 0.2, 5.65 + 0.33, 0.48, k.a[0], ALG[k.a], 15);
    s.addText(k.t, { x: x + 0.85, y: 5.7, w: cw - 1.0, h: 1.05, fontSize: 14, color: C.text1, margin: 0,
      valign: "middle", isTextBox: true });
  });
  s.addNotes(
`IDŐBELI LEFUTÁS (40×40, seed 42) (≈1 perc)
• Bal: lefedettség a lépések függvényében. A CADENCE kb. 100 lépés alatt 90% fölé jut, mert párhuzamosan dolgozik. A DADENCE lépcsősen halad – egy-egy lépcső az, amikor a csapat elér egy új határpontot. Az ISDA hosszú platókat mutat: amíg az egyetlen mozgó ágens úton van, a lefedés nem nő (a kis tüskék: a mozgó ágens is lát útközben).
• Jobb: aktív ágensek. A CADENCE ágensszáma gyorsan felmegy 39-ig, majd a deallokáció egyszerre 13-ra vágja. A DADENCE és az ISDA lassan, egyenként növeli.
• Ez szemlélteti a „gyors, de erőforrás-igényes” vs. „takarékos, de lassabb” kompromisszumot.`);
}

// 12 --------------------------------------------------------------- which one + limits
{
  const s = content("Mikor melyiket? És mik a korlátok?", S3);
  const two = [
    { a: "CADENCE", h: "Ha az idő a szűk keresztmetszet", items: ["legkevesebb lépés", "garantált ágenskorlát: (n+2h−4)/2", "kell egy központi koordinátor (egyetlen hibapont)"] },
    { a: "DADENCE", h: "Ha az ágensszám vagy a robusztusság számít", items: ["legkevesebb végső és csúcs ágens", "nincs központi vezérlő", "több lépés kell"] },
  ];
  const cw = 5.9, gap = 0.33;
  two.forEach((k, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, 1.45, cw, 3.0);
    badge(s, x + 0.3, 1.7, 0.55, k.a[0], ALG[k.a], 18);
    s.addText([
      { text: k.a, options: { bold: true, fontSize: 22, color: ALG[k.a], breakLine: true } },
      { text: k.h, options: { fontSize: 15, color: HEX.dk1 } },
    ], { x: x + 1.05, y: 1.6, w: cw - 1.3, h: 0.95, margin: 0, valign: "middle", isTextBox: true });
    s.addText(k.items.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < k.items.length - 1 } })),
      { x: x + 0.35, y: 2.7, w: cw - 0.7, h: 1.6, fontSize: 15, color: C.text1, margin: 0, valign: "top",
        paraSpaceAfter: 6, isTextBox: true });
  });
  card(s, MX, 4.75, W - 2 * MX, 1.85, C.background2);
  s.addText("Korlátok", { x: MX + 0.35, y: 4.85, w: 3, h: 0.45, fontSize: 18, bold: true, color: C.text1,
    margin: 0, isTextBox: true });
  const lim = ["Ortogonális, 2D világ", "Ideális, kölcsönös, korlátlan látás", "Bőkezű Nmax (legrosszabb eseti korlát)", "A decentralizáció robusztussága nem mért"];
  lim.forEach((t, i) => {
    const x = MX + 0.35 + (i % 2) * 6.0, y = 5.4 + Math.floor(i / 2) * 0.55;
    s.addShape(pres.shapes.OVAL, { x, y: y + 0.13, w: 0.2, h: 0.2, fill: { color: C.accent6 }, line: { color: C.accent6, width: 0 } });
    s.addText(t, { x: x + 0.35, y, w: 5.5, h: 0.46, fontSize: 15, color: C.text1, margin: 0, valign: "middle", isTextBox: true });
  });
  s.addNotes(
`DÖNTÉS ÉS KRITIKA (≈1,5 perc)
• A cikk konklúziója: mindkét algoritmus megbízhatóan megoldja a POCGAGP-t, de a választás a céltól függ.
  – CADENCE, ha az idő számít: a legkevesebb lépés, garantált ágenskorlát; viszont kell egy központi koordinátor (egyetlen hibapont).
  – DADENCE, ha kevés ágens van, vagy fontos, hogy ne legyen központi pont (kommunikációs zavar, hardverhiba).
• Korlátok, amiket érdemes kritikusan megemlíteni:
  – Csak ortogonális, 2D világ – a valid sarok fogalma ezen múlik; nem ortogonális vagy 3D terekre újra kell gondolni.
  – Ideális érzékelés: kölcsönös, zajmentes, korlátlan hatótávú rálátás. A valóságban a jel gyengül, és a láthatóság nem mindig szimmetrikus.
  – Nmax a legrosszabb esetre szóló korlát – a valóságban ennyi robot ritkán van; szűkebb kerettel nem vizsgálták.
  – A decentralizáció előnyét (robusztusság) a kiértékelés nem méri.
  – A MARL csak 50×50-en futott, így az összevetés a nagy világokra korlátozott.`);
}

// 13 --------------------------------------------------------------- summary
pres.addSection({ title: S4 });
{
  const s = pres.addSlide({ masterName: "CLOSING_DARK", sectionTitle: S4 });
  s.addText("Összegzés", { placeholder: "title" });
  s.addText("Köszönjük a figyelmet! Kérdések?", { placeholder: "body" });
  const pts = [
    { c: C.accent1, t: "CADENCE: ismeretlen világban is tartja az ismert világra szóló (n+2h−4)/2 korlátot, és a leggyorsabb." },
    { c: C.accent2, t: "DADENCE: decentralizáltan, bizonyítottan összefüggő és teljes; a legkevesebb ágenssel." },
    { c: C.accent3, t: "1500 teszten csak ezek és az ISDA fednek le mindent – a saját 45 futásunk ugyanezt mutatja." },
  ];
  pts.forEach((p, i) => {
    const y = 1.9 + i * 1.15;
    s.addShape(pres.shapes.OVAL, { x: MX, y: y + 0.2, w: 0.42, h: 0.42, fill: { color: p.c }, line: { color: p.c, width: 0 } });
    s.addText(p.t, { x: MX + 0.75, y, w: 11.3, h: 0.82, fontSize: 20, color: C.background1, margin: 0,
      valign: "middle", isTextBox: true });
  });
  s.addNotes(
`ÖSSZEGZÉS (≈1 perc)
• A cikk összeköti a művészeti galéria probléma klasszikus, offline eredményeit egy gyakorlati, online MANET-telepítési feladattal (POCGAGP).
• CADENCE: a valid 270°-os sarkokra épít; ismeretlen világban is tartja az (n+2h−4)/2 korlátot, és a leggyorsabb.
• DADENCE: decentralizált, közös cél + lokális ellenőrzések; bizonyítottan megőrzi az összefüggőséget és a lefedést, és a legkevesebb ágenst használja.
• 1500 tesztvilágon csak ez a kettő és az ISDA fedett le mindent, és mindkét új módszer hatékonyabb az ISDA-nál. A saját demonstrátorunk 45 futása ugyanezt a mintát adja.
• Jövő (a cikk szerint): nem ortogonális és 3D világok, zajos/ellenséges kommunikációs környezet.
• Lehetséges kérdések: „Miért nem elég a háromszögrács 98,6%-a?” → a feladat a 100%, és nincs garancia. „Mi történik, ha egy ágens kiesik?” → a DADENCE-ben nincs egyetlen hibapont, de a cikk ezt nem méri. „Honnan tudják az ágensek a sarkokat?” → az α „fekete doboz” szenzor (pl. LiDAR) adja a látott valid sarkokat.

──────────────────────────────
ÉLŐ DEMÓ (dia nélkül) – A LEGGYORSABBAN BEMUTATHATÓ BEÁLLÍTÁSOK (≈5–7 perc)
Cél: minden fontos jelenség megjelenjen, de egyik futás se tartson 20 mp-nél tovább.

ELŐKÉSZÜLET (az előadás ELŐTT):
• Indítás: dupla katt a run.cmd-re (vagy: .venv\\Scripts\\streamlit run app.py). Böngészőben: http://localhost:8501. Az első futás lassabb (import, cache) → egyszer próbáld ki előre.
• Ha a „Futások összehasonlítása” táblában régi sorok vannak: frissítsd a böngészőt (F5) – új munkamenet, üres tábla.

1) TÉRKÉP (Sidebar → Térkép):
• Szélesség = 25, Magasság = 25, Seed = 36, Lyukak (pillars) gyakorisága = 0,30 → „Generate map”.
• Infósor: n = 50, h = 4, valid sarkok = 27, Nmax = 27. Mondd ki: (50 + 2·4 − 4)/2 = 27 = M_valid. A 4 lyuk miatt jól látszik a bal-felső sarok szabálya.
• A generálás után az Nmax mező 27-et, a Tmax mező 2500-at mutat (= 100·25) – ez az automatikus érték.

2) MEGJELENÍTÉS (Sidebar → Megjelenítés):
• Lépés / frame = 2, Késleltetés = 0,00 s, „Valid sarkok mutatása” = be, „Élek mutatása” = be.
• (Ha még gyorsabb kell: lépés/frame = 5 – a végeredmény ugyanaz, csak kevesebb képkocka.)

3) HÁROM ALAPFUTÁS (Algoritmus panel, Deallocation = be, Nmax és Tmax az automatikus érték):
• CADENCE → Start. Várható: 87 lépés a lefedésig (118 a visszasétálással), ágensek összes/csúcs/végső = 27 / 27 / 10, 100%. Mutasd: üres piros körök = felfedezett valid sarkok; mindenki a saját sarkába megy; a végén a szürke (returning) ágensek visszamennek xd-be = deallokáció. Fontos: pontosan 27 = M_valid ágenst indít.
• DADENCE (early spawn = be) → Start. Várható: 154 lépés (172 a visszasétálással), 11 / 11 / 9, 100%. Mutasd: arany csillag = közös cél x*, az ágensek „vonatként” követik; néha valaki megáll, mert a lépése szétszakítaná a hálót (revert).
• ISDA → lépés/frame = 5 → Start. Várható: 232 lépés, 12 / 12 / 12, 100%. Mutasd: egyszerre csak egy narancs (moving) ágens.
• Görgess le a „Futások összehasonlítása” táblához: CADENCE a leggyorsabb, DADENCE a legtakarékosabb, ISDA a leglassabb = a cikk mintája.
• Közben megmutatható: „Visszajátszás” csúszka, „Download CSV”, „GIF készítése” (pár mp).

4) EXTRÁK – ha van idő (mindegyik < 15 mp; lépés/frame = 5):
• Deallokáció hatása: CADENCE, Deallocation = KI → 87 lépés, 27 / 27 / 27. Pontosan M_valid ágens marad → Tétel 1 élőben; deallokációval csak 10.
• Ágenshatékonyság (a legerősebb pillanat): Nmax = 8.
  – DADENCE → SIKER: 188 lépés, 8 ágens, 100%.
  – CADENCE → BUKÁS: „stalled”, 98,2% lefedés (8 ágens nem elég a sarkokhoz).
  Üzenet: szűkös erőforrásnál a DADENCE nyer.
• Időkorlát: Nmax vissza 27-re, Tmax = 40, CADENCE → „Tmax exceeded”, 85,6% – a Tmax kemény korlát.
• Early spawn: Tmax vissza 2500-ra, DADENCE, early spawn = KI → 200 lépés, 9 / 9 / 9: kevesebb ágens, de lassabb – a korai indítás időt nyer ágensekért cserébe.
• Ne felejtsd: a végén Nmax = 27, Tmax = 2500 visszaállítása (vagy újra „Generate map”, ami visszaállítja az automatikus értékeket).

HA VALAMI ELROMLIK: F5 a böngészőben; vagy a CLI-ből ugyanez: .venv\\Scripts\\python cli.py --size 25 25 --seed 36 --algo dadence  (opciók: --no-dealloc, --no-early-spawn, --n-max 8, --t-max 40, --gif out.gif).`);
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})();
