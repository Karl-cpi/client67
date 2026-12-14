// Plakat "Widerstand im Nationalsozialismus" als A2-PowerPoint (eine Folie)
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.SKILL_DIR + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "plakat.pptx";

// Nur drei Farben auf weißem Papier:
// Anthrazit für Text, gedecktes Dunkelblau für Überschriften/Nummern/Zitat, Hellgrau für Flächen.
const INK = "262626";
const RED = "2E4A66"; // gedecktes Dunkelblau (Akzentfarbe)
const GREY_BG = "E9E9E9";

const THEME = {
  name: "Widerstand Plakat",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: INK, lt1: "FFFFFF", dk2: RED, lt2: GREY_BG,
    accent1: RED, accent2: INK, accent3: GREY_BG,
    accent4: RED, accent5: INK, accent6: GREY_BG,
    hlink: RED, folHlink: INK,
  },
};

const pres = new pptxgen();
pres.defineLayout({ name: "A2_HOCH", width: 16.54, height: 23.39 });
pres.layout = "A2_HOCH";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "Nicht alle machten mit! Widerstand im Nationalsozialismus";
pres.subject = "Plakat Geschichte";

const HEAD = "Cambria";
const BODY = "Calibri";
const M = 0.75;
const W = 16.54;
const CW = W - 2 * M;

const s = pres.addSlide();
s.background = { color: "FFFFFF" };

let n = 0;
const id = (p) => `${p}_${++n}`;
const txt = (text, o) =>
  s.addText(text, { isTextBox: true, margin: 0, valign: "top", fontFace: BODY, color: INK, objectName: id("text"), ...o });
const rect = (o) => s.addShape(pres.shapes.RECTANGLE, { line: { type: "none" }, objectName: id("flaeche"), ...o });

// ---------- Kopf ----------
const LW = 9.55;
txt("WIDERSTAND IM NATIONALSOZIALISMUS 1933–1945", {
  x: M, y: M, w: LW, h: 0.4, fontSize: 20, bold: true, color: RED, charSpacing: 2,
});
txt("NICHT ALLE\nMACHTEN MIT!", {
  x: M, y: 1.25, w: LW, h: 2.15, fontFace: HEAD, fontSize: 74, bold: true, lineSpacingMultiple: 0.88,
});
txt(
  "Wer sich gegen das NS-Regime stellte, riskierte Haft oder den Tod. Die Gestapo verfolgte politische Gegner, Millionen Juden wurden ermordet. Menschen im Widerstand wollten den Krieg und die Verbrechen beenden und Hitler und die NSDAP stürzen.",
  { x: M, y: 3.55, w: LW - 0.2, h: 1.05, fontSize: 18, lineSpacingMultiple: 1.0 }
);

const RX = M + LW + 0.45;
const RW = W - M - RX;
rect({ x: RX, y: M, w: RW, h: 1.75, fill: { color: INK } });
txt(
  [
    { text: "AKTIVER WIDERSTAND", options: { bold: true, fontSize: 19, charSpacing: 1, breakLine: true } },
    { text: "Man handelt, mit oder ohne Gewalt: Proteste, Reden, Flugblätter, Attentate.", options: { fontSize: 18 } },
  ],
  { x: RX + 0.3, y: M + 0.25, w: RW - 0.6, h: 1.3, color: "FFFFFF", paraSpaceAfter: 4 }
);
s.addShape(pres.shapes.RECTANGLE, { x: RX, y: M + 1.9, w: RW, h: 1.75, fill: { color: "FFFFFF" }, line: { color: INK, width: 1.5 }, objectName: id("kasten") });
txt(
  [
    { text: "PASSIVER WIDERSTAND", options: { bold: true, fontSize: 19, charSpacing: 1, breakLine: true } },
    { text: "Man macht nicht mit: Befehle verweigern, kein Hitlergruß, heimlich Verfolgten helfen.", options: { fontSize: 18 } },
  ],
  { x: RX + 0.3, y: M + 2.15, w: RW - 0.6, h: 1.35, paraSpaceAfter: 4 }
);

// ---------- Vier Karten ----------
const GAP = 0.35;
const CARD_W = (CW - GAP) / 2;
const CARD_H = 6.2;
const Y1 = 4.8;
const Y2 = Y1 + CARD_H + GAP;

function card(x, y, nr, cat, titel, gruppe, warum, wie, personen) {
  rect({ x, y, w: CARD_W, h: CARD_H, fill: { color: GREY_BG } });
  txt(String(nr), { x: x + 0.28, y: y + 0.15, w: 0.55, h: 0.8, fontFace: HEAD, fontSize: 44, bold: true, color: RED, valign: "middle" });
  txt(titel, { x: x + 0.9, y: y + 0.15, w: CARD_W - 1.1, h: 0.8, fontFace: HEAD, fontSize: 30, bold: true, color: INK, valign: "middle" });

  const ix = x + 0.28;
  const iw = CARD_W - 0.56;
  txt(gruppe, { x: ix, y: y + 1.12, w: iw, h: 0.4, fontSize: 18, italic: true, color: INK });

  const LBL = 0.95;
  [["Warum?", warum, y + 1.58], ["Wie?", wie, y + 2.28]].forEach(([l, t, yy]) => {
    txt(l, { x: ix, y: yy, w: LBL, h: 0.35, fontSize: 17, bold: true, color: INK });
    txt(t, { x: ix + LBL, y: yy, w: iw - LBL, h: 0.62, fontSize: 17, lineSpacingMultiple: 1.0 });
  });

  const top = y + 3.02;
  const bottom = y + CARD_H - 0.25;
  const rg = 0.08;
  // Zeilenhöhe nach Textmenge verteilen (Name + ca. 70 Zeichen pro Zeile)
  const lines = personen.map(([, info]) => 1 + Math.ceil(info.length / 70));
  const avail = bottom - top - rg * (personen.length - 1);
  const sum = lines.reduce((a, b) => a + b, 0);
  let ry = top;
  personen.forEach(([name, info], i) => {
    const rh = (avail * lines[i]) / sum;
    rect({ x: ix, y: ry, w: iw, h: rh, fill: { color: "FFFFFF" } });
    txt(
      [
        { text: name, options: { bold: true, breakLine: true } },
        { text: info },
      ],
      { x: ix + 0.15, y: ry, w: iw - 0.3, h: rh, fontSize: 16, valign: "middle", lineSpacingMultiple: 0.98 }
    );
    ry += rh + rg;
  });
}

card(M, Y1, 1, "kirche", "Kirchlicher Widerstand",
  "Bekennende Kirche, einzelne Bischöfe und Pfarrer",
  "gegen den Krieg, die Judenverfolgung, die Rassenlehre und die Morde an Menschen mit Behinderungen",
  "Predigten, Flugblätter, Briefe an Hitler und an den Papst; Verfolgte wurden aufgenommen",
  [
    ["Dietrich Bonhoeffer", "Pfarrer, plante Attentate mit; 1945 im KZ Flossenbürg hingerichtet"],
    ["Martin Niemöller", "Pfarrer, 1937 verhaftet, KZ Sachsenhausen und Dachau; überlebte"],
    ["Theophil Wurm", "Landesbischof, schrieb 1943 an Hitler gegen den Mord an den Juden"],
    ["Edith Stein", "Jüdin, Dozentin und Nonne; 1942 in Auschwitz ermordet"],
  ]);

card(M + CARD_W + GAP, Y1, 2, "studis", "Studentischer Widerstand",
  "„Weiße Rose“, München 1942/43",
  "Sie verurteilten das Terrorregime, den Mord an den Juden und den sinnlosen Tod in Stalingrad.",
  "sechs Flugblätter, verschickt und ausgelegt in mehreren Städten",
  [
    ["Hans und Sophie Scholl", "am 18.02.1943 beim Verteilen in der Uni vom Hausmeister gefasst, am 22.02.1943 hingerichtet"],
    ["Christoph Probst", "am selben Tag wie die Geschwister Scholl hingerichtet"],
    ["Alexander Schmorell, Willi Graf, Kurt Huber", "Mitglieder bzw. Unterstützer der Gruppe, alle 1943 hingerichtet"],
  ]);

card(M, Y2, 3, "militaer", "Militärischer Widerstand",
  "Verschwörung des 20. Juli 1944",
  "Der Krieg war verloren. Sie wollten weitere Opfer verhindern und zeigen, dass es ein anderes Deutschland gab.",
  "Bombe in der „Wolfsschanze“, danach Umsturz mit dem Plan „Walküre“; Hitler überlebte",
  [
    ["Claus Schenk Graf von Stauffenberg", "legte die Bombe; in der Nacht zum 21. Juli im Bendlerblock erschossen"],
    ["Henning von Tresckow", "„Das Attentat auf Hitler muß erfolgen, um jeden Preis.“"],
    ["Die Folgen", "rund 200 Beteiligte wurden hingerichtet oder in den Selbstmord getrieben"],
  ]);

card(M + CARD_W + GAP, Y2, 4, "zivil", "Ziviler Widerstand",
  "Einzelne Menschen, die Verfolgten halfen",
  "Oskar Schindler war Unternehmer und NSDAP-Mitglied, lehnte aber die Ermordung der Juden ab.",
  "still, ohne öffentlichen Protest, mit Geld, Einfluss und Kontakten",
  [
    ["Oskar Schindler", "ließ seine Fabrik in Krakau als „kriegswichtig“ einstufen, fälschte Papiere, bestach Nazis"],
    ["„Schindlers Liste“", "rund 1.200 jüdische Zwangsarbeiter überlebten"],
    ["Nach dem Krieg", "Verdienstorden der Bundesrepublik; starb 1974 verarmt in Hildesheim"],
  ]);

// ---------- Zeitleiste ----------
const TY = Y2 + CARD_H + 0.4;
txt("ZEITLEISTE", { x: M, y: TY, w: 4, h: 0.5, fontFace: HEAD, fontSize: 28, bold: true, color: RED });

const LINE_Y = TY + 0.85;
s.addShape(pres.shapes.LINE, { x: M, y: LINE_Y, w: CW, h: 0, line: { color: INK, width: 2 }, objectName: id("linie") });
const events = [
  ["1933", "Edith Stein schreibt an den Papst"],
  ["1937", "Martin Niemöller wird verhaftet"],
  ["1939", "Oskar Schindler übernimmt eine Fabrik in Krakau"],
  ["1942", "Edith Stein wird in Auschwitz ermordet"],
  ["22.02.1943", "Geschwister Scholl hingerichtet"],
  ["05.04.1943", "Dietrich Bonhoeffer wird verhaftet"],
  ["20.07.1944", "Das Attentat auf Hitler scheitert"],
  ["09.04.1945", "Bonhoeffer wird im KZ Flossenbürg hingerichtet"],
];
const COL = CW / events.length;
events.forEach(([d, t], i) => {
  const cx = M + i * COL;
  rect({ x: cx, y: LINE_Y - 0.13, w: 0.26, h: 0.26, fill: { color: RED } });
  txt(d, { x: cx, y: LINE_Y + 0.28, w: COL - 0.15, h: 0.35, fontSize: 18, bold: true, color: INK });
  txt(t, { x: cx, y: LINE_Y + 0.66, w: COL - 0.2, h: 1.1, fontSize: 15, lineSpacingMultiple: 1.0 });
});

// ---------- Fuß ----------
const FY = LINE_Y + 1.7;
const FH = 23.39 - M - FY;
rect({ x: M, y: FY, w: CARD_W, h: FH, fill: { color: RED } });
txt("„Es lebe die Freiheit!“", { x: M + 0.35, y: FY + 0.25, w: CARD_W - 0.7, h: 0.7, fontFace: HEAD, fontSize: 38, bold: true, color: "FFFFFF" });
txt(
  "Das rief Hans Scholl vor seiner Hinrichtung am 22.02.1943. Er meinte die Freiheit von der Diktatur, die Meinungsfreiheit und die Gewissensfreiheit.",
  { x: M + 0.35, y: FY + 1.0, w: CARD_W - 0.7, h: FH - 1.15, fontSize: 17, color: "FFFFFF" }
);

const FX = M + CARD_W + GAP;
rect({ x: FX, y: FY, w: CARD_W, h: FH, fill: { color: GREY_BG } });
txt("UND HEUTE?", { x: FX + 0.35, y: FY + 0.25, w: CARD_W - 0.7, h: 0.55, fontFace: HEAD, fontSize: 28, bold: true, color: RED });
txt(
  "Meinungs- und Versammlungsfreiheit sind geschützt (Art. 5 und 8 GG). Protest ist erlaubt, etwa mit Demos und Petitionen. Wer die Demokratie abschaffen will, gegen den gibt es ein Widerstandsrecht (Art. 20 Abs. 4 GG).",
  { x: FX + 0.35, y: FY + 0.85, w: CARD_W - 0.7, h: FH - 1.0, fontSize: 17 }
);

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("geschrieben:", OUT);
})();
