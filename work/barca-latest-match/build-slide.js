const pptxgen = require("pptxgenjs");
const { safeOuterShadow } = require("./pptxgenjs_helpers/util");
const {
  warnIfSlideHasOverlaps,
  warnIfSlideElementsOutOfBounds,
} = require("./pptxgenjs_helpers/layout");

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "OpenAI Codex";
pptx.company = "OpenAI";
pptx.subject = "FC Barcelona latest match snapshot";
pptx.title = "FC Barcelona latest match";
pptx.lang = "ja-JP";
pptx.theme = {
  headFontFace: "Avenir Next",
  bodyFontFace: "Avenir Next",
  lang: "ja-JP",
};

const slide = pptx.addSlide();

const colors = {
  bg: "07111F",
  panel: "0D1B2D",
  panel2: "10253D",
  line: "27476B",
  text: "F4F7FB",
  muted: "9DB0C6",
  barca: "0E6BFF",
  barca2: "C7163A",
  atleti: "E74C3C",
  gold: "FFC247",
  green: "49D17D",
};

const data = {
  competition: "La Liga 2025-26 Matchday 30",
  date: "2026-04-04",
  venue: "Riyadh Air Metropolitano",
  score: {
    home: { name: "Atletico Madrid", value: 1 },
    away: { name: "Barcelona", value: 2 },
  },
  stats: [
    { label: "Possession", barca: "53%", opp: "47%" },
    { label: "Shots", barca: "7", opp: "6" },
    { label: "xG", barca: "1.23", opp: "0.92" },
    { label: "Big Chances", barca: "2", opp: "2" },
  ],
  timeline: [
    { minute: "39'", text: "Giuliano Simeone put Atleti ahead", tone: "atleti" },
    { minute: "42'", text: "Rashford equalized from Dani Olmo's pass", tone: "barca" },
    { minute: "45+7'", text: "Nicolas Gonzalez sent off before halftime", tone: "gold" },
    { minute: "87'", text: "Lewandowski scored the late winner", tone: "green" },
  ],
  keyPoints: [
    "45+7' red card flipped second-half control toward Barcelona",
    "87' Lewandowski finish completed the comeback and stretched Barca's lead",
  ],
  sources:
    "Sources: FC Barcelona match report, FBref match report, Livescores.biz match stats.",
};

slide.background = { color: colors.bg };

slide.addText("FC BARCELONA | LATEST MATCH SNAPSHOT", {
  x: 0.5,
  y: 0.28,
  w: 4.6,
  h: 0.22,
  fontFace: "Avenir Next",
  fontSize: 10,
  bold: true,
  color: colors.gold,
  charSpace: 1.2,
  margin: 0,
});

slide.addText(data.competition, {
  x: 10.15,
  y: 0.28,
  w: 2.7,
  h: 0.22,
  align: "right",
  fontFace: "Avenir Next",
  fontSize: 9,
  color: colors.muted,
  margin: 0,
});

// Left timeline panel
slide.addShape(pptx.ShapeType.roundRect, {
  x: 0.45,
  y: 0.7,
  w: 3.25,
  h: 5.55,
  rectRadius: 0.12,
  fill: { color: colors.panel, transparency: 5 },
  line: { color: colors.line, transparency: 10, pt: 1.1 },
  shadow: safeOuterShadow("000000", 0.18, 45, 2, 1),
});
slide.addText("MATCH FLOW", {
  x: 0.73,
  y: 0.92,
  w: 2.05,
  h: 0.28,
  fontSize: 18,
  bold: true,
  color: colors.text,
  margin: 0,
});
slide.addText("Key swings in the comeback", {
  x: 0.73,
  y: 1.22,
  w: 2.1,
  h: 0.2,
  fontSize: 9,
  color: colors.muted,
  margin: 0,
});
slide.addShape(pptx.ShapeType.line, {
  x: 1.08,
  y: 1.56,
  w: 0,
  h: 3.88,
  line: { color: colors.line, pt: 2.3 },
});

const toneFill = {
  atleti: colors.atleti,
  barca: colors.barca,
  gold: colors.gold,
  green: colors.green,
};

data.timeline.forEach((event, index) => {
  const y = 1.58 + index * 1.02;
  slide.addShape(pptx.ShapeType.ellipse, {
    x: 0.95,
    y,
    w: 0.28,
    h: 0.28,
    fill: { color: toneFill[event.tone] },
    line: { color: "FFFFFF", pt: 1 },
  });
  slide.addText(event.minute, {
    x: 1.38,
    y: y - 0.02,
    w: 0.68,
    h: 0.16,
    fontSize: 14,
    bold: true,
    color: toneFill[event.tone],
    margin: 0,
  });
  slide.addText(event.text, {
    x: 2.08,
    y: y - 0.03,
    w: 1.25,
    h: 0.46,
    fontSize: 10,
    color: colors.text,
    margin: 0,
    valign: "mid",
  });
});

// Center scoreboard
slide.addShape(pptx.ShapeType.roundRect, {
  x: 3.95,
  y: 1.0,
  w: 5.1,
  h: 3.7,
  rectRadius: 0.12,
  fill: { color: "08182A", transparency: 2 },
  line: { color: colors.line, pt: 1.2 },
  shadow: safeOuterShadow("000000", 0.22, 45, 2, 1),
});
slide.addShape(pptx.ShapeType.rect, {
  x: 4.15,
  y: 1.22,
  w: 1.72,
  h: 0.08,
  fill: { color: colors.atleti },
  line: { color: colors.atleti, transparency: 100 },
});
slide.addShape(pptx.ShapeType.rect, {
  x: 7.1,
  y: 1.22,
  w: 1.72,
  h: 0.08,
  fill: { color: colors.barca },
  line: { color: colors.barca, transparency: 100 },
});

slide.addText(data.score.home.name.toUpperCase(), {
  x: 4.18,
  y: 1.45,
  w: 1.7,
  h: 0.3,
  align: "center",
  fontSize: 14,
  bold: true,
  color: colors.text,
  margin: 0,
});
slide.addText(data.score.away.name.toUpperCase(), {
  x: 7.08,
  y: 1.45,
  w: 1.74,
  h: 0.3,
  align: "center",
  fontSize: 14,
  bold: true,
  color: colors.text,
  margin: 0,
});
slide.addText(String(data.score.home.value), {
  x: 4.35,
  y: 1.82,
  w: 1.3,
  h: 1.18,
  align: "center",
  fontSize: 40,
  bold: true,
  color: colors.text,
  margin: 0,
});
slide.addText(String(data.score.away.value), {
  x: 7.3,
  y: 1.82,
  w: 1.3,
  h: 1.18,
  align: "center",
  fontSize: 40,
  bold: true,
  color: colors.text,
  margin: 0,
});
slide.addText("FULL TIME", {
  x: 5.95,
  y: 2.12,
  w: 1.08,
  h: 0.2,
  align: "center",
  fontSize: 10,
  bold: true,
  color: colors.gold,
  margin: 0,
});
slide.addText("1-1 at HT", {
  x: 5.97,
  y: 2.44,
  w: 1.04,
  h: 0.18,
  align: "center",
  fontSize: 9,
  color: colors.muted,
  margin: 0,
});
slide.addText(`${data.date} | ${data.venue}`, {
  x: 4.45,
  y: 3.22,
  w: 4.1,
  h: 0.22,
  align: "center",
  fontSize: 10,
  color: colors.muted,
  margin: 0,
});
slide.addText("BARCA CAME FROM BEHIND AND WON LATE", {
  x: 4.4,
  y: 3.58,
  w: 4.2,
  h: 0.28,
  align: "center",
  fontSize: 13,
  bold: true,
  color: colors.text,
  margin: 0,
});

// Right stats panel
slide.addShape(pptx.ShapeType.roundRect, {
  x: 9.35,
  y: 0.7,
  w: 3.55,
  h: 5.55,
  rectRadius: 0.12,
  fill: { color: colors.panel2, transparency: 5 },
  line: { color: colors.line, transparency: 10, pt: 1.1 },
  shadow: safeOuterShadow("000000", 0.18, 45, 2, 1),
});
slide.addText("MATCH STATS", {
  x: 9.65,
  y: 0.92,
  w: 1.8,
  h: 0.24,
  fontSize: 18,
  bold: true,
  color: colors.text,
  margin: 0,
});
slide.addText("Barcelona values shown first", {
  x: 9.65,
  y: 1.16,
  w: 1.8,
  h: 0.2,
  fontSize: 9,
  color: colors.muted,
  margin: 0,
});

const statPositions = [
  { x: 9.66, y: 1.55 },
  { x: 11.36, y: 1.55 },
  { x: 9.66, y: 3.22 },
  { x: 11.36, y: 3.22 },
];

data.stats.forEach((stat, index) => {
  const pos = statPositions[index];
  slide.addShape(pptx.ShapeType.roundRect, {
    x: pos.x,
    y: pos.y,
    w: 1.45,
    h: 1.42,
    rectRadius: 0.08,
    fill: { color: "102B46", transparency: 3 },
    line: { color: colors.line, pt: 0.8 },
  });
  slide.addText(stat.label, {
    x: pos.x + 0.14,
    y: pos.y + 0.14,
    w: 1.0,
    h: 0.16,
    fontSize: 9,
    bold: true,
    color: colors.muted,
    margin: 0,
  });
  slide.addText(stat.barca, {
    x: pos.x + 0.14,
    y: pos.y + 0.38,
    w: 0.9,
    h: 0.42,
    fontSize: index === 2 ? 21 : 24,
    bold: true,
    color: colors.text,
    margin: 0,
  });
  slide.addText(`ATM ${stat.opp}`, {
    x: pos.x + 0.15,
    y: pos.y + 1.06,
    w: 0.95,
    h: 0.14,
    fontSize: 8,
    color: colors.muted,
    margin: 0,
  });
  slide.addShape(pptx.ShapeType.rect, {
    x: pos.x + 0.14,
    y: pos.y + 0.88,
    w: 1.1,
    h: 0.07,
    fill: { color: colors.line },
    line: { color: colors.line, transparency: 100 },
  });
  const fillRatio =
    index === 0
      ? 0.53
      : index === 1
        ? 0.54
        : index === 2
          ? 0.57
          : 0.5;
  slide.addShape(pptx.ShapeType.rect, {
    x: pos.x + 0.14,
    y: pos.y + 0.88,
    w: 1.1 * fillRatio,
    h: 0.07,
    fill: { color: index === 3 ? colors.gold : colors.barca },
    line: {
      color: index === 3 ? colors.gold : colors.barca,
      transparency: 100,
    },
  });
});

// Bottom decisive moment band
slide.addShape(pptx.ShapeType.roundRect, {
  x: 0.45,
  y: 6.45,
  w: 12.45,
  h: 0.72,
  rectRadius: 0.08,
  fill: { color: "091827", transparency: 4 },
  line: { color: colors.line, pt: 1 },
});
slide.addText("TURNING POINT", {
  x: 0.72,
  y: 6.67,
  w: 1.15,
  h: 0.16,
  fontSize: 11,
  bold: true,
  color: colors.gold,
  margin: 0,
});
slide.addText(data.keyPoints[0], {
  x: 2.0,
  y: 6.6,
  w: 4.55,
  h: 0.24,
  fontSize: 10,
  color: colors.text,
  margin: 0,
});
slide.addText(data.keyPoints[1], {
  x: 6.78,
  y: 6.6,
  w: 5.55,
  h: 0.24,
  fontSize: 10,
  color: colors.text,
  margin: 0,
});

slide.addText(data.sources, {
  x: 0.5,
  y: 7.23,
  w: 12.0,
  h: 0.12,
  fontSize: 6.5,
  color: "6E829A",
  margin: 0,
});

warnIfSlideHasOverlaps(slide, pptx);
warnIfSlideElementsOutOfBounds(slide, pptx);

pptx.writeFile({ fileName: "barcelona-latest-match.pptx" });
