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
pptx.subject = "FC Barcelona recent results";
pptx.title = "FC Barcelona recent results visual recap";
pptx.lang = "ja-JP";
pptx.theme = {
  headFontFace: "Hiragino Sans",
  bodyFontFace: "Hiragino Sans",
  lang: "ja-JP",
};

const colors = {
  bg: "06121F",
  bg2: "0B1F34",
  panel: "0D2035",
  panelAlt: "112A44",
  text: "F6F9FC",
  muted: "9FB3C8",
  line: "294764",
  gold: "F3C44E",
  win: "55D889",
  draw: "9EC6FF",
  loss: "F36A6A",
  liga: "1867FF",
  ucl: "7B61FF",
  barcaRed: "B61E41",
};

const matches = [
  {
    date: "2026-04-04",
    dateLabel: "4/4",
    competition: "La Liga",
    competitionColor: colors.liga,
    venue: "Riyadh Air Metropolitano",
    home: "Atlético Madrid",
    away: "FC Barcelona",
    homeScore: 1,
    awayScore: 2,
    result: "W",
    tone: colors.win,
    headline: "後半の押し込みで逆転勝ち",
    detail: "Rashford同点、Lewandowskiが87分に決勝点",
  },
  {
    date: "2026-03-22",
    dateLabel: "3/22",
    competition: "La Liga",
    competitionColor: colors.liga,
    venue: "Spotify Camp Nou",
    home: "FC Barcelona",
    away: "Rayo Vallecano",
    homeScore: 1,
    awayScore: 0,
    result: "W",
    tone: colors.win,
    headline: "我慢の1-0で勝点3",
    detail: "Araujoのセットプレー弾を守り切る",
  },
  {
    date: "2026-03-18",
    dateLabel: "3/18",
    competition: "UCL Round of 16",
    competitionColor: colors.ucl,
    venue: "Spotify Camp Nou",
    home: "FC Barcelona",
    away: "Newcastle United",
    homeScore: 7,
    awayScore: 2,
    result: "W",
    tone: colors.win,
    headline: "7発で準々決勝へ",
    detail: "Raphinha2発、Lewandowski2発で圧倒",
  },
  {
    date: "2026-03-15",
    dateLabel: "3/15",
    competition: "La Liga",
    competitionColor: colors.liga,
    venue: "Spotify Camp Nou",
    home: "FC Barcelona",
    away: "Sevilla",
    homeScore: 5,
    awayScore: 2,
    result: "W",
    tone: colors.win,
    headline: "攻撃が噛み合った5得点",
    detail: "Raphinhaハット、OlmoとCanceloも加点",
  },
  {
    date: "2026-03-10",
    dateLabel: "3/10",
    competition: "UCL Round of 16",
    competitionColor: colors.ucl,
    venue: "St. James' Park",
    home: "Newcastle United",
    away: "FC Barcelona",
    homeScore: 1,
    awayScore: 1,
    result: "D",
    tone: colors.draw,
    headline: "90+6分のPKで追いつく",
    detail: "Lamine Yamalが土壇場で同点",
  },
];

const summary = matches.reduce(
  (acc, match) => {
    const barcaGoals = match.home === "FC Barcelona" ? match.homeScore : match.awayScore;
    const oppGoals = match.home === "FC Barcelona" ? match.awayScore : match.homeScore;
    acc.gf += barcaGoals;
    acc.ga += oppGoals;
    if (match.result === "W") acc.w += 1;
    if (match.result === "D") acc.d += 1;
    if (match.result === "L") acc.l += 1;
    return acc;
  },
  { w: 0, d: 0, l: 0, gf: 0, ga: 0 }
);

function addHeader(slide, kicker, title, subline) {
  slide.addText(kicker, {
    x: 0.6,
    y: 0.32,
    w: 2.8,
    h: 0.22,
    fontSize: 10,
    bold: true,
    color: colors.gold,
    charSpace: 1.2,
    margin: 0,
  });
  slide.addText(title, {
    x: 0.58,
    y: 0.58,
    w: 7.2,
    h: 0.6,
    fontSize: 23,
    bold: true,
    color: colors.text,
    margin: 0,
  });
  slide.addText(subline, {
    x: 0.62,
    y: 1.24,
    w: 6.5,
    h: 0.22,
    fontSize: 9.5,
    color: colors.muted,
    margin: 0,
  });
}

function addMatchCard(slide, match, x, y, w, h, compact = false) {
  const barcaHome = match.home === "FC Barcelona";
  const opponent = barcaHome ? match.away : match.home;
  const shortOpponent = opponent
    .replace("Atlético Madrid", "ATL")
    .replace("Newcastle United", "NEW")
    .replace("Rayo Vallecano", "RAY")
    .replace("Sevilla", "SEV");
  const scoreText = barcaHome
    ? `BAR ${match.homeScore} - ${match.awayScore} ${shortOpponent}`
    : `${shortOpponent} ${match.homeScore} - ${match.awayScore} BAR`;
  const statusText = match.result === "W" ? "WIN" : match.result === "D" ? "DRAW" : "LOSS";

  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h,
    rectRadius: 0.1,
    fill: { color: colors.panel, transparency: 2 },
    line: { color: colors.line, pt: 1 },
    shadow: safeOuterShadow("000000", 0.18, 45, 1.5, 1),
  });
  slide.addShape(pptx.ShapeType.rect, {
    x,
    y,
    w: 0.11,
    h,
    fill: { color: match.competitionColor },
    line: { color: match.competitionColor, transparency: 100 },
  });
  slide.addText(compact ? match.dateLabel : `${match.dateLabel} | ${match.competition}`, {
    x: x + 0.2,
    y: y + 0.15,
    w: compact ? 0.7 : 1.95,
    h: 0.18,
    fontSize: compact ? 8.5 : 10,
    bold: true,
    color: colors.text,
    margin: 0,
  });
  slide.addShape(pptx.ShapeType.roundRect, {
    x: x + w - 0.74,
    y: y + 0.12,
    w: 0.52,
    h: 0.26,
    rectRadius: 0.08,
    fill: { color: match.tone, transparency: 0 },
    line: { color: match.tone, transparency: 100 },
  });
  slide.addText(statusText, {
    x: x + w - 0.72,
    y: y + 0.19,
    w: 0.48,
    h: 0.1,
    fontSize: 7.5,
    bold: true,
    align: "center",
    color: "07111F",
    margin: 0,
  });
  slide.addText(scoreText, {
    x: x + 0.22,
    y: y + (compact ? 0.24 : 0.46),
    w: w - 0.44,
    h: 0.22,
    fontSize: compact ? 15 : 17,
    bold: true,
    align: "center",
    color: colors.text,
    margin: 0,
  });
  if (!compact) {
    slide.addText(match.venue, {
      x: x + 0.22,
      y: y + 0.78,
      w: w - 0.44,
      h: 0.13,
      fontSize: 7.4,
      align: "center",
      color: colors.muted,
      margin: 0,
    });
  }
  if (!compact) {
    slide.addText(match.headline, {
      x: x + 0.22,
      y: y + h - 0.5,
      w: w - 0.44,
      h: 0.16,
      fontSize: 9.5,
      color: colors.text,
      margin: 0,
    });
    slide.addText(match.detail, {
      x: x + 0.22,
      y: y + h - 0.28,
      w: w - 0.44,
      h: 0.12,
      fontSize: 7.8,
      color: colors.muted,
      margin: 0,
    });
  }
}

const slide1 = pptx.addSlide();
slide1.background = { color: colors.bg };

addHeader(
  slide1,
  "FC BARCELONA | LAST FIVE",
  "FCバルセロナ 直近5試合",
  "2026年4月4日時点。公式結果ページと公式試合レポートをもとに整理。"
);

slide1.addShape(pptx.ShapeType.roundRect, {
  x: 0.58,
  y: 1.55,
  w: 7.2,
  h: 4.9,
  rectRadius: 0.12,
  fill: { color: "091827", transparency: 0 },
  line: { color: colors.line, pt: 1.1 },
  shadow: safeOuterShadow("000000", 0.22, 45, 2, 1),
});
slide1.addText("LATEST RESULT", {
  x: 0.9,
  y: 1.86,
  w: 1.6,
  h: 0.18,
  fontSize: 10,
  bold: true,
  color: colors.gold,
  margin: 0,
});
slide1.addText("Atlético Madrid", {
  x: 1.0,
  y: 2.48,
  w: 1.85,
  h: 0.24,
  fontSize: 16,
  bold: true,
  align: "center",
  color: colors.text,
  margin: 0,
});
slide1.addText("FC Barcelona", {
  x: 5.45,
  y: 2.48,
  w: 1.7,
  h: 0.24,
  fontSize: 16,
  bold: true,
  align: "center",
  color: colors.text,
  margin: 0,
});
slide1.addText("1", {
  x: 1.28,
  y: 2.95,
  w: 1.25,
  h: 0.92,
  fontSize: 42,
  bold: true,
  align: "center",
  color: colors.text,
  margin: 0,
});
slide1.addText("2", {
  x: 5.62,
  y: 2.95,
  w: 1.25,
  h: 0.92,
  fontSize: 42,
  bold: true,
  align: "center",
  color: colors.text,
  margin: 0,
});
slide1.addText("FULL TIME", {
  x: 3.15,
  y: 2.95,
  w: 1.1,
  h: 0.14,
    fontSize: 10,
  bold: true,
  align: "center",
  color: colors.gold,
  margin: 0,
});
slide1.addText(":", {
  x: 3.53,
  y: 3.0,
  w: 0.3,
  h: 0.5,
  fontSize: 26,
  bold: true,
  align: "center",
  color: colors.gold,
  margin: 0,
});
slide1.addText("2026.04.04 | La Liga | Madrid", {
  x: 2.1,
  y: 4.05,
  w: 4.2,
  h: 0.16,
  fontSize: 10,
  align: "center",
  color: colors.muted,
  margin: 0,
});
slide1.addShape(pptx.ShapeType.roundRect, {
  x: 0.98,
  y: 4.56,
  w: 5.92,
  h: 1.18,
  rectRadius: 0.09,
  fill: { color: colors.panelAlt, transparency: 0 },
  line: { color: colors.line, pt: 0.9 },
});
slide1.addText("逆転勝ちでリーグ首位をさらに固めた一戦", {
  x: 1.25,
  y: 4.82,
  w: 5.35,
  h: 0.2,
  fontSize: 16,
  bold: true,
  color: colors.text,
  margin: 0,
});
slide1.addText("39分に先制を許すも、42分にRashford、87分にLewandowski。公式レポートではこの勝利で勝点差7と報道。", {
  x: 1.25,
  y: 5.14,
  w: 5.25,
  h: 0.26,
  fontSize: 8.8,
  color: colors.muted,
  margin: 0,
});

slide1.addShape(pptx.ShapeType.roundRect, {
  x: 8.05,
  y: 1.55,
  w: 4.68,
  h: 1.08,
  rectRadius: 0.12,
  fill: { color: colors.panel, transparency: 0 },
  line: { color: colors.line, pt: 1 },
  shadow: safeOuterShadow("000000", 0.2, 45, 1.5, 1),
});
[
  { label: "WINS", value: String(summary.w), tone: colors.win, x: 8.35 },
  { label: "DRAWS", value: String(summary.d), tone: colors.draw, x: 9.8 },
  { label: "GOALS", value: String(summary.gf), tone: colors.gold, x: 11.25 },
].forEach((item) => {
  slide1.addText(item.label, {
    x: item.x,
    y: 1.8,
    w: 0.9,
    h: 0.14,
    fontSize: 8,
    bold: true,
    color: colors.muted,
    margin: 0,
    align: "center",
  });
  slide1.addText(item.value, {
    x: item.x - 0.02,
    y: 2.03,
    w: 0.94,
    h: 0.28,
    fontSize: 23,
    bold: true,
    color: item.tone,
    margin: 0,
    align: "center",
  });
});

matches.forEach((match, index) => {
  const y = 2.88 + index * 0.76;
  const shortOpponent = (match.home === "FC Barcelona" ? match.away : match.home)
    .replace("Atlético Madrid", "ATL")
    .replace("Newcastle United", "NEW")
    .replace("Rayo Vallecano", "RAY")
    .replace("Sevilla", "SEV");
  const scoreText =
    match.home === "FC Barcelona"
      ? `BAR ${match.homeScore}-${match.awayScore} ${shortOpponent}`
      : `${shortOpponent} ${match.homeScore}-${match.awayScore} BAR`;

  slide1.addShape(pptx.ShapeType.roundRect, {
    x: 8.05,
    y,
    w: 4.68,
    h: 0.58,
    rectRadius: 0.08,
    fill: { color: colors.panel, transparency: 0 },
    line: { color: colors.line, pt: 1 },
  });
  slide1.addShape(pptx.ShapeType.rect, {
    x: 8.05,
    y,
    w: 0.11,
    h: 0.58,
    fill: { color: match.competitionColor },
    line: { color: match.competitionColor, transparency: 100 },
  });
  slide1.addText(match.dateLabel, {
    x: 8.27,
    y: y + 0.16,
    w: 0.55,
    h: 0.12,
    fontSize: 8,
    bold: true,
    color: colors.text,
    margin: 0,
  });
  slide1.addText(scoreText, {
    x: 8.9,
    y: y + 0.12,
    w: 2.85,
    h: 0.18,
    fontSize: 15,
    bold: true,
    align: "center",
    color: colors.text,
    margin: 0,
  });
  slide1.addShape(pptx.ShapeType.roundRect, {
    x: 11.98,
    y: y + 0.14,
    w: 0.52,
    h: 0.24,
    rectRadius: 0.07,
    fill: { color: match.tone, transparency: 0 },
    line: { color: match.tone, transparency: 100 },
  });
  slide1.addText(match.result === "W" ? "WIN" : "DRAW", {
    x: 12.0,
    y: y + 0.21,
    w: 0.48,
    h: 0.08,
    fontSize: 7.5,
    bold: true,
    align: "center",
    color: "07111F",
    margin: 0,
  });
});

slide1.addText("FORM", {
  x: 8.08,
  y: 6.68,
  w: 0.75,
  h: 0.14,
  fontSize: 9,
  bold: true,
  color: colors.gold,
  margin: 0,
});

matches.forEach((match, index) => {
  slide1.addShape(pptx.ShapeType.roundRect, {
    x: 8.78 + index * 0.72,
    y: 6.58,
    w: 0.52,
    h: 0.3,
    rectRadius: 0.07,
    fill: { color: match.tone, transparency: 0 },
    line: { color: match.tone, transparency: 100 },
  });
  slide1.addText(match.result, {
    x: 8.78 + index * 0.72,
    y: 6.66,
    w: 0.52,
    h: 0.1,
    fontSize: 9,
    bold: true,
    align: "center",
    color: "07111F",
    margin: 0,
  });
});

slide1.addText("直近5試合で4勝1分、16得点6失点。勝ち筋は接戦の1点差勝ちから7得点の大勝まで広い。", {
  x: 0.62,
  y: 6.9,
  w: 12.0,
  h: 0.16,
  fontSize: 8.5,
  color: colors.muted,
  margin: 0,
});
slide1.addText("Sources: FC Barcelona official results page, Atlético Madrid 1-2 FC Barcelona match report, Newcastle and Rayo official match reports.", {
  x: 0.62,
  y: 7.18,
  w: 12.0,
  h: 0.1,
  fontSize: 6.5,
  color: "778AA0",
  margin: 0,
});

warnIfSlideHasOverlaps(slide1, pptx);
warnIfSlideElementsOutOfBounds(slide1, pptx);

const slide2 = pptx.addSlide();
slide2.background = { color: colors.bg };

addHeader(
  slide2,
  "MATCH CARDS",
  "直近5試合の流れ",
  "リーグと欧州戦を混ぜて、試合の温度差が見えるようにカード化。"
);

slide2.addShape(pptx.ShapeType.roundRect, {
  x: 0.62,
  y: 1.58,
  w: 12.08,
  h: 5.2,
  rectRadius: 0.14,
  fill: { color: "091827", transparency: 0 },
  line: { color: colors.line, pt: 1.1 },
  shadow: safeOuterShadow("000000", 0.22, 45, 2, 1),
});

const cardPositions = [
  { x: 0.95, y: 1.96, w: 3.63, h: 1.8 },
  { x: 4.85, y: 1.96, w: 3.63, h: 1.8 },
  { x: 8.75, y: 1.96, w: 3.0, h: 1.8 },
  { x: 2.0, y: 4.14, w: 3.63, h: 1.8 },
  { x: 6.4, y: 4.14, w: 4.25, h: 1.8 },
];

matches.forEach((match, index) => {
  const pos = cardPositions[index];
  addMatchCard(slide2, match, pos.x, pos.y, pos.w, pos.h, false);
});

slide2.addShape(pptx.ShapeType.line, {
  x: 4.58,
  y: 2.86,
  w: 0.28,
  h: 0,
  line: { color: colors.line, pt: 1.5, beginArrowType: "none", endArrowType: "triangle" },
});
slide2.addShape(pptx.ShapeType.line, {
  x: 8.48,
  y: 2.86,
  w: 0.28,
  h: 0,
  line: { color: colors.line, pt: 1.5, beginArrowType: "none", endArrowType: "triangle" },
});
slide2.addShape(pptx.ShapeType.line, {
  x: 6.38,
  y: 3.78,
  w: -0.7,
  h: 0.36,
  line: { color: colors.line, pt: 1.4, beginArrowType: "none", endArrowType: "triangle" },
});
slide2.addShape(pptx.ShapeType.line, {
  x: 7.2,
  y: 3.78,
  w: 0.0,
  h: 0.36,
  line: { color: colors.line, pt: 1.4, beginArrowType: "none", endArrowType: "triangle" },
});

slide2.addText("DRAW", {
  x: 1.12,
  y: 6.27,
  w: 0.8,
  h: 0.14,
  fontSize: 8,
  bold: true,
  color: colors.draw,
  margin: 0,
});
slide2.addText("スタートから", {
  x: 1.88,
  y: 6.27,
  w: 1.1,
  h: 0.14,
  fontSize: 8.5,
  color: colors.muted,
  margin: 0,
});
slide2.addText("4連勝", {
  x: 3.32,
  y: 6.27,
  w: 0.9,
  h: 0.14,
  fontSize: 8.5,
  bold: true,
  color: colors.win,
  margin: 0,
});
slide2.addText("で4月へ。守備戦も打ち合いも両方取れている。", {
  x: 4.2,
  y: 6.27,
  w: 3.55,
  h: 0.14,
  fontSize: 8.5,
  color: colors.muted,
  margin: 0,
});

slide2.addShape(pptx.ShapeType.roundRect, {
  x: 9.55,
  y: 6.02,
  w: 2.65,
  h: 0.52,
  rectRadius: 0.1,
  fill: { color: colors.panelAlt, transparency: 0 },
  line: { color: colors.line, pt: 1 },
});
slide2.addText("League 3試合: 8得点 / 3失点", {
  x: 9.78,
  y: 6.19,
  w: 2.15,
  h: 0.12,
  fontSize: 8,
  color: colors.text,
  margin: 0,
});
slide2.addShape(pptx.ShapeType.roundRect, {
  x: 9.55,
  y: 6.58,
  w: 2.65,
  h: 0.52,
  rectRadius: 0.1,
  fill: { color: colors.panelAlt, transparency: 0 },
  line: { color: colors.line, pt: 1 },
});
slide2.addText("UCL 2試合: 8得点 / 3失点", {
  x: 9.78,
  y: 6.75,
  w: 2.15,
  h: 0.12,
  fontSize: 8,
  color: colors.text,
  margin: 0,
});

slide2.addText("Sources: FC Barcelona official results page and official match pages for 2026-03-10, 2026-03-15, 2026-03-18, 2026-03-22, 2026-04-04.", {
  x: 0.62,
  y: 7.18,
  w: 12.0,
  h: 0.1,
  fontSize: 6.5,
  color: "778AA0",
  margin: 0,
});

warnIfSlideHasOverlaps(slide2, pptx);
warnIfSlideElementsOutOfBounds(slide2, pptx);

pptx.writeFile({ fileName: "barcelona-recent-results-visual.pptx" });
