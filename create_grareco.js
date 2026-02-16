const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");

// Icon imports
const { FaSkull, FaPython, FaChartLine, FaExclamationTriangle, FaLightbulb, FaArrowDown, FaArrowUp, FaMicrochip, FaCrown, FaThumbsDown, FaThumbsUp, FaQuestionCircle, FaFire, FaGraduationCap, FaRocket } = require("react-icons/fa");
const { MdTrendingDown, MdTrendingUp, MdWarning } = require("react-icons/md");

function renderIconSvg(IconComponent, color = "#000000", size = 256) {
  return ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size: String(size) })
  );
}

async function iconToBase64Png(IconComponent, color, size = 256) {
  const svg = renderIconSvg(IconComponent, color, size);
  const pngBuffer = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + pngBuffer.toString("base64");
}

const makeShadow = () => ({ type: "outer", blur: 6, offset: 2, angle: 135, color: "000000", opacity: 0.12 });

async function main() {
  let pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = "hantani";
  pres.title = "VB.NETが社内標準？ マジで言ってるの？";

  const C = {
    darkBg: "1A1A2E", red: "E94560", blue: "0F3460", white: "FFFFFF",
    lightGray: "F5F5F5", darkText: "1A1A2E", yellow: "F9D923", green: "2ECC71",
    orange: "F39C12", purple: "9B59B6", lightBlue: "EBF5FB", cream: "FFF9E6",
  };

  const iconSkull = await iconToBase64Png(FaSkull, "#E94560", 256);
  const iconChart = await iconToBase64Png(FaChartLine, "#0F3460", 256);
  const iconWarning = await iconToBase64Png(FaExclamationTriangle, "#F39C12", 256);
  const iconBulb = await iconToBase64Png(FaLightbulb, "#F9D923", 256);
  const iconCrown = await iconToBase64Png(FaCrown, "#F9D923", 256);
  const iconThumbsDown = await iconToBase64Png(FaThumbsDown, "#E94560", 256);
  const iconFire = await iconToBase64Png(FaFire, "#E94560", 256);
  const iconRocket = await iconToBase64Png(FaRocket, "#0F3460", 256);
  const iconTrendDown = await iconToBase64Png(MdTrendingDown, "#E94560", 256);
  const iconChip = await iconToBase64Png(FaMicrochip, "#E94560", 256);

  // SLIDE 1: Title
  let s1 = pres.addSlide();
  s1.background = { color: C.darkBg };
  s1.addImage({ data: iconSkull, x: 0.7, y: 1.0, w: 1.5, h: 1.5 });
  s1.addText("VB.NETが社内標準？", { x: 2.5, y: 0.8, w: 7, h: 1.2, fontSize: 40, fontFace: "Arial Black", color: C.red, bold: true, margin: 0 });
  s1.addText("マジで言ってるの？", { x: 2.5, y: 1.9, w: 7, h: 0.8, fontSize: 32, fontFace: "Arial Black", color: C.yellow, bold: true, margin: 0 });
  s1.addShape(pres.shapes.RECTANGLE, { x: 2.5, y: 3.0, w: 6.5, h: 0.05, fill: { color: C.red } });
  s1.addText("せめてC#使えよ。Pythonとまでは言わないから。", { x: 2.5, y: 3.3, w: 7, h: 0.6, fontSize: 18, fontFace: "Arial", color: C.white, margin: 0 });
  s1.addText("2026年2月 プログラミング言語ランキングから見る現実", { x: 0.5, y: 4.8, w: 9, h: 0.5, fontSize: 12, fontFace: "Arial", color: "888888", margin: 0 });

  // SLIDE 2: TIOBE Ranking
  let s2 = pres.addSlide();
  s2.background = { color: C.lightGray };
  s2.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 1.0, fill: { color: C.blue } });
  s2.addImage({ data: iconChart, x: 0.4, y: 0.2, w: 0.5, h: 0.5 });
  s2.addText("2026年2月 TIOBE Index ランキング TOP10", { x: 1.1, y: 0.15, w: 8.5, h: 0.7, fontSize: 24, fontFace: "Arial Black", color: C.white, bold: true, margin: 0 });
  const rankings = [
    { rank: 1, name: "Python", pct: "22.61%", color: "3776AB" },
    { rank: 2, name: "C", pct: "10.99%", color: "555555" },
    { rank: 3, name: "C++", pct: "~8.7%", color: "00599C" },
    { rank: 4, name: "Java", pct: "8.71%", color: "ED8B00" },
    { rank: 5, name: "C#", pct: "7.39%", color: "68217A" },
    { rank: 6, name: "JavaScript", pct: "~3.5%", color: "F7DF1E" },
    { rank: 7, name: "Visual Basic", pct: "~3.0%", color: "945DB7" },
    { rank: 8, name: "R", pct: "~2.5%", color: "276DC3" },
    { rank: 9, name: "SQL", pct: "~2.3%", color: "CC7832" },
    { rank: 10, name: "Delphi", pct: "~2.0%", color: "EE1F35" },
  ];
  const barStartX = 0.5, barY = 1.25, barH = 0.35, gap = 0.07, maxBarW = 6.0, maxPct = 22.61;
  rankings.forEach((r, i) => {
    const y = barY + i * (barH + gap);
    const pctNum = parseFloat(r.pct.replace("~", "").replace("%", ""));
    const barW = Math.max(0.3, (pctNum / maxPct) * maxBarW);
    s2.addText(`${r.rank}`, { x: barStartX, y, w: 0.35, h: barH, fontSize: 12, fontFace: "Arial Black", color: C.darkText, align: "center", valign: "middle", margin: 0 });
    s2.addShape(pres.shapes.RECTANGLE, { x: barStartX + 0.4, y, w: barW, h: barH, fill: { color: r.color } });
    s2.addText(r.name, { x: barStartX + 0.5, y, w: 2.5, h: barH, fontSize: 11, fontFace: "Arial", color: C.white, bold: true, valign: "middle", margin: 0 });
    s2.addText(r.pct, { x: barStartX + 0.4 + barW + 0.15, y, w: 1, h: barH, fontSize: 11, fontFace: "Arial", color: C.darkText, valign: "middle", margin: 0 });
  });
  s2.addShape(pres.shapes.RECTANGLE, { x: barStartX + 0.35, y: barY + 6 * (barH + gap) - 0.05, w: 6.8, h: barH + 0.1, fill: { color: "FF0000", transparency: 90 }, line: { color: C.red, width: 2.5, dashType: "dash" } });
  s2.addText("VB.NET ここ！7位…", { x: 7.3, y: barY + 5 * (barH + gap) - 0.2, w: 2.5, h: 0.4, fontSize: 14, fontFace: "Arial Black", color: C.red, valign: "middle", margin: 0 });
  s2.addShape(pres.shapes.LINE, { x: 8.2, y: barY + 5 * (barH + gap) + 0.2, w: 0, h: 0.3, line: { color: C.red, width: 2 } });
  s2.addText("出典: TIOBE Index 2026年2月 / PYPL では17位", { x: 0.5, y: 5.3, w: 9, h: 0.3, fontSize: 10, fontFace: "Arial", color: "888888", margin: 0 });

  // SLIDE 3: Comparison
  let s3 = pres.addSlide();
  s3.background = { color: C.white };
  s3.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.red } });
  s3.addText("VB.NET vs C# vs Python ― なぜダメなのか", { x: 0.5, y: 0.1, w: 9, h: 0.7, fontSize: 22, fontFace: "Arial Black", color: C.white, bold: true, margin: 0 });
  const colW = 2.7, colH = 3.8, colY = 1.2;
  const cols = [
    { x: 0.5, label: "VB.NET", rank: "7位", bgColor: "FDEDEC", borderColor: C.red, icon: iconThumbsDown, statusColor: C.red, statusText: "衰退中" },
    { x: 3.65, label: "C#", rank: "5位", bgColor: "F4ECF7", borderColor: "68217A", icon: iconCrown, statusColor: "68217A", statusText: "2025年の王者" },
    { x: 6.8, label: "Python", rank: "1位", bgColor: "EBF5FB", borderColor: "3776AB", icon: iconRocket, statusColor: "3776AB", statusText: "圧倒的1位" },
  ];
  cols.forEach((col) => {
    s3.addShape(pres.shapes.RECTANGLE, { x: col.x, y: colY, w: colW, h: colH, fill: { color: col.bgColor }, shadow: makeShadow() });
    s3.addShape(pres.shapes.RECTANGLE, { x: col.x, y: colY, w: colW, h: 0.08, fill: { color: col.borderColor } });
    s3.addImage({ data: col.icon, x: col.x + 0.15, y: colY + 0.25, w: 0.5, h: 0.5 });
    s3.addText(col.label, { x: col.x + 0.7, y: colY + 0.2, w: 2, h: 0.4, fontSize: 22, fontFace: "Arial Black", color: C.darkText, bold: true, margin: 0 });
    s3.addText(col.rank, { x: col.x + 0.7, y: colY + 0.55, w: 2, h: 0.3, fontSize: 14, fontFace: "Arial", color: col.statusColor, bold: true, margin: 0 });
    s3.addShape(pres.shapes.RECTANGLE, { x: col.x + 0.3, y: colY + 1.0, w: colW - 0.6, h: 0.35, fill: { color: col.borderColor } });
    s3.addText(col.statusText, { x: col.x + 0.3, y: colY + 1.0, w: colW - 0.6, h: 0.35, fontSize: 13, fontFace: "Arial", color: C.white, bold: true, align: "center", valign: "middle", margin: 0 });
  });
  ["人材が見つからない", "ライブラリが少ない", "学習リソースが減少中", "コミュニティ縮小"].forEach((t, i) => {
    s3.addText("✗ " + t, { x: 0.55, y: 3.0 + i * 0.35, w: 2.5, h: 0.3, fontSize: 11, fontFace: "Arial", color: C.red, margin: 0 });
  });
  [".NETと完全互換", "VBからの移行が容易", "2025年Language of Year", "求人数が圧倒的に多い"].forEach((t, i) => {
    s3.addText("◎ " + t, { x: 3.75, y: 3.0 + i * 0.35, w: 2.5, h: 0.3, fontSize: 11, fontFace: "Arial", color: "68217A", margin: 0 });
  });
  ["AI/ML/データ分析に最強", "世界シェア22.61%", "初心者にも学びやすい", "ライブラリが無限大"].forEach((t, i) => {
    s3.addText("★ " + t, { x: 6.95, y: 3.0 + i * 0.35, w: 2.5, h: 0.3, fontSize: 11, fontFace: "Arial", color: "3776AB", margin: 0 });
  });

  // SLIDE 4: Danger
  let s4 = pres.addSlide();
  s4.background = { color: C.cream };
  s4.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.9, fill: { color: C.orange } });
  s4.addImage({ data: iconWarning, x: 0.3, y: 0.15, w: 0.5, h: 0.5 });
  s4.addText("このまま行くと…VB.NETの危険な未来", { x: 1.0, y: 0.1, w: 8.5, h: 0.7, fontSize: 24, fontFace: "Arial Black", color: C.white, bold: true, margin: 0 });
  const dangers = [
    { icon: iconTrendDown, title: "開発者の枯渇", body: "VB.NETを書ける若手がいない。\n求人しても応募が来ない。\n社内でメンテできる人が退職したら終了。", bgColor: "FEF2F2", accentColor: C.red },
    { icon: iconChip, title: "ハード制御の危機", body: "メーカーがVB.NET向けSDKの\nサポートを終了する可能性大。\n新しいハードに対応できなくなる。", bgColor: "FFF7ED", accentColor: C.orange },
    { icon: iconFire, title: "技術的負債の爆発", body: "移行が遅れるほどコストは膨大に。\n5年後に一気に書き直し？\nそのとき人材も予算もない。", bgColor: "FEF2F2", accentColor: C.red },
  ];
  dangers.forEach((d, i) => {
    const cardX = 0.5 + i * 3.1, cY = 1.3, cW = 2.8, cH = 3.3;
    s4.addShape(pres.shapes.RECTANGLE, { x: cardX, y: cY, w: cW, h: cH, fill: { color: d.bgColor }, shadow: makeShadow() });
    s4.addShape(pres.shapes.RECTANGLE, { x: cardX, y: cY, w: 0.06, h: cH, fill: { color: d.accentColor } });
    s4.addImage({ data: d.icon, x: cardX + 0.25, y: cY + 0.2, w: 0.45, h: 0.45 });
    s4.addText(d.title, { x: cardX + 0.8, y: cY + 0.2, w: 1.9, h: 0.45, fontSize: 16, fontFace: "Arial Black", color: d.accentColor, bold: true, valign: "middle", margin: 0 });
    s4.addText(d.body, { x: cardX + 0.2, y: cY + 0.85, w: cW - 0.4, h: 2.4, fontSize: 12, fontFace: "Arial", color: C.darkText, margin: 0, lineSpacingMultiple: 1.5 });
  });
  s4.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 4.95, w: 9.4, h: 0.5, fill: { color: C.red } });
  s4.addText("「サポート切れてハード制御できなくなるぞ」← 予言ではなく現実", { x: 0.5, y: 4.95, w: 9, h: 0.5, fontSize: 14, fontFace: "Arial Black", color: C.white, bold: true, valign: "middle", align: "center", margin: 0 });

  // SLIDE 5: Conclusion
  let s5 = pres.addSlide();
  s5.background = { color: C.darkBg };
  s5.addImage({ data: iconBulb, x: 0.5, y: 0.3, w: 0.6, h: 0.6 });
  s5.addText("結論：せめてC#に移行しよう", { x: 1.3, y: 0.3, w: 8, h: 0.7, fontSize: 30, fontFace: "Arial Black", color: C.yellow, bold: true, margin: 0 });
  s5.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.1, w: 9, h: 0.03, fill: { color: C.yellow } });
  s5.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 1.4, w: 4.4, h: 3.2, fill: { color: "0F3460" }, shadow: makeShadow() });
  s5.addText("私が経験した現実", { x: 0.6, y: 1.5, w: 4, h: 0.4, fontSize: 16, fontFace: "Arial Black", color: C.yellow, margin: 0 });
  s5.addText([
    { text: "「VB.NETが社内標準です」", options: { fontSize: 12, fontFace: "Arial", color: C.white, breakLine: true } },
    { text: "  → 激怒した", options: { fontSize: 12, fontFace: "Arial", color: C.red, bold: true, breakLine: true } },
    { text: "", options: { fontSize: 8, breakLine: true } },
    { text: "Pythonでプログラム作ったら…", options: { fontSize: 12, fontFace: "Arial", color: C.white, breakLine: true } },
    { text: "  → 「標準じゃない」と却下された", options: { fontSize: 12, fontFace: "Arial", color: C.red, bold: true, breakLine: true } },
    { text: "", options: { fontSize: 8, breakLine: true } },
    { text: "C#ならVB.NETと同じ.NET環境で動く。", options: { fontSize: 12, fontFace: "Arial", color: C.green, breakLine: true } },
    { text: "移行コストも最小限。", options: { fontSize: 12, fontFace: "Arial", color: C.green, breakLine: true } },
    { text: "JSとまでは言わない、せめてC#を！", options: { fontSize: 12, fontFace: "Arial", color: C.yellow, bold: true } },
  ], { x: 0.6, y: 2.05, w: 4, h: 2.4, margin: 0 });
  s5.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.4, w: 4.4, h: 3.2, fill: { color: "0F3460" }, shadow: makeShadow() });
  s5.addText("提案: 段階的な移行プラン", { x: 5.4, y: 1.5, w: 4, h: 0.4, fontSize: 16, fontFace: "Arial Black", color: C.yellow, margin: 0 });
  s5.addText([
    { text: "STEP 1", options: { fontSize: 11, fontFace: "Arial Black", color: C.yellow, breakLine: true } },
    { text: "新規プロジェクトはC#で開始", options: { fontSize: 12, fontFace: "Arial", color: C.white, breakLine: true } },
    { text: "", options: { fontSize: 6, breakLine: true } },
    { text: "STEP 2", options: { fontSize: 11, fontFace: "Arial Black", color: C.yellow, breakLine: true } },
    { text: "既存VBコードを段階的にC#へ変換", options: { fontSize: 12, fontFace: "Arial", color: C.white, breakLine: true } },
    { text: "", options: { fontSize: 6, breakLine: true } },
    { text: "STEP 3", options: { fontSize: 11, fontFace: "Arial Black", color: C.yellow, breakLine: true } },
    { text: "Python導入（データ分析・AI活用）", options: { fontSize: 12, fontFace: "Arial", color: C.white, breakLine: true } },
    { text: "", options: { fontSize: 6, breakLine: true } },
    { text: "STEP 4", options: { fontSize: 11, fontFace: "Arial Black", color: C.yellow, breakLine: true } },
    { text: "VB.NETの完全廃止", options: { fontSize: 12, fontFace: "Arial", color: C.green, bold: true } },
  ], { x: 5.4, y: 2.05, w: 4, h: 2.4, margin: 0 });
  s5.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 4.85, w: 9.2, h: 0.55, fill: { color: C.red } });
  s5.addText("VB.NETを社内標準にしている場合ではない。今すぐ移行を始めよう。", { x: 0.5, y: 4.85, w: 9, h: 0.55, fontSize: 16, fontFace: "Arial Black", color: C.white, bold: true, align: "center", valign: "middle", margin: 0 });

  await pres.writeFile({ fileName: "vbnet_grareco.pptx" });
  console.log("Done: vbnet_grareco.pptx created");
}

main().catch(e => { console.error(e); process.exit(1); });
