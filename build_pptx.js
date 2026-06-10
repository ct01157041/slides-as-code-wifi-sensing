const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10" x 5.625"

// Color palette — Midnight Executive
const C = {
  navy:    "1E2761",  // primary dark background
  iceBlue: "CADCFC",  // secondary light
  white:   "FFFFFF",  // accent / text on dark
  teal:    "00A896",  // highlight / mint
  darkText:"1E2761",  // text on light bg
  midGray: "4A5568",  // body text gray
  lightBg: "F0F4FF",  // very light blue-white
  accentBar:"00A896", // teal accent
};

// Shared helpers
const makeShadow = () => ({
  type: "outer", blur: 5, offset: 2, angle: 135, color: "000000", opacity: 0.12
});

// ============================================================
// SLIDE 1 — Title (dark background)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.navy };

  // Decorative Wi-Fi arc shapes (concentric arcs using ovals)
  // Outer large arc
  s.addShape(pres.shapes.OVAL, {
    x: 7.2, y: -1.5, w: 5.5, h: 5.5,
    fill: { color: C.teal, transparency: 85 },
    line: { color: C.teal, width: 2, transparency: 60 }
  });
  // Middle arc
  s.addShape(pres.shapes.OVAL, {
    x: 7.8, y: -0.9, w: 4.0, h: 4.0,
    fill: { color: C.iceBlue, transparency: 88 },
    line: { color: C.iceBlue, width: 2, transparency: 55 }
  });
  // Inner arc
  s.addShape(pres.shapes.OVAL, {
    x: 8.4, y: -0.3, w: 2.5, h: 2.5,
    fill: { color: C.white, transparency: 92 },
    line: { color: C.white, width: 1.5, transparency: 50 }
  });

  // Bottom decorative bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.175, w: 10, h: 0.45,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });

  // Left accent vertical bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 1.1, w: 0.07, h: 3.1,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });

  // Tag / badge
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.7, y: 1.1, w: 2.8, h: 0.38,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });
  s.addText("IEEE 802.11bf SENSING", {
    x: 0.7, y: 1.1, w: 2.8, h: 0.38,
    fontSize: 9, bold: true, color: C.navy, align: "center", valign: "middle",
    charSpacing: 2, margin: 0
  });

  // Main title
  s.addText("IEEE 802.11bf\n(Wi-Fi Sensing)", {
    x: 0.7, y: 1.6, w: 7.5, h: 1.8,
    fontSize: 42, bold: true, color: C.white,
    align: "left", valign: "top",
    fontFace: "Calibri"
  });

  // Subtitle
  s.addText("技術預報", {
    x: 0.7, y: 3.2, w: 5, h: 0.55,
    fontSize: 22, color: C.iceBlue, bold: false, align: "left",
    fontFace: "Calibri"
  });

  // Separator line
  s.addShape(pres.shapes.LINE, {
    x: 0.7, y: 3.85, w: 4.5, h: 0,
    line: { color: C.teal, width: 1.5 }
  });

  // Member names
  s.addText([
    { text: "周哲瑀  ·  蔡沂呈", options: { bold: false } }
  ], {
    x: 0.7, y: 4.05, w: 5, h: 0.4,
    fontSize: 15, color: C.iceBlue, align: "left", fontFace: "Calibri"
  });

  // Division note
  s.addText("分工：研究動機與背景 (周哲瑀)  ·  核心技術與應用 (蔡沂呈)", {
    x: 0.7, y: 4.5, w: 8.5, h: 0.3,
    fontSize: 10, color: "7FA3DC", align: "left", fontFace: "Calibri", italic: true
  });
}

// ============================================================
// SLIDE 2 — 什麼是 802.11bf？(light background)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: "FFFFFF" };

  // Top accent bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.12,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
  // Teal accent strip
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0.12, w: 10, h: 0.06,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });

  // Slide number badge
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 0.35, w: 0.38, h: 0.38,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });
  s.addText("02", {
    x: 0.45, y: 0.35, w: 0.38, h: 0.38,
    fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  // Title
  s.addText("什麼是 802.11bf？", {
    x: 0.95, y: 0.3, w: 8.5, h: 0.5,
    fontSize: 26, bold: true, color: C.navy, align: "left", fontFace: "Calibri"
  });
  s.addText("研究動機", {
    x: 0.95, y: 0.78, w: 8, h: 0.25,
    fontSize: 12, color: C.teal, bold: true, align: "left", fontFace: "Calibri", charSpacing: 1
  });

  // Divider
  s.addShape(pres.shapes.LINE, {
    x: 0.45, y: 1.1, w: 9.1, h: 0,
    line: { color: C.iceBlue, width: 1 }
  });

  // --- LEFT COLUMN: From comm to sensing ---
  // Left column header with teal bg
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 1.2, w: 4.3, h: 0.42,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
  s.addText("從通訊到感測", {
    x: 0.45, y: 1.2, w: 4.3, h: 0.42,
    fontSize: 14, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  // Antenna/signal icon using shapes
  s.addShape(pres.shapes.OVAL, {
    x: 1.0, y: 1.78, w: 1.3, h: 1.3,
    fill: { color: C.iceBlue, transparency: 30 },
    line: { color: C.teal, width: 2 }
  });
  s.addShape(pres.shapes.OVAL, {
    x: 1.25, y: 2.03, w: 0.8, h: 0.8,
    fill: { color: C.teal, transparency: 40 },
    line: { color: C.navy, width: 1.5 }
  });
  s.addShape(pres.shapes.OVAL, {
    x: 1.45, y: 2.23, w: 0.4, h: 0.4,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });

  s.addText([
    { text: "傳統 Wi-Fi", options: { bold: true, breakLine: true } },
    { text: "僅用於傳輸資料", options: { breakLine: true } },
    { text: "802.11bf", options: { bold: true, color: C.teal, breakLine: true } },
    { text: "讓 Wi-Fi 具備雷達般感知能力", options: {} }
  ], {
    x: 2.5, y: 1.75, w: 2.3, h: 1.5,
    fontSize: 12, color: C.midGray, align: "left", valign: "top", fontFace: "Calibri"
  });

  // --- RIGHT COLUMN: Why do we need it? ---
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.1, y: 1.2, w: 4.4, h: 0.42,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });
  s.addText("為什麼需要它？", {
    x: 5.1, y: 1.2, w: 4.4, h: 0.42,
    fontSize: 14, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  // 3 reason boxes
  const reasons = [
    { icon: "🔒", label: "隱私性", desc: "無需攝影機，避免影像外流" },
    { icon: "📡", label: "穿透力", desc: "訊號可穿牆，達成全屋覆蓋" },
    { icon: "💡", label: "低成本", desc: "活用現有路由器，不需額外感測設備" },
  ];
  reasons.forEach((r, i) => {
    const ry = 1.75 + i * 1.05;
    s.addShape(pres.shapes.RECTANGLE, {
      x: 5.1, y: ry, w: 4.4, h: 0.92,
      fill: { color: C.lightBg }, line: { color: C.iceBlue, width: 1 },
      shadow: makeShadow()
    });
    // Teal left bar
    s.addShape(pres.shapes.RECTANGLE, {
      x: 5.1, y: ry, w: 0.07, h: 0.92,
      fill: { color: C.teal }, line: { color: C.teal, width: 0 }
    });
    s.addText(r.label, {
      x: 5.28, y: ry + 0.08, w: 3.8, h: 0.32,
      fontSize: 13, bold: true, color: C.navy, align: "left", fontFace: "Calibri", margin: 0
    });
    s.addText(r.desc, {
      x: 5.28, y: ry + 0.4, w: 4.1, h: 0.44,
      fontSize: 11, color: C.midGray, align: "left", fontFace: "Calibri", margin: 0
    });
  });

  // Bottom bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.375, w: 10, h: 0.25,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
}

// ============================================================
// SLIDE 3 — 核心技術：CSI 與多頻段 (light background)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: "FFFFFF" };

  // Top accent bars
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.12,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0.12, w: 10, h: 0.06,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });

  // Slide badge
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 0.35, w: 0.38, h: 0.38,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });
  s.addText("03", {
    x: 0.45, y: 0.35, w: 0.38, h: 0.38,
    fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  // Title
  s.addText("核心技術：CSI 與多頻段", {
    x: 0.95, y: 0.3, w: 8.5, h: 0.5,
    fontSize: 26, bold: true, color: C.navy, align: "left", fontFace: "Calibri"
  });

  // Divider
  s.addShape(pres.shapes.LINE, {
    x: 0.45, y: 0.95, w: 9.1, h: 0,
    line: { color: C.iceBlue, width: 1 }
  });

  // --- CSI Section (top row full width) ---
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 1.05, w: 9.1, h: 0.4,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
  s.addText("CSI 感測原理", {
    x: 0.45, y: 1.05, w: 9.1, h: 0.4,
    fontSize: 14, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  // CSI description with wave visualization
  // Signal wave shape hints using lines
  const waveY = 1.75;
  const waveColors = [C.teal, "5B8FF9", C.navy];
  for (let j = 0; j < 3; j++) {
    s.addShape(pres.shapes.OVAL, {
      x: 0.5 + j * 0.55, y: waveY, w: 0.5 + j * 0.2, h: 0.5 + j * 0.2,
      fill: { color: waveColors[j], transparency: 70 },
      line: { color: waveColors[j], width: 1.5, transparency: 20 }
    });
  }

  s.addText([
    { text: "振幅 (Amplitude)", options: { bold: true, color: C.teal } },
    { text: " 與 ", options: {} },
    { text: "相位 (Phase)", options: { bold: true, color: C.navy } },
    { text: " 波動監測", options: { breakLine: true } },
    { text: "透過分析多路徑訊號的微小擾動，精準辨識：", options: { breakLine: true } },
    { text: "人體移動", options: { bold: true } },
    { text: " ／ ", options: {} },
    { text: "呼吸頻率", options: { bold: true } },
    { text: " ／ ", options: {} },
    { text: "手勢", options: { bold: true } }
  ], {
    x: 2.3, y: 1.58, w: 7.2, h: 0.85,
    fontSize: 13, color: C.midGray, align: "left", valign: "top", fontFace: "Calibri"
  });

  // Divider between CSI and freq sections
  s.addShape(pres.shapes.LINE, {
    x: 0.45, y: 2.55, w: 9.1, h: 0,
    line: { color: C.iceBlue, width: 1, dashType: "dash" }
  });

  // --- Frequency Band Split ---
  s.addText("頻段分工", {
    x: 0.45, y: 2.62, w: 9.1, h: 0.32,
    fontSize: 14, bold: true, color: C.navy, align: "center", fontFace: "Calibri"
  });

  // LEFT: Sub-7GHz card
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 3.0, w: 4.3, h: 2.3,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 },
    shadow: makeShadow()
  });
  // Top teal accent
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 3.0, w: 4.3, h: 0.1,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });
  // Big frequency label
  s.addText("Sub-7GHz", {
    x: 0.55, y: 3.08, w: 4.1, h: 0.55,
    fontSize: 22, bold: true, color: C.teal, align: "center", fontFace: "Calibri"
  });
  s.addText("2.4 / 5 / 6 GHz", {
    x: 0.55, y: 3.58, w: 4.1, h: 0.3,
    fontSize: 12, color: C.iceBlue, align: "center", fontFace: "Calibri"
  });
  // Divider
  s.addShape(pres.shapes.LINE, {
    x: 0.8, y: 3.95, w: 3.6, h: 0,
    line: { color: C.teal, width: 1 }
  });
  s.addText([
    { text: "穿透力強", options: { bold: true, breakLine: true } },
    { text: "全屋覆蓋範圍廣", options: { breakLine: true } },
    { text: "· 跌倒偵測", options: { bullet: true, breakLine: true } },
    { text: "· 人體存在偵測", options: { bullet: true } }
  ], {
    x: 0.7, y: 4.0, w: 3.9, h: 1.2,
    fontSize: 12, color: C.white, align: "left", fontFace: "Calibri"
  });

  // RIGHT: 60GHz card
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.25, y: 3.0, w: 4.3, h: 2.3,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 },
    shadow: makeShadow()
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.25, y: 3.0, w: 4.3, h: 0.1,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
  s.addText("60GHz", {
    x: 5.35, y: 3.08, w: 4.1, h: 0.55,
    fontSize: 22, bold: true, color: C.white, align: "center", fontFace: "Calibri"
  });
  s.addText("mmWave 毫米波", {
    x: 5.35, y: 3.58, w: 4.1, h: 0.3,
    fontSize: 12, color: C.navy, align: "center", fontFace: "Calibri"
  });
  s.addShape(pres.shapes.LINE, {
    x: 5.6, y: 3.95, w: 3.6, h: 0,
    line: { color: C.white, width: 1 }
  });
  s.addText([
    { text: "高解析度", options: { bold: true, breakLine: true } },
    { text: "精細感測能力", options: { breakLine: true } },
    { text: "· 手勢辨識", options: { bullet: true, breakLine: true } },
    { text: "· 精微生理訊號監控", options: { bullet: true } }
  ], {
    x: 5.5, y: 4.0, w: 3.9, h: 1.2,
    fontSize: 12, color: C.white, align: "left", fontFace: "Calibri"
  });

  // VS divider badge
  s.addShape(pres.shapes.OVAL, {
    x: 4.65, y: 3.75, w: 0.72, h: 0.72,
    fill: { color: C.white }, line: { color: C.iceBlue, width: 2 }
  });
  s.addText("VS", {
    x: 4.65, y: 3.75, w: 0.72, h: 0.72,
    fontSize: 13, bold: true, color: C.navy, align: "center", valign: "middle", margin: 0
  });

  // Bottom bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.375, w: 10, h: 0.25,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
}

// ============================================================
// SLIDE 4 — 多元應用情境 (light background, 3-column cards)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: "FFFFFF" };

  // Top accent bars
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.12,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0.12, w: 10, h: 0.06,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });

  // Slide badge
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 0.35, w: 0.38, h: 0.38,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });
  s.addText("04", {
    x: 0.45, y: 0.35, w: 0.38, h: 0.38,
    fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  // Title
  s.addText("多元應用情境", {
    x: 0.95, y: 0.3, w: 8.5, h: 0.5,
    fontSize: 26, bold: true, color: C.navy, align: "left", fontFace: "Calibri"
  });

  // Subtitle
  s.addText("IEEE 802.11bf 的三大核心應用領域", {
    x: 0.95, y: 0.78, w: 8, h: 0.25,
    fontSize: 12, color: C.teal, bold: false, align: "left", fontFace: "Calibri"
  });

  // Divider
  s.addShape(pres.shapes.LINE, {
    x: 0.45, y: 1.1, w: 9.1, h: 0,
    line: { color: C.iceBlue, width: 1 }
  });

  // 3-column card layout
  const cards = [
    {
      title: "醫療照護",
      subtitle: "Healthcare Sensing",
      color: "2563EB",
      iconColor: "93C5FD",
      points: [
        "非接觸式監測長者跌倒",
        "呼吸品質即時分析",
        "心率偵測 (resting HR)",
        "睡眠狀態監控"
      ]
    },
    {
      title: "智慧安全",
      subtitle: "Smart Security",
      color: C.navy,
      iconColor: C.iceBlue,
      points: [
        "虛擬電子圍籬",
        "全黑環境入侵偵測",
        "無攝影機隱私保護",
        "多區域同步監控"
      ]
    },
    {
      title: "智慧節能",
      subtitle: "Smart Energy Saving",
      color: "059669",
      iconColor: "6EE7B7",
      points: [
        "室內人數自動偵測",
        "智慧燈光自動控制",
        "空調節能優化",
        "空間使用率分析"
      ]
    }
  ];

  const cardW = 2.9;
  const cardH = 3.9;
  const cardY = 1.25;
  const gap = 0.22;
  const startX = 0.45;

  cards.forEach((card, i) => {
    const cx = startX + i * (cardW + gap);

    // Card background
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: cardY, w: cardW, h: cardH,
      fill: { color: C.lightBg }, line: { color: C.iceBlue, width: 1 },
      shadow: makeShadow()
    });

    // Card header
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: cardY, w: cardW, h: 0.85,
      fill: { color: card.color }, line: { color: card.color, width: 0 }
    });

    // Decorative circle icon area
    s.addShape(pres.shapes.OVAL, {
      x: cx + 0.18, y: cardY + 0.1, w: 0.65, h: 0.65,
      fill: { color: card.iconColor, transparency: 30 },
      line: { color: card.iconColor, width: 1.5 }
    });

    // Card title
    s.addText(card.title, {
      x: cx + 0.9, y: cardY + 0.08, w: cardW - 1.0, h: 0.42,
      fontSize: 16, bold: true, color: C.white, align: "left", fontFace: "Calibri", margin: 0
    });
    s.addText(card.subtitle, {
      x: cx + 0.9, y: cardY + 0.48, w: cardW - 1.0, h: 0.26,
      fontSize: 9, color: card.iconColor, align: "left", fontFace: "Calibri", margin: 0
    });

    // Bullet points
    card.points.forEach((pt, pi) => {
      const py = cardY + 1.02 + pi * 0.68;
      // Point row bg (alternating)
      if (pi % 2 === 0) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: cx, y: py - 0.05, w: cardW, h: 0.62,
          fill: { color: C.iceBlue, transparency: 70 }, line: { color: C.iceBlue, width: 0 }
        });
      }
      // Teal dot
      s.addShape(pres.shapes.OVAL, {
        x: cx + 0.15, y: py + 0.13, w: 0.18, h: 0.18,
        fill: { color: card.color }, line: { color: card.color, width: 0 }
      });
      s.addText(pt, {
        x: cx + 0.42, y: py, w: cardW - 0.52, h: 0.52,
        fontSize: 11.5, color: C.darkText, align: "left", valign: "middle", fontFace: "Calibri", margin: 0
      });
    });
  });

  // Bottom bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.375, w: 10, h: 0.25,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
}

// ============================================================
// SLIDE 5 — 優缺點分析與期末展望 (light background)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: "FFFFFF" };

  // Top accent bars
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.12,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0.12, w: 10, h: 0.06,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });

  // Slide badge
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 0.35, w: 0.38, h: 0.38,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });
  s.addText("05", {
    x: 0.45, y: 0.35, w: 0.38, h: 0.38,
    fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  // Title
  s.addText("優缺點分析與期末展望", {
    x: 0.95, y: 0.3, w: 8.5, h: 0.5,
    fontSize: 26, bold: true, color: C.navy, align: "left", fontFace: "Calibri"
  });

  // Divider
  s.addShape(pres.shapes.LINE, {
    x: 0.45, y: 0.95, w: 9.1, h: 0,
    line: { color: C.iceBlue, width: 1 }
  });

  // --- LEFT: Challenge Box ---
  // Header
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 1.05, w: 4.25, h: 0.42,
    fill: { color: "DC2626" }, line: { color: "DC2626", width: 0 }
  });
  s.addText("⚠ 面臨挑戰", {
    x: 0.45, y: 1.05, w: 4.25, h: 0.42,
    fontSize: 14, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  // Challenge content box
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 1.47, w: 4.25, h: 2.1,
    fill: { color: "FFF5F5" }, line: { color: "FECACA", width: 1 }
  });

  const challenges = [
    { title: "環境干擾", desc: "風扇、寵物等移動物體可能造成誤判" },
    { title: "演算法需求", desc: "需要強大 AI 演算法處理 CSI 數據" },
    { title: "標準化挑戰", desc: "各廠商設備支援程度不一" }
  ];
  challenges.forEach((ch, ci) => {
    const cy = 1.57 + ci * 0.65;
    // Red dot
    s.addShape(pres.shapes.OVAL, {
      x: 0.6, y: cy + 0.05, w: 0.2, h: 0.2,
      fill: { color: "DC2626" }, line: { color: "DC2626", width: 0 }
    });
    s.addText(ch.title, {
      x: 0.9, y: cy, w: 3.65, h: 0.28,
      fontSize: 12, bold: true, color: "991B1B", align: "left", fontFace: "Calibri", margin: 0
    });
    s.addText(ch.desc, {
      x: 0.9, y: cy + 0.28, w: 3.65, h: 0.3,
      fontSize: 11, color: C.midGray, align: "left", fontFace: "Calibri", margin: 0
    });
  });

  // --- RIGHT: Roadmap Box ---
  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.0, y: 1.05, w: 4.55, h: 0.42,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
  s.addText("期末研究重點", {
    x: 5.0, y: 1.05, w: 4.55, h: 0.42,
    fontSize: 14, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
  });

  s.addShape(pres.shapes.RECTANGLE, {
    x: 5.0, y: 1.47, w: 4.55, h: 2.1,
    fill: { color: C.lightBg }, line: { color: C.iceBlue, width: 1 }
  });

  const milestones = [
    { num: "1", text: "深入探討 802.11bf 感測測量程序 (Sensing Procedure)" },
    { num: "2", text: "分析主流 AI 演算法如何處理 CSI 訊號以提高精確度" },
    { num: "3", text: "整理相關實作案例之數據分析" }
  ];
  milestones.forEach((m, mi) => {
    const my = 1.57 + mi * 0.65;
    // Number badge
    s.addShape(pres.shapes.RECTANGLE, {
      x: 5.15, y: my, w: 0.32, h: 0.52,
      fill: { color: C.teal }, line: { color: C.teal, width: 0 }
    });
    s.addText(m.num, {
      x: 5.15, y: my, w: 0.32, h: 0.52,
      fontSize: 14, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
    });
    s.addText(m.text, {
      x: 5.56, y: my + 0.02, w: 3.85, h: 0.5,
      fontSize: 11.5, color: C.darkText, align: "left", valign: "middle", fontFace: "Calibri", margin: 0
    });
  });

  // --- Bottom summary strip ---
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.45, y: 3.72, w: 9.1, h: 0.9,
    fill: { color: C.iceBlue, transparency: 30 }, line: { color: C.iceBlue, width: 1 }
  });
  s.addText([
    { text: "核心目標：", options: { bold: true, color: C.navy } },
    { text: "透過期末深度研究，理解 802.11bf 從標準規範到實際 AI 落地的完整技術路徑", options: { color: C.midGray } }
  ], {
    x: 0.65, y: 3.82, w: 8.7, h: 0.6,
    fontSize: 13, align: "left", valign: "middle", fontFace: "Calibri"
  });

  // Bottom bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.375, w: 10, h: 0.25,
    fill: { color: C.navy }, line: { color: C.navy, width: 0 }
  });
}

// ============================================================
// SLIDE 6 — 結論 (dark background — sandwich closure)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.navy };

  // Decorative geometric shapes (top right)
  s.addShape(pres.shapes.OVAL, {
    x: 7.5, y: -0.8, w: 4.5, h: 4.5,
    fill: { color: C.teal, transparency: 88 },
    line: { color: C.teal, width: 1.5, transparency: 65 }
  });
  s.addShape(pres.shapes.OVAL, {
    x: 8.2, y: -0.2, w: 3.0, h: 3.0,
    fill: { color: C.iceBlue, transparency: 90 },
    line: { color: C.iceBlue, width: 1, transparency: 60 }
  });

  // Bottom-left decorative
  s.addShape(pres.shapes.OVAL, {
    x: -1.0, y: 4.0, w: 3.5, h: 3.5,
    fill: { color: C.teal, transparency: 90 },
    line: { color: C.teal, width: 1, transparency: 70 }
  });

  // Bottom accent bar
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 5.175, w: 10, h: 0.45,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });

  // Top label strip
  s.addShape(pres.shapes.RECTANGLE, {
    x: 3.3, y: 0.5, w: 3.4, h: 0.38,
    fill: { color: C.teal }, line: { color: C.teal, width: 0 }
  });
  s.addText("CONCLUSION · 結論", {
    x: 3.3, y: 0.5, w: 3.4, h: 0.38,
    fontSize: 10, bold: true, color: C.white, align: "center", valign: "middle",
    charSpacing: 2, margin: 0
  });

  // Main conclusion text
  s.addText("Network as a Sensor", {
    x: 1.0, y: 1.05, w: 8, h: 0.7,
    fontSize: 36, bold: true, color: C.teal, align: "center", fontFace: "Calibri"
  });
  s.addText("網路即感測器", {
    x: 1.0, y: 1.68, w: 8, h: 0.5,
    fontSize: 22, color: C.iceBlue, align: "center", fontFace: "Calibri"
  });

  // Separator
  s.addShape(pres.shapes.LINE, {
    x: 2.5, y: 2.3, w: 5, h: 0,
    line: { color: C.teal, width: 1.5 }
  });

  // Core value text
  s.addText(
    "802.11bf 讓現有 Wi-Fi 基礎設施轉型為無所不在的感測網絡\n" +
    "實現智慧生活、醫療照護與節能減碳的全方位價值",
    {
      x: 1.0, y: 2.45, w: 8, h: 1.0,
      fontSize: 14, color: C.iceBlue, align: "center", valign: "top", fontFace: "Calibri"
    }
  );

  // Key icons row (using shapes as icons)
  const iconItems = [
    { label: "感測" },
    { label: "智慧" },
    { label: "節能" }
  ];
  const iconStartX = 2.5;
  const iconGap = 1.7;
  iconItems.forEach((item, ii) => {
    const ix = iconStartX + ii * iconGap;
    s.addShape(pres.shapes.OVAL, {
      x: ix, y: 3.6, w: 0.7, h: 0.7,
      fill: { color: C.teal, transparency: 20 },
      line: { color: C.iceBlue, width: 1.5 }
    });
    s.addText(item.label, {
      x: ix, y: 3.6, w: 0.7, h: 0.7,
      fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle", margin: 0
    });
  });

  // Q&A / Thank you
  s.addText("感謝聆聽", {
    x: 1.0, y: 4.42, w: 8, h: 0.45,
    fontSize: 18, bold: true, color: C.white, align: "center", fontFace: "Calibri"
  });
  s.addText("Q & A  歡迎提問", {
    x: 3.3, y: 4.88, w: 3.4, h: 0.28,
    fontSize: 11, color: C.white, align: "center", fontFace: "Calibri"
  });
}

// Write output
const outPath = "C:\\Users\\chris\\無線區域網路\\IEEE 802.11bf (Wi-Fi Sensing).pptx";
pres.writeFile({ fileName: outPath })
  .then(() => console.log("DONE: " + outPath))
  .catch(e => { console.error("ERROR:", e); process.exit(1); });
