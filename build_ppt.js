const pptxgen = require("pptxgenjs");
const fs = require("fs");
const https = require("https");
const http = require("http");
const os = require("os");
const path = require("path");

const jsonPath = process.argv[2];
const outputPath = process.argv[3];

if (!jsonPath || !outputPath) {
  console.error("Usage: node build_ppt.js <json_path> <output_path>");
  process.exit(1);
}

const data = JSON.parse(fs.readFileSync(jsonPath, "utf8"));

// ── COLOR PALETTE ─────────────────────────────────────────────────────────────
const C = {
  navyDark:   "1E2761",
  navyMid:    "2E3D8F",
  navyLight:  "3D52A0",
  iceBlue:    "CADCFC",
  white:      "FFFFFF",
  lightGray:  "F4F6FB",
  offWhite:   "EEF2FF",
  textDark:   "1A1A2E",
  textMid:    "3D4A6B",
  accent:     "F5A623",
  accentSoft: "FFF3DC",
  tipBg:      "E8F4FD",
  tipText:    "1A5276",
  mcqCorrect: "1E8449",
  mcqOption:  "2C3E50",
  examRed:    "C0392B",
  trapBg:     "FDEDEC",
  revisionBg: "EBF5FB",
};

const shadow = () => ({
  type: "outer", blur: 5, offset: 2,
  angle: 135, color: "000000", opacity: 0.1
});

// ── IMAGE DOWNLOAD ────────────────────────────────────────────────────────────
function downloadImage(url) {
  return new Promise((resolve) => {
    if (!url || typeof url !== "string" || url.trim() === "") return resolve(null);
    try {
      const ext = url.includes(".png") ? ".png" : url.includes(".webp") ? ".webp" : ".jpg";
      const tmpFile = path.join(os.tmpdir(), `ppt_img_${Date.now()}${ext}`);
      const client = url.startsWith("https") ? https : http;

      const req = client.get(url, {
        timeout: 15000,
        headers: { "User-Agent": "Mozilla/5.0 PPT-Builder/1.0" }
      }, (res) => {
        if (res.statusCode === 301 || res.statusCode === 302) {
          fs.unlink(tmpFile, () => {});
          return downloadImage(res.headers.location).then(resolve);
        }
        if (res.statusCode !== 200) {
          fs.unlink(tmpFile, () => {});
          return resolve(null);
        }
        const file = fs.createWriteStream(tmpFile);
        res.pipe(file);
        file.on("finish", () => { file.close(); resolve(tmpFile); });
        file.on("error", () => { fs.unlink(tmpFile, () => {}); resolve(null); });
      });
      req.on("error", () => { fs.unlink(tmpFile, () => {}); resolve(null); });
      req.on("timeout", () => { req.destroy(); fs.unlink(tmpFile, () => {}); resolve(null); });
    } catch { resolve(null); }
  });
}

// ── RESOLVE IMAGE URL (handle SVG → PNG via Wikimedia) ───────────────────────
function resolveImageUrl(rawUrl) {
  if (!rawUrl) return null;
  if (rawUrl.includes(".svg")) {
    const filename = rawUrl.split("/").pop().split("?")[0];
    return `https://commons.wikimedia.org/wiki/Special:FilePath/${encodeURIComponent(filename)}?width=800`;
  }
  return rawUrl;
}

// ── SHARED HELPERS ────────────────────────────────────────────────────────────

// Standard content slide header bar
function addHeader(s, pres, heading, accentColor) {
  const hColor = accentColor || C.navyMid;
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.95,
    fill: { color: hColor }, line: { color: hColor }
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.12, h: 5.625,
    fill: { color: C.navyDark }, line: { color: C.navyDark }
  });
  s.addText(heading || "", {
    x: 0.25, y: 0, w: 9.5, h: 0.95,
    fontSize: 22, color: C.white,
    bold: true, valign: "middle", fontFace: "Calibri", margin: 0
  });
}

// Teacher tip footer bar — rendered on all slides that have teacher_tip
function addTeacherTip(s, pres, tipText) {
  if (!tipText) return;
  // Tip label icon
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.12, y: 4.98, w: 9.88, h: 0.55,
    fill: { color: C.tipBg }, line: { color: C.iceBlue, width: 0.75 }
  });
  s.addText("📌 Teacher: " + tipText, {
    x: 0.2, y: 4.98, w: 9.7, h: 0.55,
    fontSize: 10.5, color: C.tipText,
    italic: true, valign: "middle", fontFace: "Calibri", margin: 4
  });
}

// Bullets with optional side image — core layout for all content slides
// imgPath: local file path or null
// bulletAreaH: height available for bullets (adjusted if teacher_tip present)
function addBulletsWithImage(s, pres, bullets, imgPath, hasTeacherTip) {
  const tipH = hasTeacherTip ? 0.6 : 0;
  const contentTop = 1.0;
  const contentBottom = 4.95 - tipH;
  const contentH = contentBottom - contentTop;

  if (imgPath) {
    // LEFT: bullets (55% width), RIGHT: image (42% width)
    try {
      s.addImage({
        path: imgPath,
        x: 5.7, y: contentTop + 0.1,
        w: 4.05, h: contentH - 0.2,
        sizing: { type: "contain", w: 4.05, h: contentH - 0.2 }
      });
      // Subtle border around image
      s.addShape(pres.shapes.RECTANGLE, {
        x: 5.7, y: contentTop + 0.1, w: 4.05, h: contentH - 0.2,
        fill: { type: "none" },
        line: { color: C.iceBlue, width: 0.75 }
      });
    } catch (e) {
      console.warn("Image render failed:", e.message);
      imgPath = null;
    }
  }

  const bulletW = imgPath ? 5.2 : 9.3;
  if (bullets && bullets.length > 0) {
    const items = bullets.map((b, i) => ({
      text: String(b),
      options: {
        bullet: { type: "bullet", characterCode: "25A0", color: C.accent },
        breakLine: i < bullets.length - 1,
        fontSize: imgPath ? 13.5 : 15,
        color: C.textDark,
        paraSpaceAfter: imgPath ? 10 : 12,
        indentLevel: 0
      }
    }));
    s.addText(items, {
      x: 0.35, y: contentTop + 0.1,
      w: bulletW, h: contentH - 0.2,
      valign: "top", fontFace: "Calibri",
      lineSpacingMultiple: 1.15
    });
  }
}

// ── MAIN BUILD ────────────────────────────────────────────────────────────────
async function buildPPT() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title = data.ppt_title || "Presentation";
  pres.author = "EduBot Automation";

  const slides = data.slides || [];
  const tempFiles = [];

  // Pre-fetch global topic image
  const titleSlide = slides.find(s => s.type === "title_slide");
  const rawGlobalUrl = titleSlide?.image_url || data.image_url || null;
  const globalImgUrl = resolveImageUrl(rawGlobalUrl);
  let globalImgPath = null;

  if (globalImgUrl) {
    console.log("Fetching topic image:", globalImgUrl);
    globalImgPath = await downloadImage(globalImgUrl);
    if (globalImgPath) {
      tempFiles.push(globalImgPath);
      console.log("Topic image ready:", globalImgPath);
    } else {
      console.warn("Topic image download failed — slides will render without side image.");
    }
  }

  for (const slide of slides) {
    const s = pres.addSlide();
    const hasTip = !!slide.teacher_tip;

    // ════════════════════════════════════════════════════════════════════════
    // TITLE SLIDE
    // ════════════════════════════════════════════════════════════════════════
    if (slide.type === "title_slide") {
      s.background = { color: C.navyDark };

      // Top & bottom accent stripes
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 0.1, fill: { color: C.accent }, line: { color: C.accent }
      });
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 5.52, w: 10, h: 0.1, fill: { color: C.accent }, line: { color: C.accent }
      });

      // Category pill
      if (slide.category || data.category) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: 3.5, y: 1.1, w: 3, h: 0.42,
          fill: { color: C.navyMid }, line: { color: C.iceBlue, width: 1 }
        });
        s.addText((slide.category || data.category).toUpperCase(), {
          x: 3.5, y: 1.1, w: 3, h: 0.42,
          fontSize: 11, color: C.iceBlue, bold: true,
          align: "center", valign: "middle", margin: 0
        });
      }

      // Main title
      s.addText(slide.heading || data.ppt_title || "Presentation", {
        x: 0.5, y: 1.7, w: 9, h: 1.6,
        fontSize: 40, color: C.white, bold: true,
        align: "center", valign: "middle", fontFace: "Calibri"
      });

      // Subheading
      if (slide.subheading) {
        s.addText(slide.subheading, {
          x: 0.5, y: 3.35, w: 9, h: 0.55,
          fontSize: 18, color: C.iceBlue,
          align: "center", valign: "middle", fontFace: "Calibri"
        });
      }

      // Key fact bar
      if (slide.key_fact) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: 1.2, y: 4.05, w: 7.6, h: 0.58,
          fill: { color: C.accent }, line: { color: C.accent }
        });
        s.addText(slide.key_fact, {
          x: 1.2, y: 4.05, w: 7.6, h: 0.58,
          fontSize: 13, color: C.navyDark, bold: true,
          align: "center", valign: "middle", margin: 0
        });
      }

    // ════════════════════════════════════════════════════════════════════════
    // CLOSING SLIDE
    // ════════════════════════════════════════════════════════════════════════
    } else if (slide.type === "closing_slide" || slide.type === "summary_slide") {
      s.background = { color: C.navyDark };

      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 0.1, fill: { color: C.accent }, line: { color: C.accent }
      });

      s.addText(slide.heading || "Top Exam Facts", {
        x: 0.5, y: 0.18, w: 9, h: 0.8,
        fontSize: 28, color: C.white, bold: true,
        align: "center", fontFace: "Calibri"
      });

      const bullets = (slide.bullets || []).slice(0, 5);
      const maxCards = bullets.length || 1;
      const gapW = 0.1;
      const totalGap = gapW * (maxCards - 1);
      const cardW = (8.5 - totalGap) / maxCards;
      const startX = (10 - 8.5) / 2;
      const cardColors = ["2E3D8F","1A5276","145A32","7D6608","6E2F1A"];

      bullets.forEach((fact, i) => {
        const cx = startX + i * (cardW + gapW);
        s.addShape(pres.shapes.RECTANGLE, {
          x: cx, y: 1.15, w: cardW, h: 3.75,
          fill: { color: cardColors[i % cardColors.length] },
          line: { color: C.iceBlue, width: 0.5 },
          shadow: shadow()
        });
        // Number badge
        s.addShape(pres.shapes.OVAL, {
          x: cx + cardW / 2 - 0.22, y: 1.2, w: 0.44, h: 0.44,
          fill: { color: C.accent }, line: { color: C.accent }
        });
        s.addText(String(i + 1), {
          x: cx + cardW / 2 - 0.22, y: 1.2, w: 0.44, h: 0.44,
          fontSize: 12, color: C.navyDark, bold: true,
          align: "center", valign: "middle", margin: 0
        });
        s.addText(fact, {
          x: cx + 0.08, y: 1.75, w: cardW - 0.16, h: 2.95,
          fontSize: 11.5, color: C.white,
          align: "center", valign: "top",
          fontFace: "Calibri", margin: 4,
          lineSpacingMultiple: 1.2
        });
      });

      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 5.2, w: 10, h: 0.425,
        fill: { color: C.accent }, line: { color: C.accent }
      });
      s.addText("Prepared for Banking & SSC Competitive Exam Students", {
        x: 0, y: 5.2, w: 10, h: 0.425,
        fontSize: 11, color: C.navyDark, bold: true,
        align: "center", valign: "middle", margin: 0
      });

    // ════════════════════════════════════════════════════════════════════════
    // MCQ SLIDE
    // ════════════════════════════════════════════════════════════════════════
    } else if (slide.type === "mcq_slide") {
      s.background = { color: C.offWhite };

      addHeader(s, pres, slide.heading || "Practice Question", C.navyMid);

      // Question box
      if (slide.mcq_question) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.25, y: 1.05, w: 9.5, h: 0.75,
          fill: { color: C.navyDark }, line: { color: C.navyDark },
          shadow: shadow()
        });
        s.addText(slide.mcq_question, {
          x: 0.35, y: 1.05, w: 9.3, h: 0.75,
          fontSize: 14, color: C.white, bold: true,
          valign: "middle", fontFace: "Calibri", margin: 6
        });
      }

      // Options — 2×2 grid
      const opts = slide.mcq_options || [];
      const answer = (slide.mcq_answer || "").toUpperCase();
      const optPositions = [
        { x: 0.25, y: 2.0 },
        { x: 5.1,  y: 2.0 },
        { x: 0.25, y: 3.05 },
        { x: 5.1,  y: 3.05 }
      ];

      opts.slice(0, 4).forEach((opt, i) => {
        const optLetter = ["A","B","C","D"][i];
        const isCorrect = answer === optLetter;
        const bgColor = isCorrect ? "D5F5E3" : C.white;
        const borderColor = isCorrect ? C.mcqCorrect : C.iceBlue;
        const { x, y } = optPositions[i];

        s.addShape(pres.shapes.RECTANGLE, {
          x, y, w: 4.6, h: 0.72,
          fill: { color: bgColor },
          line: { color: borderColor, width: isCorrect ? 1.5 : 0.75 },
          shadow: shadow()
        });

        // Option letter badge
        s.addShape(pres.shapes.RECTANGLE, {
          x: x + 0.05, y: y + 0.08, w: 0.45, h: 0.56,
          fill: { color: isCorrect ? C.mcqCorrect : C.navyMid },
          line: { color: isCorrect ? C.mcqCorrect : C.navyMid }
        });
        s.addText(optLetter, {
          x: x + 0.05, y: y + 0.08, w: 0.45, h: 0.56,
          fontSize: 13, color: C.white, bold: true,
          align: "center", valign: "middle", margin: 0
        });

        s.addText(opt.replace(/^[A-D]\.\s*/i, ""), {
          x: x + 0.6, y, w: 3.95, h: 0.72,
          fontSize: 13, color: C.textDark,
          valign: "middle", fontFace: "Calibri", margin: 4
        });
      });

      // Answer line
      if (slide.mcq_answer) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.25, y: 4.1, w: 9.5, h: 0.42,
          fill: { color: "D5F5E3" }, line: { color: C.mcqCorrect, width: 1 }
        });
        s.addText(`✅  Correct Answer: Option ${answer}`, {
          x: 0.35, y: 4.1, w: 9.3, h: 0.42,
          fontSize: 13, color: C.mcqCorrect, bold: true,
          valign: "middle", fontFace: "Calibri", margin: 4
        });
      }

      addTeacherTip(s, pres, slide.teacher_tip);

    // ════════════════════════════════════════════════════════════════════════
    // EXAM TRAP SLIDE
    // ════════════════════════════════════════════════════════════════════════
    } else if (slide.type === "exam_trap_slide") {
      s.background = { color: C.offWhite };

      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 0.95,
        fill: { color: C.examRed }, line: { color: C.examRed }
      });
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 0.12, h: 5.625,
        fill: { color: "922B21" }, line: { color: "922B21" }
      });
      s.addText("⚠️  " + (slide.heading || "Common Exam Mistakes"), {
        x: 0.25, y: 0, w: 9.5, h: 0.95,
        fontSize: 22, color: C.white, bold: true,
        valign: "middle", fontFace: "Calibri", margin: 0
      });

      const traps = slide.bullets || [];
      const tipH = hasTip ? 0.65 : 0;
      const boxH = Math.min(0.82, (3.85 - tipH) / Math.max(traps.length, 1));

      traps.slice(0, 5).forEach((trap, i) => {
        const y = 1.08 + i * (boxH + 0.1);
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.25, y, w: 9.5, h: boxH,
          fill: { color: C.trapBg },
          line: { color: "E6B0AA", width: 0.75 },
          shadow: shadow()
        });
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.25, y, w: 0.35, h: boxH,
          fill: { color: C.examRed }, line: { color: C.examRed }
        });
        s.addText(trap, {
          x: 0.7, y, w: 9.0, h: boxH,
          fontSize: 12.5, color: C.textDark,
          valign: "middle", fontFace: "Calibri", margin: 6
        });
      });

      addTeacherTip(s, pres, slide.teacher_tip);

    // ════════════════════════════════════════════════════════════════════════
    // EXAM TIPS SLIDE
    // ════════════════════════════════════════════════════════════════════════
    } else if (slide.type === "exam_tips_slide") {
      s.background = { color: C.offWhite };

      addHeader(s, pres, "⭐  " + (slide.heading || "High-Yield Exam Facts"), "1A5276");

      const tips = slide.bullets || [];
      const tipH = hasTip ? 0.65 : 0;
      const boxH = Math.min(0.75, (3.85 - tipH) / Math.max(tips.length, 1));

      tips.slice(0, 6).forEach((tip, i) => {
        const y = 1.05 + i * (boxH + 0.08);
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.25, y, w: 9.5, h: boxH,
          fill: { color: "EBF5FB" },
          line: { color: C.iceBlue, width: 0.75 },
          shadow: shadow()
        });
        s.addShape(pres.shapes.OVAL, {
          x: 0.32, y: y + boxH / 2 - 0.18, w: 0.36, h: 0.36,
          fill: { color: C.navyMid }, line: { color: C.navyMid }
        });
        s.addText(String(i + 1), {
          x: 0.32, y: y + boxH / 2 - 0.18, w: 0.36, h: 0.36,
          fontSize: 11, color: C.white, bold: true,
          align: "center", valign: "middle", margin: 0
        });
        s.addText(tip, {
          x: 0.82, y, w: 8.8, h: boxH,
          fontSize: 13, color: C.textDark,
          valign: "middle", fontFace: "Calibri", margin: 6
        });
      });

      if (slide.exam_tag) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.12, y: 4.95 - tipH, w: 9.88, h: 0.38,
          fill: { color: C.navyDark }, line: { color: C.navyDark }
        });
        s.addText("📋  " + slide.exam_tag, {
          x: 0.25, y: 4.95 - tipH, w: 9.5, h: 0.38,
          fontSize: 11, color: C.accent, bold: true,
          valign: "middle", margin: 0
        });
      }

      addTeacherTip(s, pres, slide.teacher_tip);

    // ════════════════════════════════════════════════════════════════════════
    // REVISION SLIDE
    // ════════════════════════════════════════════════════════════════════════
    } else if (slide.type === "revision_slide") {
      s.background = { color: C.revisionBg };

      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 0.95,
        fill: { color: C.navyLight }, line: { color: C.navyLight }
      });
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 0.12, h: 5.625,
        fill: { color: C.navyDark }, line: { color: C.navyDark }
      });
      s.addText("🔁  " + (slide.heading || "Quick Revision"), {
        x: 0.25, y: 0, w: 9.5, h: 0.95,
        fontSize: 22, color: C.white, bold: true,
        valign: "middle", fontFace: "Calibri"
      });

      const facts = (slide.bullets || []).slice(0, 5);
      const tipH = hasTip ? 0.65 : 0;
      const rowH = (3.85 - tipH) / Math.max(facts.length, 1);

      facts.forEach((fact, i) => {
        const y = 1.02 + i * (rowH + 0.04);
        const isEven = i % 2 === 0;
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.25, y, w: 9.5, h: rowH,
          fill: { color: isEven ? "D6EAF8" : "EBF5FB" },
          line: { color: C.iceBlue, width: 0.5 }
        });
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.25, y, w: 0.5, h: rowH,
          fill: { color: C.navyMid }, line: { color: C.navyMid }
        });
        s.addText(String(i + 1), {
          x: 0.25, y, w: 0.5, h: rowH,
          fontSize: 13, color: C.white, bold: true,
          align: "center", valign: "middle", margin: 0
        });
        s.addText(fact, {
          x: 0.85, y, w: 8.8, h: rowH,
          fontSize: 13.5, color: C.textDark,
          valign: "middle", fontFace: "Calibri", margin: 6
        });
      });

      addTeacherTip(s, pres, slide.teacher_tip);

    // ════════════════════════════════════════════════════════════════════════
    // LIST SLIDE (for enumerable topics like national parks)
    // ════════════════════════════════════════════════════════════════════════
    } else if (slide.type === "list_slide") {
      s.background = { color: C.offWhite };

      addHeader(s, pres, slide.heading || "List", C.navyMid);

      const items = slide.bullets || slide.items || [];
      const tipH = hasTip ? 0.65 : 0;
      const maxItems = 6;
      const rowH = (3.85 - tipH) / maxItems;

      items.slice(0, maxItems).forEach((item, i) => {
        const y = 1.02 + i * (rowH + 0.04);
        const isEven = i % 2 === 0;
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.25, y, w: 9.5, h: rowH,
          fill: { color: isEven ? C.offWhite : "E8EAF6" },
          line: { color: C.iceBlue, width: 0.5 }
        });
        s.addShape(pres.shapes.OVAL, {
          x: 0.3, y: y + rowH / 2 - 0.18, w: 0.36, h: 0.36,
          fill: { color: C.navyMid }, line: { color: C.navyMid }
        });
        s.addText(String(i + 1), {
          x: 0.3, y: y + rowH / 2 - 0.18, w: 0.36, h: 0.36,
          fontSize: 11, color: C.white, bold: true,
          align: "center", valign: "middle", margin: 0
        });
        s.addText(String(item), {
          x: 0.78, y, w: 8.9, h: rowH,
          fontSize: 13, color: C.textDark,
          valign: "middle", fontFace: "Calibri", margin: 4
        });
      });

      addTeacherTip(s, pres, slide.teacher_tip);

    // ════════════════════════════════════════════════════════════════════════
    // TIMELINE SLIDE
    // ════════════════════════════════════════════════════════════════════════
    } else if (slide.type === "timeline_slide") {
      s.background = { color: C.offWhite };

      addHeader(s, pres, "📅  " + (slide.heading || "Timeline"), C.navyMid);

      const events = slide.bullets || [];
      const tipH = hasTip ? 0.65 : 0;
      const maxEvt = 5;
      const rowH = (3.85 - tipH) / maxEvt;

      // Central line
      s.addShape(pres.shapes.RECTANGLE, {
        x: 1.1, y: 1.05, w: 0.06, h: 3.8 - tipH,
        fill: { color: C.navyMid }, line: { color: C.navyMid }
      });

      events.slice(0, maxEvt).forEach((evt, i) => {
        const y = 1.05 + i * (rowH + 0.04);
        // Circle node on timeline
        s.addShape(pres.shapes.OVAL, {
          x: 0.88, y: y + rowH / 2 - 0.2, w: 0.45, h: 0.45,
          fill: { color: C.accent }, line: { color: C.navyDark, width: 1 }
        });
        s.addShape(pres.shapes.RECTANGLE, {
          x: 1.45, y, w: 8.3, h: rowH,
          fill: { color: i % 2 === 0 ? "EBF5FB" : C.offWhite },
          line: { color: C.iceBlue, width: 0.5 },
          shadow: shadow()
        });
        s.addText(String(evt), {
          x: 1.55, y, w: 8.1, h: rowH,
          fontSize: 13, color: C.textDark,
          valign: "middle", fontFace: "Calibri", margin: 6
        });
      });

      addTeacherTip(s, pres, slide.teacher_tip);

    // ════════════════════════════════════════════════════════════════════════
    // PROFILE SLIDE (persons)
    // ════════════════════════════════════════════════════════════════════════
    } else if (slide.type === "profile_slide") {
      s.background = { color: C.offWhite };

      addHeader(s, pres, slide.heading || "Profile", C.navyMid);

      // Side image if available
      if (globalImgPath) {
        try {
          s.addImage({
            path: globalImgPath,
            x: 6.8, y: 1.05, w: 2.95, h: 3.6,
            sizing: { type: "contain", w: 2.95, h: 3.6 }
          });
          s.addShape(pres.shapes.RECTANGLE, {
            x: 6.8, y: 1.05, w: 2.95, h: 3.6,
            fill: { type: "none" }, line: { color: C.iceBlue, width: 0.75 }
          });
        } catch {}
      }

      addBulletsWithImage(s, pres, slide.bullets, globalImgPath ? globalImgPath : null, hasTip);
      addTeacherTip(s, pres, slide.teacher_tip);

    // ════════════════════════════════════════════════════════════════════════
    // ALL OTHER CONTENT SLIDES
    // (intro_slide, key_facts_slide, function_slide, structure_slide,
    //  location_slide, feature_slide, benefit_slide, causes_slide,
    //  outcome_slide, symbols_slide, scheme content, etc.)
    // ════════════════════════════════════════════════════════════════════════
    } else {
      s.background = { color: C.offWhite };

      addHeader(s, pres, slide.heading || "", C.navyMid);

      // Exam tag strip (for intro_slide)
      if (slide.exam_tag) {
        const tipH = hasTip ? 0.62 : 0;
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.12, y: 4.93 - tipH, w: 9.88, h: 0.38,
          fill: { color: C.navyDark }, line: { color: C.navyDark }
        });
        s.addText("📋  " + slide.exam_tag, {
          x: 0.25, y: 4.93 - tipH, w: 9.5, h: 0.38,
          fontSize: 11, color: C.accent, bold: true, valign: "middle", margin: 0
        });
      }

      addBulletsWithImage(s, pres, slide.bullets, globalImgPath, hasTip);
      addTeacherTip(s, pres, slide.teacher_tip);
    }
  }

  await pres.writeFile({ fileName: outputPath });
  console.log("PPT generated:", outputPath);

  for (const f of tempFiles) {
    try { fs.unlinkSync(f); } catch {}
  }
}

buildPPT().catch((err) => {
  console.error("Build failed:", err);
  process.exit(1);
});
