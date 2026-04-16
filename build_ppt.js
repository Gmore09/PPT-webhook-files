const pptxgen = require("pptxgenjs");
const fs = require("fs");
const https = require("https");
const http = require("http");
const os = require("os");
const path = require("path");

// Read arguments
const jsonPath = process.argv[2];
const outputPath = process.argv[3];

if (!jsonPath || !outputPath) {
  console.error("Usage: node build_ppt.js <json_path> <output_path>");
  process.exit(1);
}

// Load slide data
const data = JSON.parse(fs.readFileSync(jsonPath, "utf8"));

// Color palette — professional navy theme for exam content
const COLORS = {
  navyDark:    "1E2761",
  navyMid:     "2E3D8F",
  iceBlue:     "CADCFC",
  white:       "FFFFFF",
  lightGray:   "F4F6FB",
  textDark:    "1A1A2E",
  textMid:     "3D4A6B",
  accent:      "F5A623",
  accentGreen: "27AE60",
  accentRed:   "E74C3C",
};

const makeShadow = () => ({
  type: "outer", blur: 6, offset: 3,
  angle: 135, color: "000000", opacity: 0.12
});

// ── IMAGE DOWNLOAD HELPER ─────────────────────────────────────────────────────
function downloadImage(url) {
  return new Promise((resolve) => {
    try {
      const ext = url.includes(".png") ? ".png" : url.includes(".webp") ? ".webp" : ".jpg";
      const tmpFile = path.join(os.tmpdir(), `slide_img_${Date.now()}${ext}`);
      const client = url.startsWith("https") ? https : http;

      const req = client.get(url, {
        timeout: 15000,
        headers: { "User-Agent": "Mozilla/5.0 PPT-Builder/1.0" }
      }, (res) => {
        if (res.statusCode === 301 || res.statusCode === 302) {
          fs.unlink(tmpFile, () => {});
          downloadImage(res.headers.location).then(resolve);
          return;
        }
        if (res.statusCode !== 200) {
          fs.unlink(tmpFile, () => {});
          resolve(null);
          return;
        }
        const file = fs.createWriteStream(tmpFile);
        res.pipe(file);
        file.on("finish", () => {
          file.close();
          resolve(tmpFile);
        });
        file.on("error", () => {
          fs.unlink(tmpFile, () => {});
          resolve(null);
        });
      });

      req.on("error", () => {
        fs.unlink(tmpFile, () => {});
        resolve(null);
      });

      req.on("timeout", () => {
        req.destroy();
        fs.unlink(tmpFile, () => {});
        resolve(null);
      });
    } catch (e) {
      resolve(null);
    }
  });
}

// ── MAIN BUILD ────────────────────────────────────────────────────────────────
async function buildPPT() {
  let pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title = data.ppt_title || "Presentation";
  pres.author = "EduBot Automation";

  const slides = data.slides || [];
  const tempFiles = [];

  // ── PRE-FETCH: Global background image from title_slide image_url ──────────
  let globalBgImgPath = null;
  const titleSlide = slides.find(s => s.type === "title_slide");
  const rawImageUrl = titleSlide?.image_url || data.image_url || null;

  // pptxgenjs cannot render SVG — convert to PNG via Wikimedia FilePath API
  let globalImageUrl = null;
  if (rawImageUrl) {
    if (rawImageUrl.includes(".svg")) {
      const filename = rawImageUrl.split("/").pop().split("?")[0];
      globalImageUrl = `https://commons.wikimedia.org/wiki/Special:FilePath/${encodeURIComponent(filename)}?width=800`;
      console.log("SVG detected — fetching PNG via Wikimedia:", globalImageUrl);
    } else {
      globalImageUrl = rawImageUrl;
    }
  }

  if (globalImageUrl) {
    console.log("Downloading global background image:", globalImageUrl);
    try {
      globalBgImgPath = await downloadImage(globalImageUrl);
      if (globalBgImgPath) {
        tempFiles.push(globalBgImgPath);
        console.log("Global background image ready:", globalBgImgPath);
      } else {
        console.warn("Download failed — content slides will use solid color background.");
      }
    } catch (e) {
      console.warn("Global background image error:", e.message);
    }
  }

  for (const slide of slides) {
    let s = pres.addSlide();

    // ── TITLE SLIDE ──────────────────────────────────────────────────────────
    if (slide.type === "title_slide") {
      s.background = { color: COLORS.navyDark };

      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 0.08,
        fill: { color: COLORS.accent }, line: { color: COLORS.accent }
      });
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 5.545, w: 10, h: 0.08,
        fill: { color: COLORS.accent }, line: { color: COLORS.accent }
      });

      if (slide.category || data.category) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: 3.5, y: 1.2, w: 3, h: 0.4,
          fill: { color: COLORS.navyMid }, line: { color: COLORS.iceBlue, width: 1 }
        });
        s.addText((slide.category || data.category).toUpperCase(), {
          x: 3.5, y: 1.2, w: 3, h: 0.4,
          fontSize: 11, color: COLORS.iceBlue,
          bold: true, align: "center", valign: "middle", margin: 0
        });
      }

      s.addText(slide.heading || data.ppt_title || "Presentation", {
        x: 0.5, y: 1.8, w: 9, h: 1.6,
        fontSize: 40, color: COLORS.white,
        bold: true, align: "center", valign: "middle",
        fontFace: "Calibri"
      });

      if (slide.subheading) {
        s.addText(slide.subheading, {
          x: 0.5, y: 3.4, w: 9, h: 0.6,
          fontSize: 18, color: COLORS.iceBlue,
          align: "center", valign: "middle", fontFace: "Calibri"
        });
      }

      if (slide.key_fact) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: 1.5, y: 4.2, w: 7, h: 0.55,
          fill: { color: COLORS.accent }, line: { color: COLORS.accent }
        });
        s.addText(slide.key_fact, {
          x: 1.5, y: 4.2, w: 7, h: 0.55,
          fontSize: 13, color: COLORS.navyDark,
          bold: true, align: "center", valign: "middle", margin: 0
        });
      }

    // ── CONTENT SLIDE ────────────────────────────────────────────────────────
    } else if (slide.type === "category_summary" || slide.type === "content_slide") {
      s.background = { color: COLORS.lightGray };

      // ── GLOBAL BACKGROUND IMAGE — right half wallpaper ────────────────────
      if (globalBgImgPath) {
        try {
          s.addImage({
            path: globalBgImgPath,
            x: 4.5, y: 0.9, w: 5.5, h: 4.73,
            sizing: { type: "cover", w: 5.5, h: 4.73 }
          });
          // Overlay to fade image — lightGray at 40% simulates transparency
          s.addShape(pres.shapes.RECTANGLE, {
            x: 4.5, y: 0.9, w: 5.5, h: 4.73,
            fill: { color: COLORS.lightGray, transparency: 40 },
            line: { color: COLORS.lightGray, transparency: 40 }
          });
        } catch (imgErr) {
          console.warn(`BG image failed on slide ${slide.slide_number}:`, imgErr.message);
        }
      }

      // Left accent bar — drawn OVER image
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 0.12, h: 5.625,
        fill: { color: COLORS.navyDark }, line: { color: COLORS.navyDark }
      });

      // Header background — drawn OVER image
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0.12, y: 0, w: 9.88, h: 1.0,
        fill: { color: COLORS.navyMid }, line: { color: COLORS.navyMid }
      });

      // Slide heading
      s.addText(slide.heading || "", {
        x: 0.35, y: 0, w: 8.8, h: 1.0,
        fontSize: 24, color: COLORS.white,
        bold: true, valign: "middle", fontFace: "Calibri", margin: 0
      });

      // Category tag
      if (slide.category) {
        s.addText(slide.category.toUpperCase(), {
          x: 7.5, y: 0.1, w: 2.3, h: 0.35,
          fontSize: 10, color: COLORS.accent,
          bold: true, align: "right", valign: "middle"
        });
      }

      // Bullet points
      if (slide.bullets && slide.bullets.length > 0) {
        const bulletItems = slide.bullets.map((b, i) => ({
          text: b,
          options: {
            bullet: true,
            breakLine: i < slide.bullets.length - 1,
            fontSize: 15,
            color: COLORS.textDark,
            paraSpaceAfter: 8
          }
        }));

        s.addText(bulletItems, {
          x: 0.4, y: 1.15, w: 9.2, h: 3.75,
          valign: "top", fontFace: "Calibri"
        });
      }

      // Exam tag strip at bottom
      if (slide.exam_tag) {
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.12, y: 5.1, w: 9.88, h: 0.42,
          fill: { color: COLORS.navyDark }, line: { color: COLORS.navyDark }
        });
        s.addText("⭐ " + slide.exam_tag, {
          x: 0.3, y: 5.1, w: 9.5, h: 0.42,
          fontSize: 11, color: COLORS.accent,
          bold: true, valign: "middle", margin: 0
        });
      }

    // ── CLOSING SLIDE ────────────────────────────────────────────────────────
    } else if (slide.type === "closing_slide" || slide.type === "summary_slide") {
      s.background = { color: COLORS.navyDark };

      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 0.08,
        fill: { color: COLORS.accent }, line: { color: COLORS.accent }
      });

      s.addText(slide.heading || "Key Takeaways", {
        x: 0.5, y: 0.3, w: 9, h: 0.8,
        fontSize: 28, color: COLORS.white,
        bold: true, align: "center", fontFace: "Calibri"
      });

      if (slide.bullets && slide.bullets.length > 0) {
        const cardColors = [
          COLORS.navyMid, "1A5276", "1B4F72", "154360", "0E3460"
        ];
        const maxCards = Math.min(slide.bullets.length, 5);
        const cardW = 8.5 / maxCards;
        const startX = (10 - 8.5) / 2;

        slide.bullets.slice(0, maxCards).forEach((fact, i) => {
          const cx = startX + i * (cardW + 0.1);
          s.addShape(pres.shapes.RECTANGLE, {
            x: cx, y: 1.3, w: cardW - 0.05, h: 3.6,
            fill: { color: cardColors[i % cardColors.length] },
            line: { color: COLORS.iceBlue, width: 0.5 },
            shadow: makeShadow()
          });

          s.addShape(pres.shapes.OVAL, {
            x: cx + (cardW - 0.05) / 2 - 0.22, y: 1.35, w: 0.44, h: 0.44,
            fill: { color: COLORS.accent }, line: { color: COLORS.accent }
          });
          s.addText(String(i + 1), {
            x: cx + (cardW - 0.05) / 2 - 0.22, y: 1.35, w: 0.44, h: 0.44,
            fontSize: 12, color: COLORS.navyDark,
            bold: true, align: "center", valign: "middle", margin: 0
          });

          s.addText(fact, {
            x: cx + 0.08, y: 1.9, w: cardW - 0.22, h: 2.8,
            fontSize: 11, color: COLORS.white,
            align: "center", valign: "top",
            fontFace: "Calibri", margin: 0
          });
        });
      }

      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 5.25, w: 10, h: 0.375,
        fill: { color: COLORS.accent }, line: { color: COLORS.accent }
      });
      s.addText("Prepared for Banking & Competitive Exam Students", {
        x: 0, y: 5.25, w: 10, h: 0.375,
        fontSize: 11, color: COLORS.navyDark,
        bold: true, align: "center", valign: "middle", margin: 0
      });

    // ── FALLBACK ─────────────────────────────────────────────────────────────
    } else {
      s.background = { color: COLORS.lightGray };

      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 0.9,
        fill: { color: COLORS.navyMid }, line: { color: COLORS.navyMid }
      });

      s.addText(slide.heading || "", {
        x: 0.4, y: 0, w: 9.2, h: 0.9,
        fontSize: 22, color: COLORS.white,
        bold: true, valign: "middle", fontFace: "Calibri", margin: 0
      });

      if (slide.bullets && slide.bullets.length > 0) {
        const bulletItems = slide.bullets.map((b, i) => ({
          text: b,
          options: {
            bullet: true,
            breakLine: i < slide.bullets.length - 1,
            fontSize: 15,
            color: COLORS.textDark,
            paraSpaceAfter: 8
          }
        }));
        s.addText(bulletItems, {
          x: 0.4, y: 1.05, w: 9.2, h: 4.2,
          valign: "top", fontFace: "Calibri"
        });
      }
    }
  }

  await pres.writeFile({ fileName: outputPath });
  console.log("PPT generated:", outputPath);

  // Cleanup temp image files
  for (const f of tempFiles) {
    try { fs.unlinkSync(f); } catch (e) { /* ignore */ }
  }
}

buildPPT().catch((err) => {
  console.error("Build failed:", err);
  process.exit(1);
});
