const fs = require("fs");
const path = require("path");
const {
  COLORS,
  createPresentation,
  addCoverSlide,
  addSectionSlide,
  addContentSlide,
  addRiskSlide,
  addClosingSlide,
} = require("./template");

const ROOT = path.resolve(__dirname, "..");
const DATA_PATH = path.join(ROOT, "data", "source-deck.json");
const OUTPUT_PATH = process.env.OUTPUT_FILE
  ? path.resolve(process.env.OUTPUT_FILE)
  : path.join(ROOT, "output", "moonshot-template-sample.pptx");
const IMAGE_ROOT = path.join(ROOT, "assets", "source-media");
const SECTION_SLIDES = new Set([2, 10, 14, 17, 19]);
const NO_SECONDARY_TITLE_SLIDES = new Set([12, 18]);
const MAX_SLIDE = Number(process.env.MAX_SLIDE || 0);

const CHART_COLOR_MAP = {
  "MiMo-V2-Pro": "E4C864",
  "Qwen3.6\nPreview": "B6B6B6",
  "MiniMax M2.7": "7699C8",
  "Step 3.5 Flash\nfree": "B9CDE5",
  "Kimi K2.5": "196BA5",
  Others: "F1EADA",
};

function readDeck() {
  return JSON.parse(fs.readFileSync(DATA_PATH, "utf8"));
}

function normalizeText(text) {
  return String(text || "")
    .replace(/\r\n/g, "\n")
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, " ")
    .trim();
}

function sortTextsByTop(texts) {
  return [...texts].sort((a, b) => {
    const topDelta = (a.top || 0) - (b.top || 0);
    if (Math.abs(topDelta) > 0.02) return topDelta;
    return (a.left || 0) - (b.left || 0);
  });
}

function isSourceText(text) {
  return normalizeText(text).startsWith("\u6570\u636e\u6765\u6e90");
}

function isCaptionText(text) {
  return /^[\u56fe\u8868]\uff1a/.test(normalizeText(text));
}

function buildCoverConfig(slide) {
  const texts = sortTextsByTop(slide.texts).map((item) =>
    normalizeText(item.text)
  );
  return {
    title: texts[0] || "",
    org: texts[1] || "",
    date: texts[2] || "",
  };
}

function buildSectionConfig(slide) {
  const texts = sortTextsByTop(slide.texts);
  const numberText = texts.find((item) => /^\d+$/.test(normalizeText(item.text)));
  const titleText = texts.find((item) => item !== numberText);
  return {
    number: normalizeText(
      numberText?.text || String(slide.index).padStart(2, "0")
    ),
    title: normalizeText(titleText?.text || ""),
  };
}

function toBlock(type, raw) {
  return {
    type,
    x: raw.left,
    y: raw.top,
    w: raw.w,
    h: raw.h,
    raw,
  };
}

function horizontalOverlap(a, b) {
  const a1 = a.left;
  const a2 = a.left + a.w;
  const b1 = b.left;
  const b2 = b.left + b.w;
  return Math.max(0, Math.min(a2, b2) - Math.max(a1, b1));
}

function nearestCaption(block, captions, used) {
  let best = null;
  let bestScore = -Infinity;
  for (const caption of captions) {
    const key = `${caption.left}|${caption.top}|${caption.text}`;
    if (used.has(key)) continue;
    if (caption.top > block.y) continue;
    const gap = block.y - caption.top;
    if (gap > 0.9) continue;
    const pseudoCaption = {
      left: caption.left,
      w: block.w,
    };
    const overlap = horizontalOverlap(
      { left: block.x, w: block.w },
      pseudoCaption
    );
    const score = overlap * 8 - gap * 2 - Math.abs(caption.left - block.x);
    if (score > bestScore) {
      best = caption;
      bestScore = score;
    }
  }
  if (best) {
    used.add(`${best.left}|${best.top}|${best.text}`);
  }
  return best;
}

function classifyContentSlide(slide) {
  const texts = sortTextsByTop(slide.texts);
  const noSecondaryTitle = NO_SECONDARY_TITLE_SLIDES.has(slide.index);
  const sourceItem = texts.find((item) => isSourceText(item.text));
  const captionItems = texts
    .filter((item) => isCaptionText(item.text))
    .map((item) => ({
      ...item,
      text: normalizeText(item.text),
    }));

  const topTitleItem = texts.find(
    (item) =>
      (item.top || 0) < 0.7 &&
      !isSourceText(item.text) &&
      !isCaptionText(item.text)
  );
  const pageTitleItem = noSecondaryTitle
    ? null
    : texts.find(
        (item) =>
          (item.top || 0) >= 0.7 &&
          (item.top || 0) < 1.35 &&
          !isSourceText(item.text) &&
          !isCaptionText(item.text)
      );

  const bodyItems = texts.filter((item) => {
    if (item === topTitleItem || item === pageTitleItem || item === sourceItem) {
      return false;
    }
    return !isCaptionText(item.text);
  });

  const rawBlocks = [
    ...(slide.images || []).map((item) => ({
      ...toBlock("image", item),
      path: path.join(IMAGE_ROOT, item.file),
      file: item.file,
    })),
    ...(slide.tables || []).map((item) => ({
      ...toBlock("table", item),
      rows: item.data,
    })),
    ...(slide.charts || []).map((item) => ({
      ...toBlock("chart", item),
      categories: item.categories,
      series: item.series,
      chartColors: (item.series || []).map(
        (series) => CHART_COLOR_MAP[series.name] || COLORS.headerBlue
      ),
    })),
  ].sort((a, b) => a.y - b.y || a.x - b.x);

  const usedCaptions = new Set();
  const blocks = rawBlocks.map((block) => {
    const caption = nearestCaption(block, captionItems, usedCaptions);
    return {
      ...block,
      caption: caption?.text || "",
      captionX: block.x,
      captionY: caption?.top,
      captionW: block.w,
    };
  });

  const firstVisualTop = Math.min(
    ...blocks.map((item) => item.y),
    ...captionItems.map((item) => item.top || 99),
    3.45
  );
  const introHeight = Math.max(0.5, Math.min(2.2, firstVisualTop - 1.55));
  const introText = bodyItems
    .map((item) => normalizeText(item.text))
    .filter(Boolean)
    .join(noSecondaryTitle ? "\n" : "\n\n");
  const backgroundVariant =
    blocks.length >= 2 || blocks.some((item) => item.x >= 6)
      ? "contentWide"
      : "content";

  return {
    topTitle: normalizeText(topTitleItem?.text || ""),
    pageTitle: normalizeText(pageTitleItem?.text || ""),
    introText,
    introHeight,
    firstVisualTop,
    blocks,
    source: normalizeText(sourceItem?.text || ""),
    backgroundVariant,
  };
}

function buildRiskRuns(rawText) {
  const text = normalizeText(rawText).replace(/^\u98ce\u9669\u63d0\u793a\s*/, "");
  const sections = text.split(/\n{2,}/).map((item) => item.trim()).filter(Boolean);
  const runs = [];

  for (const section of sections) {
    if (/^\uff08[\u4e00-\u5341]+\uff09/.test(section)) {
      const lines = section.split("\n").filter(Boolean);
      const heading = lines[0];
      const body = lines.slice(1).join("\n").trim();
      runs.push({
        text: `${heading}\n`,
        options: { bold: true, fontSize: 14.5, color: COLORS.darkText },
      });
      if (body) {
        runs.push({
          text: `${body}\n\n`,
          options: { fontSize: 13.4, color: COLORS.darkText },
        });
      }
    } else {
      runs.push({
        text: `${section}\n\n`,
        options: { fontSize: 13.4, color: COLORS.darkText },
      });
    }
  }

  return runs;
}

async function buildDeck() {
  const deck = readDeck();
  const pres = createPresentation();

  for (const slide of deck.slides) {
    if (MAX_SLIDE && slide.index > MAX_SLIDE) continue;

    if (slide.index === 1) {
      addCoverSlide(pres, buildCoverConfig(slide));
      continue;
    }

    if (SECTION_SLIDES.has(slide.index)) {
      addSectionSlide(pres, buildSectionConfig(slide));
      continue;
    }

    if (slide.index === 20) {
      const texts = sortTextsByTop(slide.texts);
      addRiskSlide(pres, {
        title: normalizeText(texts[0]?.text || "\u98ce\u9669\u63d0\u793a"),
        bodyRuns: buildRiskRuns(texts[1]?.text || ""),
        backgroundVariant: "content",
      });
      continue;
    }

    if (slide.index === 21) {
      addClosingSlide(pres, {
        text: normalizeText(slide.texts[0]?.text || "Thanks"),
        backgroundVariant: "content",
      });
      continue;
    }

    addContentSlide(pres, classifyContentSlide(slide));
  }

  fs.mkdirSync(path.dirname(OUTPUT_PATH), { recursive: true });
  await pres.writeFile({ fileName: OUTPUT_PATH });
  console.log(`Built sample deck: ${OUTPUT_PATH}`);
}

buildDeck().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
