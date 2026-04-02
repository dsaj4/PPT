const path = require("path");
const pptxgen = require("pptxgenjs");
const {
  warnIfSlideHasOverlaps,
  warnIfSlideElementsOutOfBounds,
} = require("../pptxgenjs_helpers/layout");

const PPTX_ENUMS = new pptxgen();

const FONTS = {
  zh: "Microsoft YaHei",
  en: "Arial",
};

const COLORS = {
  primary: "004589",
  sectionRed: "C00000",
  headerBlue: "0071C1",
  darkText: "414141",
  mutedText: "5A5A5A",
  lightText: "666666",
  border: "D9E2F1",
  softBlue: "EAF3FB",
  softBlueAlt: "F7FBFF",
  lightGrayBar: "F2F2F2",
  lightGrayBox: "F5F5F5",
  tableAlt: "F5F9FD",
  white: "FFFFFF",
};

const SLIDE_SIZE = {
  w: 13.333,
  h: 7.5,
};

const BACKGROUNDS = {
  cover: path.join(__dirname, "..", "assets", "source-media", "image1.jpeg"),
  content: path.join(__dirname, "..", "assets", "source-media", "image2.jpeg"),
  contentWide: path.join(
    __dirname,
    "..",
    "assets",
    "source-media",
    "image3.jpeg"
  ),
  section: path.join(__dirname, "..", "assets", "source-media", "image4.jpeg"),
};

function sanitizeXmlText(value) {
  return String(value ?? "").replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, " ");
}

function createPresentation() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "OpenAI Codex";
  pres.company = "GF Securities";
  pres.subject = "Moonshot reusable PPT template";
  pres.title = "Moonshot template sample";
  pres.lang = "zh-CN";
  pres.theme = {
    headFontFace: FONTS.zh,
    bodyFontFace: FONTS.zh,
    lang: "zh-CN",
  };
  return pres;
}

function baseTextStyle(overrides = {}) {
  return {
    margin: 0,
    fontFace: FONTS.zh,
    color: COLORS.darkText,
    valign: "top",
    breakLine: false,
    ...overrides,
  };
}

function addText(slide, text, options) {
  slide.addText(sanitizeXmlText(text), baseTextStyle(options));
}

function addRichText(slide, runs, options) {
  const safeRuns = runs.map((run) => ({
    ...run,
    text: sanitizeXmlText(run.text),
  }));
  slide.addText(safeRuns, baseTextStyle(options));
}

function applyBackground(slide, variant = "content") {
  slide.background = {
    path: BACKGROUNDS[variant] || BACKGROUNDS.content,
  };
}

function addCaptionBar(slide, caption, block) {
  if (!caption) return;
  const x = block.captionX ?? block.x;
  const y = block.captionY ?? Math.max(2.8, block.y - 0.34);
  const w = block.captionW ?? block.w;

  slide.addShape(PPTX_ENUMS.ShapeType.rect, {
    x,
    y,
    w,
    h: 0.3,
    fill: { color: COLORS.lightGrayBar },
    line: { color: COLORS.lightGrayBar, transparency: 100, pt: 0 },
  });

  addText(slide, caption, {
    x,
    y: y + 0.03,
    w,
    h: 0.24,
    fontSize: 10.5,
    bold: true,
    color: COLORS.darkText,
    align: "center",
    valign: "middle",
  });
}

function addImageBlock(slide, block) {
  addCaptionBar(slide, block.caption, block);
  slide.addImage({
    path: block.path,
    x: block.x,
    y: block.y,
    w: block.w,
    h: block.h,
  });
}

function roundToHundredth(value) {
  return Math.round(value * 100) / 100;
}

function getCellLength(value) {
  return sanitizeXmlText(String(value ?? "")).replace(/\s+/g, "").length;
}

function getTableMetrics(rows) {
  const rowCount = rows.length || 1;
  const colCount = rows[0]?.length || 1;
  const bodyRows = rows.slice(1);
  const bodyCellCount = Math.max(1, bodyRows.length * colCount);
  let totalBodyChars = 0;
  let maxBodyChars = 0;

  const columnWeights = Array.from({ length: colCount }, (_, colIndex) => {
    const headerText = rows[0]?.[colIndex] ?? "";
    const headerLen = getCellLength(headerText);
    const bodyLengths = bodyRows.map((row) => getCellLength(row[colIndex]));
    const bodyAvg =
      bodyLengths.length > 0
        ? bodyLengths.reduce((sum, len) => sum + len, 0) / bodyLengths.length
        : headerLen;
    const bodyMax = bodyLengths.length > 0 ? Math.max(...bodyLengths) : headerLen;

    totalBodyChars += bodyLengths.reduce((sum, len) => sum + len, 0);
    maxBodyChars = Math.max(maxBodyChars, bodyMax);

    return Math.max(4, headerLen * 1.15, bodyAvg * 0.8, bodyMax * 0.38);
  });

  return {
    rowCount,
    colCount,
    avgBodyChars: totalBodyChars / bodyCellCount,
    maxBodyChars,
    columnWeights,
  };
}

function fitWidthsToTotal(weights, totalWidth, minWidth) {
  const safeWeights = weights.map((weight) => Math.max(1, weight));
  const totalWeight = safeWeights.reduce((sum, weight) => sum + weight, 0) || 1;
  const widths = safeWeights.map((weight) =>
    roundToHundredth(Math.max(minWidth, (weight / totalWeight) * totalWidth))
  );
  const usedWidth = widths.reduce((sum, width) => sum + width, 0);
  const diff = roundToHundredth(totalWidth - usedWidth);
  widths[widths.length - 1] = roundToHundredth(widths[widths.length - 1] + diff);
  return widths;
}

function normalizeTableRows(rows, fontSize) {
  return rows.map((row, rowIndex) =>
    row.map((cell) => ({
      text: sanitizeXmlText(String(cell ?? "")),
      options:
        rowIndex === 0
          ? {
              bold: true,
              color: COLORS.white,
              fill: { color: COLORS.headerBlue },
              align: "center",
              valign: "middle",
              margin: 0.03,
              fontSize,
              fontFace: FONTS.zh,
            }
          : {
              color: COLORS.darkText,
              fill: {
                color: rowIndex % 2 === 1 ? COLORS.white : COLORS.tableAlt,
              },
              align: "center",
              valign: "middle",
              margin: 0.03,
              fontSize,
              fontFace: FONTS.zh,
            },
    }))
  );
}

function resolveTableBlock(block, context = {}) {
  if (block._resolved) return block;

  const rows = block.rows || [];
  const metrics = getTableMetrics(rows);
  const defaultFontSize =
    metrics.rowCount > 14
      ? 7.2
      : metrics.rowCount > 10 || metrics.colCount > 5
        ? 8
        : 9.2;
  const isDense =
    metrics.colCount >= 5 &&
    (metrics.rowCount >= 8 ||
      metrics.maxBodyChars >= 24 ||
      metrics.avgBodyChars >= 7);
  const isVeryDense =
    metrics.colCount >= 6 &&
    (metrics.rowCount >= 10 ||
      metrics.maxBodyChars >= 28 ||
      metrics.avgBodyChars >= 9);

  if (!isDense) {
    return {
      ...block,
      fontSize: defaultFontSize,
      cellMargin: 0.03,
      colW: null,
      _dense: false,
      _resolved: true,
    };
  }

  const shouldExpand = Boolean(context.standalone);
  const targetWidth = roundToHundredth(
    shouldExpand
      ? Math.min(
          isVeryDense ? 9.75 : 9.35,
          Math.max(block.w + (isVeryDense ? 1.1 : 0.75), metrics.colCount >= 7 ? 9.1 : 7.95)
        )
      : block.w
  );
  const finalWidth = shouldExpand ? targetWidth : block.w;
  const x = shouldExpand
    ? roundToHundredth((SLIDE_SIZE.w - targetWidth) / 2)
    : block.x;
  const weightedCols = metrics.columnWeights.map((weight, index) =>
    index === metrics.colCount - 1
      ? weight * (shouldExpand && isVeryDense ? 1.45 : 1.2)
      : index === metrics.colCount - 2
        ? weight * (shouldExpand && isVeryDense ? 1.32 : 1.15)
        : weight
  );

  return {
    ...block,
    x,
    y: shouldExpand
      ? roundToHundredth(Math.max(3.52, block.y - (isVeryDense ? 0.06 : 0.04)))
      : block.y,
    w: finalWidth,
    captionX: x,
    captionW: finalWidth,
    fontSize: isVeryDense ? (shouldExpand ? 6.1 : 7) : shouldExpand ? 7.2 : 7.6,
    cellMargin: isVeryDense ? (shouldExpand ? 0.01 : 0.015) : 0.02,
    colW: fitWidthsToTotal(
      weightedCols,
      finalWidth,
      shouldExpand ? (metrics.colCount >= 7 ? 0.85 : 0.75) : 0.55
    ),
    _dense: true,
    _resolved: true,
  };
}

function addTableBlock(slide, block) {
  const resolvedBlock = block._resolved
    ? block
    : resolveTableBlock(block, { standalone: false });
  const rows = resolvedBlock.rows || [];
  const fontSize = resolvedBlock.fontSize;

  addCaptionBar(slide, resolvedBlock.caption, {
    ...resolvedBlock,
    captionX: resolvedBlock.captionX ?? resolvedBlock.x,
    captionY:
      resolvedBlock.captionY ?? Math.max(2.8, resolvedBlock.y - 0.34),
    captionW: resolvedBlock.captionW ?? resolvedBlock.w,
  });

  slide.addTable(normalizeTableRows(rows, fontSize), {
    x: resolvedBlock.x,
    y: resolvedBlock.y,
    h: resolvedBlock.h,
    colW: resolvedBlock.colW,
    border: { type: "solid", color: COLORS.border, pt: 0.6 },
    fontFace: FONTS.zh,
    fontSize,
    color: COLORS.darkText,
    fill: { color: COLORS.white },
    margin: resolvedBlock.cellMargin,
    valign: "middle",
  });
}

function getContentDensityScore(config, resolvedBlocks) {
  const introLength = (config.introText || "").length;
  const denseTableCount = resolvedBlocks.filter(
    (block) => block.type === "table" && block._dense
  ).length;
  const visualComplexity = Math.max(0, resolvedBlocks.length - 1) * 0.35;
  const titleWeight = config.pageTitle ? 0.45 : 0;
  return introLength / 170 + denseTableCount * 0.9 + visualComplexity + titleWeight;
}

function addChartBlock(slide, block) {
  const labels = (block.categories || []).map((label) => sanitizeXmlText(label));
  const data = (block.series || []).map((series) => ({
    name: sanitizeXmlText(series.name),
    labels,
    values: series.values,
  }));

  addCaptionBar(slide, block.caption, {
    ...block,
    captionX: block.x,
    captionY: block.captionY ?? Math.max(2.8, block.y - 0.34),
    captionW: block.w,
  });

  slide.addChart(PPTX_ENUMS.ChartType.bar, data, {
    x: block.x,
    y: block.y,
    w: block.w,
    h: block.h,
    barDir: "col",
    barGrouping: "stacked",
    catAxisLabelFontFace: FONTS.en,
    catAxisLabelFontSize: 8,
    catAxisLabelRotate: -45,
    valAxisLabelFontFace: FONTS.en,
    valAxisLabelFontSize: 8,
    valAxisNumFmt: '0.0,,,"T"',
    showLegend: true,
    legendPos: "r",
    chartColors: block.chartColors || [],
    showTitle: false,
    showValue: false,
    showCatName: false,
    showSerName: false,
    showPercent: false,
    showBorder: false,
    showAxes: true,
    showGridLines: true,
    valGridLine: { color: COLORS.border, pt: 0.5 },
    catGridLine: { color: COLORS.white, pt: 0 },
  });
}

function applyQa(slide, pres) {
  warnIfSlideHasOverlaps(slide, pres, {
    muteContainment: true,
    ignoreDecorativeShapes: true,
  });
  warnIfSlideElementsOutOfBounds(slide, pres);
}

function addCoverSlide(pres, config) {
  const slide = pres.addSlide();
  applyBackground(slide, "cover");

  addText(slide, config.title, {
    x: 0.7,
    y: 2.35,
    w: 8.9,
    h: 1.7,
    fontSize: 30,
    bold: true,
    color: COLORS.primary,
  });
  addText(slide, config.org, {
    x: 0.7,
    y: 4.49,
    w: 4.5,
    h: 0.35,
    fontSize: 21,
    bold: true,
    color: COLORS.primary,
  });
  addText(slide, config.date, {
    x: 0.7,
    y: 5.54,
    w: 4.2,
    h: 0.3,
    fontSize: 18,
    bold: true,
    color: COLORS.primary,
  });
  return slide;
}

function addSectionSlide(pres, config) {
  const slide = pres.addSlide();
  applyBackground(slide, "section");

  addText(slide, config.number, {
    x: 1.12,
    y: 2.07,
    w: 1.08,
    h: 0.9,
    fontSize: 62,
    bold: true,
    color: COLORS.sectionRed,
    fontFace: FONTS.en,
    align: "center",
    valign: "middle",
  });
  addText(slide, config.title, {
    x: 2.48,
    y: 2.22,
    w: 5.8,
    h: 0.56,
    fontSize: 30,
    bold: true,
    color: COLORS.darkText,
    valign: "middle",
  });

  applyQa(slide, pres);
  return slide;
}

function addContentSlide(pres, config) {
  const slide = pres.addSlide();
  applyBackground(slide, config.backgroundVariant || "content");

  const hasPageTitle = Boolean(config.pageTitle);
  const isStandaloneTablePage =
    (config.blocks || []).length === 1 && config.blocks?.[0]?.type === "table";
  const resolvedBlocks = (config.blocks || []).map((block) =>
    block.type === "table"
      ? resolveTableBlock(block, { standalone: isStandaloneTablePage })
      : block
  );
  const densityScore = getContentDensityScore(config, resolvedBlocks);
  const pageTitleY = 0.94;
  const introY = hasPageTitle ? 1.45 : 0.89;
  const resolvedFirstVisualTop =
    resolvedBlocks.length > 0
      ? Math.min(
          ...resolvedBlocks.map((block) =>
            typeof block.captionY === "number" ? block.captionY : block.y
          ),
          config.firstVisualTop ?? 99
        )
      : config.firstVisualTop;
  const maxIntroHeight =
    typeof resolvedFirstVisualTop === "number"
      ? Math.max(0.42, resolvedFirstVisualTop - introY - 0.12)
      : 2.2;
  const introHeight = Math.max(
    0.42,
    Math.min(config.introHeight || 1.7, maxIntroHeight)
  );
  const pageTitleFontSize =
    densityScore > 3.2 ? 16.2 : densityScore > 2.4 ? 16.8 : 17.5;
  const introFontSize =
    densityScore > 3.4 ? 11 : densityScore > 2.7 ? 11.6 : densityScore > 2 ? 12.2 : 13;

  addText(slide, config.topTitle, {
    x: 0.43,
    y: 0.38,
    w: 11.08,
    h: 0.3,
    fontSize: 24,
    bold: true,
    color: COLORS.primary,
  });

  if (hasPageTitle) {
    addText(slide, config.pageTitle, {
      x: 0.43,
      y: pageTitleY,
      w: 11.64,
      h: 0.28,
      fontSize: pageTitleFontSize,
      bold: true,
      color: COLORS.mutedText,
    });
  }

  if (config.introText) {
    addText(slide, config.introText, {
      x: 0.43,
      y: introY,
      w: 12.78,
      h: introHeight,
      fontSize: introFontSize,
      color: COLORS.darkText,
    });
  }

  for (const block of resolvedBlocks) {
    if (block.type === "image") addImageBlock(slide, block);
    if (block.type === "table") addTableBlock(slide, block);
    if (block.type === "chart") addChartBlock(slide, block);
  }

  if (config.source) {
    addText(slide, config.source, {
      x: 0.52,
      y: 7.12,
      w: 11.2,
      h: 0.16,
      fontSize: 8.5,
      color: COLORS.lightText,
    });
  }

  applyQa(slide, pres);
  return slide;
}

function addRiskSlide(pres, config) {
  const slide = pres.addSlide();
  applyBackground(slide, config.backgroundVariant || "content");

  addText(slide, config.title || "风险提示", {
    x: 0.37,
    y: 0.37,
    w: 8.2,
    h: 0.3,
    fontSize: 24,
    bold: true,
    color: COLORS.primary,
  });

  slide.addShape(PPTX_ENUMS.ShapeType.rect, {
    x: 0.94,
    y: 1.07,
    w: 11.44,
    h: 5.91,
    fill: { color: COLORS.lightGrayBar },
    line: { color: COLORS.lightGrayBar, transparency: 100, pt: 0 },
  });

  addRichText(slide, config.bodyRuns || [], {
    x: 1.66,
    y: 1.17,
    w: 10.01,
    h: 4.9,
    fontSize: 13.2,
    color: COLORS.darkText,
  });

  applyQa(slide, pres);
  return slide;
}

function addClosingSlide(pres, config = {}) {
  const slide = pres.addSlide();
  applyBackground(slide, config.backgroundVariant || "content");

  addText(slide, config.text || "Thanks", {
    x: 4.08,
    y: 2.62,
    w: 5.25,
    h: 0.82,
    fontSize: 50,
    bold: true,
    color: COLORS.sectionRed,
    align: "center",
    fontFace: FONTS.en,
  });

  applyQa(slide, pres);
  return slide;
}

module.exports = {
  COLORS,
  FONTS,
  createPresentation,
  addCoverSlide,
  addSectionSlide,
  addContentSlide,
  addRiskSlide,
  addClosingSlide,
};
