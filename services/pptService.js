const fs = require('fs');
const pptxgen = require('pptxgenjs');
const config = require('../utils/config');
const { formatDisplayDate, getContrastingTextColor } = require('../utils/textUtils');

const { COLORS, FONTS } = config;

/**
 * Creates a fresh presentation sized to match the reference deck
 * (13.333" x 7.5" widescreen).
 */
function createPresentation() {
  const pres = new pptxgen();
  pres.defineLayout({ name: 'CATALOGUE', width: config.SLIDE_WIDTH_IN, height: config.SLIDE_HEIGHT_IN });
  pres.layout = 'CATALOGUE';
  pres.author = config.COMPANY_FOOTER;
  return pres;
}

/**
 * Title slide styled after the reference: a bold blue-to-orange brand
 * treatment behind the title/subtitle. pptxgenjs has no reliable
 * multi-stop linear gradient fill across versions, so the diagonal
 * blue -> orange gradient is approximated with a solid blue background,
 * a semi-transparent orange diagonal accent triangle, and a dark overlay
 * panel behind the text for contrast - visually close to the source
 * without depending on gradient support that may not render everywhere.
 */
function createTitleSlide(pres, { title, customer, date, colors }) {
  const gradientStart = colors?.gradientStart || COLORS.GRADIENT_START;
  const gradientEnd = colors?.gradientEnd || COLORS.GRADIENT_END;
  const panel = colors?.panel || COLORS.TITLE_PANEL;
  const textColor = getContrastingTextColor(panel);

  const slide = pres.addSlide();
  slide.background = { color: gradientStart };

  slide.addShape('rtTriangle', {
    x: config.SLIDE_WIDTH_IN * 0.45,
    y: 0,
    w: config.SLIDE_WIDTH_IN * 0.55,
    h: config.SLIDE_HEIGHT_IN,
    fill: { color: gradientEnd, transparency: 25 },
    line: { type: 'none' },
    flipH: true,
  });

  slide.addShape('rect', {
    x: 0,
    y: 0,
    w: config.SLIDE_WIDTH_IN * 0.42,
    h: config.SLIDE_HEIGHT_IN,
    fill: { color: panel, transparency: 20 },
    line: { type: 'none' },
  });

  slide.addText(title, {
    x: 0.5,
    y: config.SLIDE_HEIGHT_IN * 0.32,
    w: config.SLIDE_WIDTH_IN * 0.36,
    h: 1.8,
    fontFace: FONTS.TITLE,
    fontSize: 28,
    bold: true,
    color: textColor,
    align: 'left',
    valign: 'top',
  });

  slide.addText(`Customer: ${customer}`, {
    x: 0.65,
    y: config.SLIDE_HEIGHT_IN * 0.68,
    w: config.SLIDE_WIDTH_IN * 0.32,
    h: 0.6,
    fontFace: FONTS.TITLE,
    fontSize: 16,
    color: textColor,
    align: 'left',
  });

  if (date) {
    slide.addText(formatDisplayDate(date), {
      x: 0.65,
      y: config.SLIDE_HEIGHT_IN - 0.55,
      w: 2.5,
      h: 0.35,
      fontFace: FONTS.BODY,
      fontSize: 10,
      color: textColor,
    });
  }

  slide.addText(config.COMPANY_FOOTER, {
    x: config.SLIDE_WIDTH_IN * 0.42 - 3.5,
    y: config.SLIDE_HEIGHT_IN - 0.55,
    w: 3.2,
    h: 0.35,
    fontFace: FONTS.PRICE,
    fontSize: 10,
    italic: true,
    color: textColor,
    align: 'right',
  });

  return slide;
}

/** Adds an item's product photo, or a labeled placeholder box when no image was matched. */
function addImages(slide, item, box) {
  if (item.imagePath && fs.existsSync(item.imagePath)) {
    slide.addImage({
      path: item.imagePath,
      x: box.x,
      y: box.y,
      w: box.w,
      h: box.h,
      sizing: { type: 'contain', w: box.w, h: box.h },
    });
    return;
  }

  slide.addShape('roundRect', {
    x: box.x,
    y: box.y,
    w: box.w,
    h: box.h,
    fill: { color: COLORS.PLACEHOLDER_BG },
    line: { color: COLORS.PLACEHOLDER_BORDER, width: 1, dashType: 'dash' },
    rectRadius: 0.06,
  });
  slide.addText(`Image not provided\n${item.styleNo || ''}`, {
    x: box.x,
    y: box.y,
    w: box.w,
    h: box.h,
    fontFace: FONTS.BODY,
    fontSize: 9,
    color: COLORS.PLACEHOLDER_TEXT,
    align: 'center',
    valign: 'middle',
  });
}

/** Renders one item's info block (item#, metal/ctw, optional quality line, gemstone text, prices). */
function addItemInfo(slide, item, cell) {
  const lines = [`Metal ${item.metal} | CTW ${item.ctw}`.trim()];
  if (item.qualityLine) lines.push(item.qualityLine);
  if (item.gemstoneText) lines.push(`Gemstone Details :- ${item.gemstoneText}`);

  slide.addText(`ITEM:- ${item.styleNo}`, {
    x: cell.x,
    y: cell.textTop,
    w: cell.w,
    h: 0.28,
    fontFace: FONTS.BODY,
    fontSize: 10.5,
    color: COLORS.BODY_TEXT,
    align: 'left',
  });

  slide.addText(lines.join('\n'), {
    x: cell.x,
    y: cell.textTop + 0.3,
    w: cell.w,
    h: 0.85,
    fontFace: FONTS.BODY,
    fontSize: 9,
    color: COLORS.BODY_TEXT,
    align: 'left',
    valign: 'top',
    lineSpacingMultiple: 1.15,
  });

  slide.addText(
    [
      { text: 'SP: $ ', options: { color: COLORS.PRICE_TEXT } },
      { text: `${item.spDisplay}    `, options: { color: COLORS.PRICE_TEXT } },
      { text: `RETAIL:$ ${item.retailDisplay}`, options: { color: COLORS.PRICE_TEXT, breakLine: true } },
    ],
    {
      x: cell.x,
      y: cell.textBottom - 0.34,
      w: cell.w,
      h: 0.34,
      fontFace: FONTS.PRICE,
      fontSize: 10.5,
      italic: true,
      align: 'left',
    }
  );
}

/** Draws the grid divider lines framing the text block under each populated row of a catalogue slide. */
function drawGridLines(slide, rowsUsed) {
  const { GRID_COLS, GRID_LEFT_IN, GRID_RIGHT_IN, GRID_TOP_IN } = config;
  const cellH = (config.GRID_BOTTOM_IN - config.GRID_TOP_IN) / config.GRID_ROWS;

  for (let row = 0; row < rowsUsed; row += 1) {
    const rowTop = GRID_TOP_IN + row * cellH;
    const textTop = rowTop + 1.25;
    const textBottom = rowTop + 2.64;

    slide.addShape('line', {
      x: GRID_LEFT_IN, y: textTop, w: GRID_RIGHT_IN - GRID_LEFT_IN, h: 0,
      line: { color: COLORS.GRID_LINE, width: 0.75 },
    });
    slide.addShape('line', {
      x: GRID_LEFT_IN, y: textBottom, w: GRID_RIGHT_IN - GRID_LEFT_IN, h: 0,
      line: { color: COLORS.GRID_LINE, width: 0.75 },
    });
    for (let col = 1; col < GRID_COLS; col += 1) {
      const colX = GRID_LEFT_IN + col * ((GRID_RIGHT_IN - GRID_LEFT_IN) / GRID_COLS);
      slide.addShape('line', {
        x: colX, y: textTop, w: 0, h: textBottom - textTop,
        line: { color: COLORS.GRID_LINE, width: 0.75 },
      });
    }
  }
}

/** Builds one catalogue grid slide for up to ITEMS_PER_SLIDE items. */
function createGridSlide(pres, items, pageIndex, totalPages) {
  const slide = pres.addSlide();
  slide.background = { color: COLORS.WHITE };

  const cellW = (config.GRID_RIGHT_IN - config.GRID_LEFT_IN) / config.GRID_COLS;
  const cellH = (config.GRID_BOTTOM_IN - config.GRID_TOP_IN) / config.GRID_ROWS;
  const rowsUsed = Math.min(config.GRID_ROWS, Math.ceil(items.length / config.GRID_COLS));

  items.forEach((item, idx) => {
    const col = idx % config.GRID_COLS;
    const row = Math.floor(idx / config.GRID_COLS);
    const cellX = config.GRID_LEFT_IN + col * cellW;
    const cellY = config.GRID_TOP_IN + row * cellH;

    addImages(slide, item, { x: cellX + 0.15, y: cellY + 0.05, w: cellW - 0.3, h: 1.15 });
    addItemInfo(slide, item, {
      x: cellX + 0.1,
      w: cellW - 0.2,
      textTop: cellY + 1.25,
      textBottom: cellY + 2.64,
    });
  });

  drawGridLines(slide, rowsUsed);

  slide.addText(config.DISCLAIMER_TEXT, {
    x: config.GRID_LEFT_IN,
    y: config.GRID_BOTTOM_IN + 0.05,
    w: config.GRID_RIGHT_IN - config.GRID_LEFT_IN,
    h: 0.3,
    fontFace: FONTS.BODY,
    fontSize: 11,
    italic: true,
    color: COLORS.DISCLAIMER_TEXT,
    align: 'center',
  });

  slide.addText(config.COMPANY_FOOTER, {
    x: config.GRID_LEFT_IN,
    y: config.SLIDE_HEIGHT_IN - 0.32,
    w: 3,
    h: 0.28,
    fontFace: FONTS.PRICE,
    fontSize: 9,
    italic: true,
    color: COLORS.BODY_TEXT,
  });

  slide.addText(`Page ${pageIndex + 1} of ${totalPages}`, {
    x: config.GRID_RIGHT_IN - 2,
    y: config.SLIDE_HEIGHT_IN - 0.32,
    w: 2,
    h: 0.28,
    fontFace: FONTS.BODY,
    fontSize: 9,
    color: COLORS.BODY_TEXT,
    align: 'right',
  });

  return slide;
}

/** Creates one catalogue grid slide per chunk of items (chunks are pre-sized to ITEMS_PER_SLIDE by mappingService). */
function createContentSlides(pres, contentSlides) {
  contentSlides.forEach((items, idx) => createGridSlide(pres, items, idx, contentSlides.length));
}

/**
 * Appends a plain-text summary table (Style / Metal / CTW / Gemstone / SP / Retail)
 * across every item, so buyers have a scannable order-reference slide in
 * addition to the visual catalogue grid.
 */
function addTables(pres, allItems) {
  const slide = pres.addSlide();
  slide.addText('Cost Summary', {
    x: 0.5, y: 0.35, w: 6, h: 0.5, fontFace: FONTS.TITLE, fontSize: 20, bold: true, color: COLORS.BODY_TEXT,
  });

  const header = ['Style #', 'Metal', 'CTW', 'Gemstone Details', 'SP ($)', 'Retail ($)'];
  const headerRow = header.map((text) => ({
    text,
    options: { bold: true, color: COLORS.WHITE, fill: { color: COLORS.GRADIENT_START }, fontFace: FONTS.BODY, fontSize: 10 },
  }));

  const bodyRows = allItems.map((item) => [
    item.styleNo || '',
    item.metal || '',
    item.ctw || '',
    item.gemstoneText || '',
    item.spDisplay || '',
    item.retailDisplay || '',
  ].map((text) => ({ text, options: { fontFace: FONTS.BODY, fontSize: 9, color: COLORS.BODY_TEXT } })));

  slide.addTable([headerRow, ...bodyRows], {
    x: 0.5,
    y: 1.0,
    w: config.SLIDE_WIDTH_IN - 1,
    colW: [1.6, 0.9, 0.8, 5.4, 0.9, 1.0],
    border: { type: 'solid', color: COLORS.PLACEHOLDER_BORDER, pt: 0.5 },
    autoPage: true,
  });

  return slide;
}

/** Writes the finished deck to disk and resolves with the output file path. */
async function exportPresentation(pres, outputPath) {
  await pres.writeFile({ fileName: outputPath });
  return outputPath;
}

module.exports = {
  createPresentation,
  createTitleSlide,
  createContentSlides,
  addImages,
  addTables,
  exportPresentation,
};
