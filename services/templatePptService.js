const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');
const { default: Automizer, ModifyTextHelper, ModifyImageHelper } = require('pptx-automizer');
const config = require('../utils/config');
const { formatDisplayDate } = require('../utils/textUtils');

const { COLORS, FONTS } = config;
const RED = { type: 'srgbClr', value: COLORS.PRICE_TEXT };

/** The 4 shape names belonging to one grid slot, matching the rename applied to templates/catalogue-template.pptx. */
function slotShapeNames(slot) {
  return {
    image: `ItemImage${slot}`,
    name: `ItemName${slot}`,
    specs: `ItemSpecs${slot}`,
    price: `ItemPrice${slot}`,
  };
}

// The reference template sizes this box for its own (hand-abbreviated)
// worst-case content at 10pt - roughly 100 characters across all lines. Our
// text is the fuller, un-abbreviated Excel description (see README's
// "gemstone description text" design note), which can run noticeably
// longer, so the font is scaled down proportionally past that baseline
// rather than letting it overflow into the price box below. This mirrors
// what PowerPoint's own "shrink text on overflow" does, just precomputed
// since nothing here re-opens the file in PowerPoint to trigger it live.
const SPECS_BASE_FONT_PT = 10;
const SPECS_BASELINE_CHARS = 100;
const SPECS_MIN_FONT_PT = 7;
// A quality line (e.g. "HI-I2") is short in characters but still costs a
// full extra line of vertical space, so pure character-count underweights
// it - this adds a flat per-line character-equivalent penalty for its
// presence, calibrated against ~32 chars/line at 10pt in this box.
const QUALITY_LINE_HEIGHT_PENALTY_CHARS = 32;

function computeSpecsFontSize(lines, hasQualityLine) {
  const totalChars = lines.reduce((sum, line) => sum + line.length, 0)
    + (hasQualityLine ? QUALITY_LINE_HEIGHT_PENALTY_CHARS : 0);
  if (totalChars <= SPECS_BASELINE_CHARS) return SPECS_BASE_FONT_PT;
  const scaled = SPECS_BASE_FONT_PT * (SPECS_BASELINE_CHARS / totalChars);
  return Math.max(SPECS_MIN_FONT_PT, Math.round(scaled * 2) / 2);
}

function buildSpecsParagraphs(item) {
  const lines = [`Metal ${item.metal} | CTW ${item.ctw}`.trim()];
  if (item.qualityLine) lines.push(item.qualityLine);
  if (item.gemstoneText) lines.push(`Gemstone Details :- ${item.gemstoneText}`);

  // ModifyTextHelper writes `size` straight into the OOXML `sz` attribute,
  // which is in hundredths of a point (sz="1000" == 10pt) - not points.
  const sizeInCentipoints = computeSpecsFontSize(lines, Boolean(item.qualityLine)) * 100;
  return lines.map((text) => ({ paragraph: {}, textRuns: [{ text, style: { size: sizeInCentipoints } }] }));
}

function buildPriceParagraphs(item) {
  return [
    { paragraph: {}, textRuns: [{ text: `SP: $ ${item.spDisplay}`, style: { color: RED } }] },
    { paragraph: {}, textRuns: [{ text: `RETAIL:$ ${item.retailDisplay}`, style: { color: RED } }] },
  ];
}

/**
 * Builds the Cost Summary table slide as a standalone in-memory pptx (kept
 * as pptxgenjs-from-scratch content, since it has no reference-deck
 * counterpart to clone), returned as a Buffer so it can be merged into the
 * template-based deck without ever touching disk.
 */
async function buildSummarySlideBuffer(allItems) {
  const pres = new pptxgen();
  pres.defineLayout({ name: 'CATALOGUE', width: config.SLIDE_WIDTH_IN, height: config.SLIDE_HEIGHT_IN });
  pres.layout = 'CATALOGUE';

  const slide = pres.addSlide();
  slide.addText('Cost Summary', {
    x: 0.5, y: 0.35, w: 6, h: 0.5, fontFace: FONTS.TITLE, fontSize: 20, bold: true, color: COLORS.BODY_TEXT,
  });

  const headerRow = ['Style #', 'Metal', 'CTW', 'Gemstone Details', 'SP ($)', 'Retail ($)'].map((text) => ({
    text,
    options: { bold: true, color: COLORS.WHITE, fill: { color: COLORS.GRADIENT_START }, fontFace: FONTS.BODY, fontSize: 10 },
  }));

  const bodyRows = allItems.map((item) => [
    item.styleNo || '', item.metal || '', item.ctw || '', item.gemstoneText || '', item.spDisplay || '', item.retailDisplay || '',
  ].map((text) => ({ text, options: { fontFace: FONTS.BODY, fontSize: 9, color: COLORS.BODY_TEXT } })));

  slide.addTable([headerRow, ...bodyRows], {
    x: 0.5,
    y: 1.0,
    w: config.SLIDE_WIDTH_IN - 1,
    colW: [1.6, 0.9, 0.8, 5.4, 0.9, 1.0],
    border: { type: 'solid', color: COLORS.PLACEHOLDER_BORDER, pt: 0.5 },
    autoPage: true,
  });

  const buf = await pres.write({ outputType: 'nodebuffer' });
  return Buffer.isBuffer(buf) ? buf : Buffer.from(buf);
}

/**
 * Generates the catalogue deck using the real reference PPTX
 * (config.TEMPLATE_PATH) as a literal pptx-automizer template: the title
 * slide and every grid slide are direct clones of the template's actual
 * slides, so every position/size/gradient/font/grid-line the reference has
 * is reproduced exactly - only text and picture content are swapped in per
 * style. Any grid slot beyond the item count on a page (a partial last
 * page) has its shapes removed entirely rather than left blank.
 */
async function generateCatalogueFromTemplate(slidePlan, outputPath) {
  const automizer = new Automizer({
    templateDir: path.dirname(config.TEMPLATE_PATH),
    outputDir: path.dirname(outputPath),
    removeExistingSlides: true,
  });

  const templateFile = path.basename(config.TEMPLATE_PATH);
  const pres = automizer.loadRoot(templateFile).load(templateFile, 'template');

  const { title, customer, date } = slidePlan.titleSlide;
  pres.addSlide('template', 1, (slide) => {
    slide.modifyElement('Title 1', [ModifyTextHelper.setText(title)]);
    slide.modifyElement('Subtitle 2', [ModifyTextHelper.setText(`Customer: ${customer}`)]);
    if (date) {
      slide.modifyElement('Date Placeholder 4', [ModifyTextHelper.setText(formatDisplayDate(date))]);
    }
  });

  // Media names must be unique across the ENTIRE deck (pptx-automizer
  // tracks loaded media per-instance, not per-slide), so a running counter
  // is used rather than a per-page slot index.
  let mediaCounter = 0;

  slidePlan.contentSlides.forEach((chunk) => {
    const slotMedia = chunk.map((item) => {
      const sourcePath = item.imagePath && fs.existsSync(item.imagePath)
        ? item.imagePath
        : config.NO_PHOTO_PLACEHOLDER_PATH;
      mediaCounter += 1;
      return {
        name: `catalogue-img-${mediaCounter}${path.extname(sourcePath)}`,
        buffer: fs.readFileSync(sourcePath),
      };
    });

    if (slotMedia.length > 0) {
      pres.loadMediaBuffer(slotMedia.map((m) => m.name), slotMedia.map((m) => m.buffer));
    }

    pres.addSlide('template', 2, (slide) => {
      for (let slot = 1; slot <= config.ITEMS_PER_SLIDE; slot += 1) {
        const item = chunk[slot - 1];
        const shapes = slotShapeNames(slot);

        if (!item) {
          Object.values(shapes).forEach((shapeName) => slide.removeElement(shapeName));
          continue;
        }

        slide.modifyElement(shapes.name, [ModifyTextHelper.setText(`ITEM:- ${item.styleNo}`)]);
        slide.modifyElement(shapes.specs, [ModifyTextHelper.setMultiText(buildSpecsParagraphs(item))]);
        slide.modifyElement(shapes.price, [ModifyTextHelper.setMultiText(buildPriceParagraphs(item))]);
        slide.modifyElement(shapes.image, [ModifyImageHelper.setRelationTarget(slotMedia[slot - 1].name)]);
      }
    });
  });

  const allItems = slidePlan.contentSlides.flat();
  const summaryBuffer = await buildSummarySlideBuffer(allItems);
  pres.load(summaryBuffer, 'summary');
  // Without an explicit layout, the merged slide inherits whichever layout
  // automizer defaults to - which for this template carries a decorative
  // accent graphic. Force the template's actual undecorated "Blank" layout.
  pres.addSlide('summary', 1, (slide) => {
    slide.useSlideLayout('Blank');
  });

  await pres.write(path.basename(outputPath));
  return outputPath;
}

// --- Custom items-per-row layout -------------------------------------------
//
// The reference template's grid slide physically has 4 pre-positioned/sized
// slots cloned exactly (see generateCatalogueFromTemplate above) - a
// different column count can't reuse those fixed slots, so a user-requested
// custom items-per-row layout instead computes a fresh grid from scratch
// (pptxgenjs, merged into the templated deck the same way the Cost Summary
// slide already is above), reusing the same brand colors/fonts/margins for a
// consistent look. The title slide and Cost Summary slide are still exact
// template clones either way; only the grid slides differ.

const REFERENCE_CELL_WIDTH_IN = (config.GRID_RIGHT_IN - config.GRID_LEFT_IN) / config.GRID_COLS;

// Offsets from a row's top (config.GRID_TOP_IN + row * config.GRID_ROW_PITCH_IN)
// to the item-name text top and to the price line's bottom, measured from
// the reference deck's own textbox positions (name boxes start ~1.3in below
// their row's image top; price boxes bottom out ~2.9in below it).
const CELL_IMAGE_HEIGHT_IN = 1.2;
const CELL_TEXT_TOP_OFFSET_IN = 1.3;
const CELL_TEXT_BOTTOM_OFFSET_IN = 2.9;

/** Same character-count scaling as computeSpecsFontSize, but baseline-adjusted for a non-default cell width. */
function computeCustomGridSpecsFontSize(lines, hasQualityLine, cellWidthIn) {
  const totalChars = lines.reduce((sum, line) => sum + line.length, 0)
    + (hasQualityLine ? QUALITY_LINE_HEIGHT_PENALTY_CHARS : 0);
  const effectiveBaseline = SPECS_BASELINE_CHARS * (cellWidthIn / REFERENCE_CELL_WIDTH_IN);
  if (totalChars <= effectiveBaseline) return SPECS_BASE_FONT_PT;
  const scaled = SPECS_BASE_FONT_PT * (effectiveBaseline / totalChars);
  return Math.max(SPECS_MIN_FONT_PT, Math.round(scaled * 2) / 2);
}

/** Product photo, or a labeled placeholder box when no image was matched - same visual language as the template path. */
function addCustomGridImage(slide, item, box) {
  if (item.imagePath && fs.existsSync(item.imagePath)) {
    slide.addImage({
      path: item.imagePath,
      x: box.x, y: box.y, w: box.w, h: box.h,
      sizing: { type: 'contain', w: box.w, h: box.h },
    });
    return;
  }

  slide.addShape('roundRect', {
    x: box.x, y: box.y, w: box.w, h: box.h,
    fill: { color: COLORS.PLACEHOLDER_BG },
    line: { color: COLORS.PLACEHOLDER_BORDER, width: 1, dashType: 'dash' },
    rectRadius: 0.06,
  });
  slide.addText(`Image not provided\n${item.styleNo || ''}`, {
    x: box.x, y: box.y, w: box.w, h: box.h,
    fontFace: FONTS.BODY, fontSize: 9, color: COLORS.PLACEHOLDER_TEXT, align: 'center', valign: 'middle',
  });
}

/** Item name / specs / price text block for one custom-grid cell. */
function addCustomGridItemInfo(slide, item, cell) {
  const lines = [`Metal ${item.metal} | CTW ${item.ctw}`.trim()];
  if (item.qualityLine) lines.push(item.qualityLine);
  if (item.gemstoneText) lines.push(`Gemstone Details :- ${item.gemstoneText}`);
  const specsFontPt = computeCustomGridSpecsFontSize(lines, Boolean(item.qualityLine), cell.w);

  slide.addText(`ITEM:- ${item.styleNo}`, {
    x: cell.x, y: cell.textTop, w: cell.w, h: 0.28,
    fontFace: FONTS.BODY, fontSize: 10.5, color: COLORS.BODY_TEXT, align: 'left',
  });

  slide.addText(lines.join('\n'), {
    x: cell.x, y: cell.textTop + 0.3, w: cell.w, h: 0.85,
    fontFace: FONTS.BODY, fontSize: specsFontPt, color: COLORS.BODY_TEXT,
    align: 'left', valign: 'top', lineSpacingMultiple: 1.15,
  });

  slide.addText(
    [
      { text: `SP: $ ${item.spDisplay}    `, options: { color: COLORS.PRICE_TEXT } },
      { text: `RETAIL:$ ${item.retailDisplay}`, options: { color: COLORS.PRICE_TEXT } },
    ],
    { x: cell.x, y: cell.textBottom - 0.34, w: cell.w, h: 0.34, fontFace: FONTS.PRICE, fontSize: 10.5, italic: true, align: 'left' }
  );
}

/** Grid divider lines framing the text block under each populated row, generalized for an arbitrary column count. */
function drawCustomGridLines(slide, colCount, rowsUsed) {
  for (let row = 0; row < rowsUsed; row += 1) {
    const rowTop = config.GRID_TOP_IN + row * config.GRID_ROW_PITCH_IN;
    const textTop = rowTop + CELL_TEXT_TOP_OFFSET_IN;
    const textBottom = rowTop + CELL_TEXT_BOTTOM_OFFSET_IN;

    slide.addShape('line', {
      x: config.GRID_LEFT_IN, y: textTop, w: config.GRID_RIGHT_IN - config.GRID_LEFT_IN, h: 0,
      line: { color: COLORS.GRID_LINE, width: 0.75 },
    });
    slide.addShape('line', {
      x: config.GRID_LEFT_IN, y: textBottom, w: config.GRID_RIGHT_IN - config.GRID_LEFT_IN, h: 0,
      line: { color: COLORS.GRID_LINE, width: 0.75 },
    });
    for (let col = 1; col < colCount; col += 1) {
      const colX = config.GRID_LEFT_IN + col * ((config.GRID_RIGHT_IN - config.GRID_LEFT_IN) / colCount);
      slide.addShape('line', {
        x: colX, y: textTop, w: 0, h: textBottom - textTop,
        line: { color: COLORS.GRID_LINE, width: 0.75 },
      });
    }
  }
}

/** Footer disclaimer, company name, and page indicator - same text/positioning language as the template path's grid slides. */
function addCustomGridFooter(slide, pageIndex, totalPages) {
  slide.addText(config.DISCLAIMER_TEXT, {
    x: config.GRID_LEFT_IN, y: config.GRID_BOTTOM_IN + 0.05, w: config.GRID_RIGHT_IN - config.GRID_LEFT_IN, h: 0.3,
    fontFace: FONTS.BODY, fontSize: 11, italic: true, color: COLORS.DISCLAIMER_TEXT, align: 'center',
  });
  slide.addText(config.COMPANY_FOOTER, {
    x: config.GRID_LEFT_IN, y: config.SLIDE_HEIGHT_IN - 0.32, w: 3, h: 0.28,
    fontFace: FONTS.PRICE, fontSize: 9, italic: true, color: COLORS.BODY_TEXT,
  });
  slide.addText(`Page ${pageIndex + 1} of ${totalPages}`, {
    x: config.GRID_RIGHT_IN - 2, y: config.SLIDE_HEIGHT_IN - 0.32, w: 2, h: 0.28,
    fontFace: FONTS.BODY, fontSize: 9, color: COLORS.BODY_TEXT, align: 'right',
  });
}

/**
 * Builds one custom-grid catalogue slide (up to `colCount` * GRID_ROWS
 * items) as a standalone in-memory pptx, the same technique
 * buildSummarySlideBuffer already uses to merge from-scratch content into
 * the template-based deck.
 */
async function buildCustomGridSlideBuffer(items, colCount, pageIndex, totalPages) {
  const pres = new pptxgen();
  pres.defineLayout({ name: 'CATALOGUE', width: config.SLIDE_WIDTH_IN, height: config.SLIDE_HEIGHT_IN });
  pres.layout = 'CATALOGUE';

  const slide = pres.addSlide();
  slide.background = { color: COLORS.WHITE };

  const cellW = (config.GRID_RIGHT_IN - config.GRID_LEFT_IN) / colCount;
  const rowsUsed = Math.min(config.GRID_ROWS, Math.ceil(items.length / colCount));

  items.forEach((item, idx) => {
    const col = idx % colCount;
    const row = Math.floor(idx / colCount);
    const cellX = config.GRID_LEFT_IN + col * cellW;
    const cellY = config.GRID_TOP_IN + row * config.GRID_ROW_PITCH_IN;

    addCustomGridImage(slide, item, { x: cellX + 0.15, y: cellY + 0.05, w: cellW - 0.3, h: CELL_IMAGE_HEIGHT_IN });
    addCustomGridItemInfo(slide, item, {
      x: cellX + 0.1, w: cellW - 0.2, textTop: cellY + CELL_TEXT_TOP_OFFSET_IN, textBottom: cellY + CELL_TEXT_BOTTOM_OFFSET_IN,
    });
  });

  drawCustomGridLines(slide, colCount, rowsUsed);
  addCustomGridFooter(slide, pageIndex, totalPages);

  const buf = await pres.write({ outputType: 'nodebuffer' });
  return Buffer.isBuffer(buf) ? buf : Buffer.from(buf);
}

/**
 * Alternate to generateCatalogueFromTemplate for when the user requests a
 * custom number of styles per row instead of the reference deck's fixed 4.
 * The title slide and Cost Summary slide are still exact template clones;
 * only the grid slides are computed (see the block comment above).
 */
async function generateCatalogueWithCustomGrid(slidePlan, outputPath, itemsPerRow) {
  const automizer = new Automizer({
    templateDir: path.dirname(config.TEMPLATE_PATH),
    outputDir: path.dirname(outputPath),
    removeExistingSlides: true,
  });

  const templateFile = path.basename(config.TEMPLATE_PATH);
  const pres = automizer.loadRoot(templateFile).load(templateFile, 'template');

  const { title, customer, date } = slidePlan.titleSlide;
  pres.addSlide('template', 1, (slide) => {
    slide.modifyElement('Title 1', [ModifyTextHelper.setText(title)]);
    slide.modifyElement('Subtitle 2', [ModifyTextHelper.setText(`Customer: ${customer}`)]);
    if (date) {
      slide.modifyElement('Date Placeholder 4', [ModifyTextHelper.setText(formatDisplayDate(date))]);
    }
  });

  const totalPages = slidePlan.contentSlides.length;
  for (let pageIndex = 0; pageIndex < totalPages; pageIndex += 1) {
    const chunkItems = slidePlan.contentSlides[pageIndex];
    const buffer = await buildCustomGridSlideBuffer(chunkItems, itemsPerRow, pageIndex, totalPages);
    const label = `grid-${pageIndex}`;
    pres.load(buffer, label);
    pres.addSlide(label, 1, (slide) => slide.useSlideLayout('Blank'));
  }

  const allItems = slidePlan.contentSlides.flat();
  const summaryBuffer = await buildSummarySlideBuffer(allItems);
  pres.load(summaryBuffer, 'summary');
  pres.addSlide('summary', 1, (slide) => {
    slide.useSlideLayout('Blank');
  });

  await pres.write(path.basename(outputPath));
  return outputPath;
}

module.exports = { generateCatalogueFromTemplate, generateCatalogueWithCustomGrid };
