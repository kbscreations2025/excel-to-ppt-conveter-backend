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

module.exports = { generateCatalogueFromTemplate };
