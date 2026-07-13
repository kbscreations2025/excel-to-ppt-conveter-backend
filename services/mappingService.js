const config = require('../utils/config');
const { joinStoneDescriptions, formatCurrency } = require('../utils/textUtils');

/** Splits a flat array into fixed-size chunks, e.g. chunk([1..10], 8) -> [[1..8],[9,10]]. */
function chunk(array, size) {
  const chunks = [];
  for (let i = 0; i < array.length; i += size) {
    chunks.push(array.slice(i, i + size));
  }
  return chunks;
}

/**
 * Converts one raw Excel style block into the flat shape the PPT layer
 * consumes. Presence of `qualityLine` is intentionally driven only by real
 * data (an optional `diamondQuality` column, if the workbook has one) - we
 * never fabricate a grading that isn't in the source file.
 */
function buildSlideItem(style, resolvedImages) {
  return {
    styleNo: style.styleNo,
    metal: style.metal || '',
    ctw: style.ctw !== null && style.ctw !== undefined ? String(style.ctw) : '',
    qualityLine: style.diamondQuality ? String(style.diamondQuality) : null,
    gemstoneText: joinStoneDescriptions(style.stoneDescriptions),
    spDisplay: formatCurrency(style.spPrice),
    retailDisplay: formatCurrency(style.retailPrice),
    imagePath: resolvedImages.get(style.styleNo) || null,
  };
}

/**
 * Builds the full slide plan: a title slide description plus one array of
 * up to ITEMS_PER_SLIDE items per catalogue grid slide, in the same order
 * the styles appeared in the workbook. `resolvedImages` is a
 * Map<styleNo, localFilePath> built by imageService.resolveStyleImages
 * (uploaded override, else the photo embedded in the workbook itself, else
 * absent -> placeholder). `colors` optionally overrides the title slide's
 * background/accent/panel.
 */
function mapExcelToSlides(analysis, { title, customer, date, resolvedImages = new Map(), colors = null } = {}) {
  const items = analysis.styles.map((style) => buildSlideItem(style, resolvedImages));
  const contentSlides = chunk(items, config.ITEMS_PER_SLIDE);

  return {
    titleSlide: {
      title: title || 'Color Selections',
      customer: customer || analysis.buyer || '',
      date: date || analysis.date || null,
      colors,
    },
    contentSlides,
    itemCount: items.length,
  };
}

module.exports = { mapExcelToSlides, chunk };
