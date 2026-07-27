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
 * consumes. `qualityLine` (rendered directly below the Metal/CTW line) is
 * resolved with this priority, and is omitted entirely rather than
 * fabricated if neither source has it:
 *   1. An explicit "Diamond Quality" column in the workbook, if present.
 *   2. The `quality_master` MongoDB lookup by (customer, Qlty code) -
 *      see qualityService.resolveQualityLines and
 *      backend/db/create-quality-master.mongosh.js.
 */
function buildSlideItem(style, resolvedImages, qualityMap) {
  const dbQualityLine = style.qualityCode ? qualityMap.get(String(style.qualityCode).trim()) : null;
  return {
    styleNo: style.styleNo,
    metal: style.metal || '',
    ctw: style.ctw !== null && style.ctw !== undefined ? String(style.ctw) : '',
    qualityLine: style.diamondQuality ? String(style.diamondQuality) : (dbQualityLine || null),
    gemstoneText: joinStoneDescriptions(style.stoneDescriptions),
    spDisplay: formatCurrency(style.spPrice),
    retailDisplay: formatCurrency(style.retailPrice),
    imagePath: resolvedImages.get(style.styleNo) || null,
  };
}

/**
 * Builds the full slide plan: a title slide description plus one array of
 * up to `itemsPerSlide` items per catalogue grid slide, in the same order
 * the styles appeared in the workbook. `resolvedImages` is a
 * Map<styleNo, localFilePath> built by imageService.resolveStyleImages
 * (uploaded override, else the photo embedded in the workbook itself, else
 * absent -> placeholder). `qualityMap` is a Map<kbsQltyCode,
 * internationalQuality> built by qualityService.resolveQualityLines.
 * `itemsPerSlide` defaults to the reference deck's fixed 4x2 grid size; a
 * caller requesting a custom items-per-row layout passes a different value
 * here so pagination matches (see templatePptService.generateCatalogueWithCustomGrid).
 */
function mapExcelToSlides(analysis, {
  title, customer, date, resolvedImages = new Map(), qualityMap = new Map(), itemsPerSlide = config.ITEMS_PER_SLIDE,
} = {}) {
  const items = analysis.styles.map((style) => buildSlideItem(style, resolvedImages, qualityMap));
  const contentSlides = chunk(items, itemsPerSlide);

  return {
    titleSlide: {
      title: title || 'Color Selections',
      customer: customer || analysis.buyer || '',
      date: date || analysis.date || null,
    },
    contentSlides,
    itemCount: items.length,
  };
}

module.exports = { mapExcelToSlides, chunk };
