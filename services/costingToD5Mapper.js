/**
 * Business rules for mapping a parsed costing style block onto one row of
 * the D5 buyer-proposal Excel format. Each rule below was reverse-engineered
 * from a real Costing -> D5 file pair (HELZBERG) and verified row-by-row,
 * not guessed - see README's "Excel -> Excel (D5 proposal) converter"
 * section for the worked examples.
 *
 * Deliberately does NOT reuse textUtils.cleanStoneDescription (the PPT
 * converter's text cleaner) - that collapses internal whitespace for a
 * cleaner slide display, but the D5 reference preserves the costing
 * sheet's original spacing verbatim (e.g. a double space before a size
 * survives into the output unchanged), so gemstone text here is only
 * trimmed at the edges, never collapsed internally.
 */

/** Strips a "LOAN BASIS:-" phrase if present; otherwise leaves spacing exactly as the source has it. */
function cleanGemstoneLine(raw) {
  if (!raw) return '';
  return String(raw).replace(/LOAN BASIS\s*:?-?/gi, '').trim();
}

/** Style-number prefix -> product category. Strips a leading "Y" variant prefix first (e.g. YEF-, YRF-). */
function classifyCategory(styleNo) {
  if (!styleNo) return null;
  const stripped = String(styleNo).replace(/^Y/i, '');
  const firstLetter = stripped.charAt(0).toUpperCase();
  if (firstLetter === 'R') return 'RING';
  if (firstLetter === 'P') return 'PENDANT';
  if (firstLetter === 'E') return 'EARRING';
  return null; // unrecognized prefix - left blank rather than guessed
}

/** "10KY"/"14KW" -> "10KT"/"14KT" (strips the color letter); anything else (e.g. "SILVER") passes through unchanged. */
function normalizeMetalType(metalValue) {
  if (!metalValue) return null;
  const trimmed = String(metalValue).trim().toUpperCase();
  const match = trimmed.match(/^(\d+)K[A-Z]?$/);
  return match ? `${match[1]}KT` : trimmed;
}

/** True if a CTW value represents an actual diamond weight rather than "no diamonds" ("-", blank). */
function hasDiamondWeight(ctw) {
  const text = String(ctw ?? '').trim();
  return text !== '' && text !== '-';
}

/**
 * Normalizes a CTW value the way the D5 reference does: a decimal value
 * has insignificant trailing zeros stripped (source "0.040" -> "0.04"),
 * while a fraction ("1/10") is kept as literal text since it isn't a
 * single parseable number.
 */
function normalizeCtwText(ctw) {
  const text = String(ctw ?? '').trim();
  if (!text || text === '-' || text.includes('/')) return text;
  const num = Number(text);
  return Number.isFinite(num) ? String(num) : text;
}

/** "{ctw} CTW FASHION {category}", or just "FASHION {category}" when the style has no diamond accents. */
function buildProductDescription(ctw, category) {
  const categoryLabel = category || 'ITEM';
  if (!hasDiamondWeight(ctw)) return `FASHION ${categoryLabel}`;
  return `${normalizeCtwText(ctw)} CTW FASHION ${categoryLabel}`;
}

/**
 * Builds the TOTAL DIA WT cell value matching the reference file's actual
 * storage: a decimal CTW is a real number (so Excel's "0.000" cell format
 * pads it visually, e.g. 0.04 displays as "0.040"), while a fraction like
 * "1/10" is kept as literal text (verified against the reference - it does
 * NOT convert fractions to their decimal equivalent).
 */
function buildTotalDiaWtValue(ctw) {
  const text = String(ctw ?? '').trim();
  if (!hasDiamondWeight(ctw)) return '-';
  if (text.includes('/')) return text;
  const num = Number(text);
  return Number.isFinite(num) ? num : text;
}

/**
 * Joins gemstone description lines the way the D5 format does: " & "
 * separated, not comma. When the reference file's own transcription
 * happens to de-duplicate a repeated stone-name prefix across lines, it
 * does so inconsistently (verified against two near-identical cases in the
 * same file) - since it isn't a real rule, every line is always shown in
 * full here rather than guessing when to abbreviate.
 */
function buildGemstoneSizeText(stoneDescriptions) {
  return (stoneDescriptions || [])
    .map(cleanGemstoneLine)
    .filter(Boolean)
    .join(' & ');
}

/**
 * Reformats a quality_master string for the D5 cell convention observed in
 * the reference file: "X Single Cut" -> "X \n(SINGLE CUT)" (real newline,
 * parenthesized, upper case). This is purely a display transform layered on
 * top of the same lookup the PPT converter already uses - it does not
 * change quality_master's stored data or the PPT's own rendering of it.
 */
function formatQualityForExcel(rawQuality) {
  if (!rawQuality) return '-';
  const match = String(rawQuality).match(/^(.*?)\s+single cut$/i);
  return match ? `${match[1].trim()} \n(SINGLE CUT)` : rawQuality;
}

/**
 * Maps one parsed costing style onto a D5 row. `qualityMap` is a
 * Map<kbsQltyCode, internationalQuality> from qualityService.resolveQualityLines
 * (the same lookup the PPT converter uses), scoped to the workbook's buyer.
 * `resolvedImages` is a Map<styleNo, localFilePath> from excelImageService
 * (the same embedded-photo extraction the PPT converter uses) - a style with
 * no embedded photo simply gets a blank IMAGE cell, not a placeholder.
 */
function mapCostingStyleToD5Row(style, qualityMap, resolvedImages = new Map()) {
  const category = classifyCategory(style.styleNo);
  const metalType = normalizeMetalType(style.metal);
  const diamondPresent = hasDiamondWeight(style.ctw);
  const qualityCode = style.qualityCode ? String(style.qualityCode).trim() : null;
  const rawQuality = diamondPresent && qualityCode ? qualityMap.get(qualityCode) : null;

  return {
    vendorStyleNo: '',
    newStyleNumber: style.styleNo || '',
    imagePath: resolvedImages.get(style.styleNo) || null,
    productDescription: buildProductDescription(style.ctw, category),
    productCategory: category || '',
    diamondQuality: diamondPresent ? formatQualityForExcel(rawQuality) : '-',
    totalDiaWt: buildTotalDiaWtValue(style.ctw),
    gemstoneSize: buildGemstoneSizeText(style.stoneDescriptions),
    metalType: metalType || '',
    cost: style.spPrice ?? '',
    quantityAvailable: '',
    addlNotes: '',
    vendorComments: '',
    conflictReview: '',
    commentsFromBuyer: '',
    // Not part of the D5 output - surfaced in the analyze preview so the UI
    // can flag styles whose Qlty code has no quality_master match yet.
    _qualityCode: qualityCode,
    _qualityResolved: diamondPresent ? Boolean(rawQuality) : true,
  };
}

function mapCostingStylesToD5Rows(styles, qualityMap, resolvedImages = new Map()) {
  return styles.map((style) => mapCostingStyleToD5Row(style, qualityMap, resolvedImages));
}

module.exports = {
  classifyCategory,
  normalizeMetalType,
  hasDiamondWeight,
  normalizeCtwText,
  buildTotalDiaWtValue,
  buildProductDescription,
  buildGemstoneSizeText,
  formatQualityForExcel,
  mapCostingStyleToD5Row,
  mapCostingStylesToD5Rows,
};
