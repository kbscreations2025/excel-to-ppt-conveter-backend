/**
 * Small, pure text helpers shared by the Excel parsing and PPT generation
 * services. Kept dependency-free and unit-testable in isolation.
 */

/** Normalizes a label cell for matching: lowercase, trim, drop trailing punctuation. */
function normalizeLabel(value) {
  if (value === null || value === undefined) return '';
  return String(value).trim().toLowerCase().replace(/[.:]+$/, '');
}

/** True if a normalized cell label matches one of the known Excel labels (exact or prefix). */
function labelMatches(cellValue, knownLabel) {
  const normalized = normalizeLabel(cellValue);
  return normalized === knownLabel;
}

/**
 * Cleans a single gemstone description line pulled from the Excel
 * "Color stone type and mm sizes" column, e.g.
 * "MARQUIES YOGO SAPPHIRE LOAN BASIS:-5.0 X 2.5 MM " ->
 * "MARQUIES YOGO SAPPHIRE 5.0 X 2.5 MM"
 */
function cleanStoneDescription(raw) {
  if (!raw) return '';
  return String(raw)
    .replace(/LOAN BASIS\s*:?-?/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
}

/** Joins multiple cleaned gemstone lines the way the reference deck does: comma separated. */
function joinStoneDescriptions(lines) {
  return lines
    .map(cleanStoneDescription)
    .filter(Boolean)
    .join(', ');
}

/** Formats a number as a whole-dollar string, e.g. 1999 -> "1,999". Returns '' for non-numeric input. */
function formatCurrency(value) {
  const num = Number(value);
  if (!Number.isFinite(num)) return '';
  return num.toLocaleString('en-US', { maximumFractionDigits: 0 });
}

/** Formats a workbook date cell (JS Date or string) as "Month D, YYYY" for display on slides. */
function formatDisplayDate(value) {
  if (!value) return '';
  const date = value instanceof Date ? value : new Date(value);
  if (Number.isNaN(date.getTime())) return String(value);
  return date.toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
}

/**
 * Attempts to pull a human title out of a filename following the observed
 * convention: "26.03.04 - COST RIDDLE'S FEB MEETING COLOR SELECTIONS - As Is.xls"
 * -> "FEB MEETING COLOR SELECTIONS". Returns null if the pattern doesn't match
 * so the caller can fall back to asking the user.
 */
function deriveTitleFromFilename(filename) {
  const base = String(filename).replace(/\.[^.]+$/, '');
  const parts = base.split(' - ');
  if (parts.length < 2) return null;
  // Middle segment usually reads "COST {BUYER}'S {TITLE}" or "CATALOGUE {BUYER}'S {TITLE}"
  const middle = parts[1].trim();
  const apostropheMatch = middle.match(/'S\s+(.+)$/i);
  if (apostropheMatch) return apostropheMatch[1].trim();
  return middle;
}

/** Sanitizes a string for safe use as a filename fragment. */
function sanitizeFilename(name) {
  return String(name).replace(/[\\/:*?"<>|]+/g, '_').trim();
}

/** Builds a styleNo(lowercased) -> local file path lookup out of uploaded/extracted image files. */
function buildUploadedImageMap(imageFiles) {
  const map = new Map();
  for (const f of imageFiles || []) {
    const base = f.originalname.replace(/\.[^.]+$/, '').trim().toLowerCase();
    map.set(base, f.path);
  }
  return map;
}

/** Validates a color as a 6-digit hex string (no '#'); returns the fallback if invalid/absent. */
function sanitizeHexColor(value, fallback) {
  if (typeof value === 'string' && /^#?[0-9A-Fa-f]{6}$/.test(value.trim())) {
    return value.trim().replace('#', '').toUpperCase();
  }
  return fallback;
}

/** Picks white or near-black text for readable contrast against a given 6-digit hex background. */
function getContrastingTextColor(hexColor) {
  const hex = String(hexColor).replace('#', '');
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return luminance > 0.55 ? '1A1A1A' : 'FFFFFF';
}

module.exports = {
  normalizeLabel,
  labelMatches,
  cleanStoneDescription,
  joinStoneDescriptions,
  formatCurrency,
  formatDisplayDate,
  deriveTitleFromFilename,
  sanitizeFilename,
  buildUploadedImageMap,
  sanitizeHexColor,
  getContrastingTextColor,
};
