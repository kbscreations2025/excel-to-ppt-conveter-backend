const { labelMatches, normalizeLabel } = require('../utils/textUtils');

/**
 * Independent block-scanner for costing workbooks feeding the Excel -> Excel
 * (D5 buyer proposal) converter. Deliberately separate from excelService.js
 * (the PPT converter's parser) rather than sharing its fixed column offsets:
 * different customers' costing sheets have been observed with a different
 * number of spacer columns between a field's label and its value (e.g. the
 * Riddles sheet has none, the Helzberg sheet has one), so this scans
 * dynamically for the next non-empty cell after each label instead of
 * assuming one fixed layout. Never modifies excelService.js's behavior.
 */

const LABELS = {
  BUYER: 'buyer',
  DATE: 'date',
  STYLE_NO: 'style #',
  METAL: 'metal',
  METAL_BASE: 'metal base (oz)',
  CTW: 'ctw',
  QUALITY_CODE: 'qlty',
  SP: 'sp',
};

/** Scans rightward from `fromCol` (exclusive) for the first non-empty cell; returns { col, value } or null. */
function firstNonEmptyAfter(row, fromCol) {
  for (let c = fromCol + 1; c < row.length; c += 1) {
    const v = row[c];
    if (v !== null && v !== undefined && String(v).trim() !== '') return { col: c, value: v };
  }
  return null;
}

/**
 * Finds a top-level "label: value" pair anywhere in the sheet (e.g. BUYER,
 * DATE), independent of block layout. Handles two conventions observed
 * across customer costing sheets: the label alone in one cell with the
 * value in the next non-empty cell (e.g. Riddles: "BUYER" | "RIDDLES"), and
 * the label and value combined in a single cell (e.g. Helzberg:
 * "BUYER - Helzberg").
 */
function findHeaderValue(rows, label) {
  const normalizedLabel = normalizeLabel(label);

  for (const row of rows) {
    for (let c = 0; c < row.length; c += 1) {
      const cell = row[c];
      if (cell === null || cell === undefined) continue;

      if (labelMatches(cell, label)) {
        const found = firstNonEmptyAfter(row, c);
        if (found) return found.value;
      }

      const cellText = String(cell).trim();
      const combinedMatch = cellText.match(/^([^-:]+)\s*[-:]\s*(.+)$/);
      if (combinedMatch && normalizeLabel(combinedMatch[1]) === normalizedLabel) {
        return combinedMatch[2].trim();
      }
    }
  }
  return null;
}

/** Finds every "Style #" label cell; each marks one costing block's start. */
function findBlockStarts(rows) {
  const starts = [];
  for (let r = 0; r < rows.length; r += 1) {
    const row = rows[r] || [];
    for (let c = 0; c < row.length; c += 1) {
      if (labelMatches(row[c], LABELS.STYLE_NO)) starts.push({ row: r, col: c });
    }
  }
  return starts;
}

/**
 * Reads one costing block. The gemstone description sits in the cell
 * immediately after that row's own value cell on stone-line rows (Qlty /
 * Metal / Metal Base (oz)) - stable across every costing layout observed so
 * far, even though the label -> value gap itself varies between sheets.
 */
function readCostingBlock(rows, start, endRow) {
  const labelCol = start.col;
  const styleValue = firstNonEmptyAfter(rows[start.row] || [], labelCol);

  const block = {
    styleNo: styleValue ? String(styleValue.value).trim() : null,
    metal: null,
    ctw: null,
    qualityCode: null,
    spPrice: null,
    stoneDescriptions: [],
  };

  for (let r = start.row; r < endRow; r += 1) {
    const row = rows[r] || [];
    const label = row[labelCol];
    const found = firstNonEmptyAfter(row, labelCol);
    if (!found) continue;

    if (r > start.row && labelMatches(label, LABELS.METAL)) block.metal = found.value;
    else if (labelMatches(label, LABELS.CTW)) block.ctw = found.value;
    else if (labelMatches(label, LABELS.QUALITY_CODE)) block.qualityCode = found.value;
    else if (labelMatches(label, LABELS.SP)) block.spPrice = found.value;

    const isStoneLineRow =
      r > start.row &&
      (labelMatches(label, LABELS.QUALITY_CODE) ||
        labelMatches(label, LABELS.METAL) ||
        labelMatches(label, LABELS.METAL_BASE));
    if (isStoneLineRow) {
      const desc = row[found.col + 1];
      if (desc !== null && desc !== undefined && String(desc).trim() !== '') {
        block.stoneDescriptions.push(String(desc).trim());
      }
    }
  }

  return block;
}

/** Parses a costing workbook's raw grid into { buyer, date, styleCount, styles }. */
function analyzeCostingWorkbook(rows) {
  const buyer = findHeaderValue(rows, LABELS.BUYER);
  const date = findHeaderValue(rows, LABELS.DATE);

  const blockStarts = findBlockStarts(rows);
  const styles = blockStarts
    .map((start, idx) => {
      const endRow = idx + 1 < blockStarts.length ? blockStarts[idx + 1].row : rows.length;
      const block = readCostingBlock(rows, start, endRow);
      block.blockStartRow = start.row;
      return block;
    })
    .filter((b) => b.styleNo);

  return { buyer, date, styleCount: styles.length, styles };
}

module.exports = { analyzeCostingWorkbook };
