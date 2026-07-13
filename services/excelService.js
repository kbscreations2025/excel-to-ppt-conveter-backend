const XLSX = require('xlsx');
const config = require('../utils/config');
const { normalizeLabel, labelMatches } = require('../utils/textUtils');

const { LABEL, VALUE, STONE_DESCRIPTION } = config.BLOCK_COLUMN_OFFSETS;

/**
 * Reads an uploaded workbook (.xlsx or legacy .xls) and returns the raw
 * 2D grid of cell values for the sheet most likely to hold costing data.
 * We don't assume "the first sheet" blindly - if multiple sheets exist we
 * pick the one with the most rows, since costing workbooks sometimes carry
 * an empty "Sheet1" alongside the real data sheet.
 */
function parseExcel(filePath) {
  const workbook = XLSX.readFile(filePath, { cellDates: true });
  const sheetNames = workbook.SheetNames;
  if (sheetNames.length === 0) {
    throw new Error('The uploaded workbook has no sheets.');
  }

  let bestSheet = sheetNames[0];
  let bestRowCount = -1;
  for (const name of sheetNames) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[name], {
      header: 1,
      raw: true,
      defval: null,
    });
    if (rows.length > bestRowCount) {
      bestRowCount = rows.length;
      bestSheet = name;
    }
  }

  const rows = XLSX.utils.sheet_to_json(workbook.Sheets[bestSheet], {
    header: 1,
    raw: true,
    defval: null,
  });

  return { sheetName: bestSheet, allSheetNames: sheetNames, rows };
}

/** Scans a row for a label cell equal to `label`, returning the value in the next non-empty cell after it. */
function findLabeledValueInSheet(rows, label) {
  for (const row of rows) {
    for (let c = 0; c < row.length; c += 1) {
      if (labelMatches(row[c], label)) {
        for (let v = c + 1; v < row.length; v += 1) {
          if (row[v] !== null && row[v] !== undefined && String(row[v]).trim() !== '') {
            return row[v];
          }
        }
      }
    }
  }
  return null;
}

/** Finds every cell whose value matches the "Style #" label; each marks the start of one costing block. */
function findBlockStarts(rows) {
  const starts = [];
  for (let r = 0; r < rows.length; r += 1) {
    const row = rows[r] || [];
    for (let c = 0; c < row.length; c += 1) {
      if (labelMatches(row[c], config.EXCEL_LABELS.STYLE_NO)) {
        starts.push({ row: r, col: c });
      }
    }
  }
  return starts;
}

/** Reads one costing block (from its "Style #" row down to the row before the next block) into a plain object. */
function readBlock(rows, start, endRow) {
  const labelCol = start.col + LABEL;
  const valueCol = start.col + VALUE;
  const descCol = start.col + STONE_DESCRIPTION;

  const styleNo = (rows[start.row] || [])[valueCol];
  const block = {
    styleNo: styleNo !== null && styleNo !== undefined ? String(styleNo).trim() : null,
    metal: null,
    ctw: null,
    qualityCode: null,
    diamondQuality: null,
    spPrice: null,
    retailPrice: null,
    stoneDescriptions: [],
    comment: (rows[start.row] || [])[start.col + config.BLOCK_COLUMN_OFFSETS.COMMENT] || null,
  };

  for (let r = start.row; r < endRow; r += 1) {
    const row = rows[r] || [];
    const label = row[labelCol];
    const value = row[valueCol];

    if (r > start.row && labelMatches(label, config.EXCEL_LABELS.METAL)) block.metal = value;
    else if (labelMatches(label, config.EXCEL_LABELS.CTW)) block.ctw = value;
    else if (labelMatches(label, config.EXCEL_LABELS.QUALITY_CODE)) block.qualityCode = value;
    else if (labelMatches(label, config.EXCEL_LABELS.SP)) block.spPrice = value;
    else if (labelMatches(label, config.EXCEL_LABELS.RETAIL)) block.retailPrice = value;
    else if (labelMatches(label, config.EXCEL_LABELS.DIAMOND_QUALITY)) block.diamondQuality = value;

    // Stone description lines live in the description column, but only on
    // the rows whose label column is one of the "stone line" labels
    // (Qlty / Metal / Metal Base (oz)). Other rows in the block - SP,
    // Raw cost, margin notes, etc. - can also have text in that same
    // column position and must NOT be mistaken for a gemstone description.
    const isStoneLineRow =
      r > start.row &&
      (labelMatches(label, config.EXCEL_LABELS.QUALITY_CODE) ||
        labelMatches(label, config.EXCEL_LABELS.METAL) ||
        labelMatches(label, config.EXCEL_LABELS.METAL_BASE));
    if (isStoneLineRow) {
      const desc = row[descCol];
      if (desc !== null && desc !== undefined && String(desc).trim() !== '') {
        block.stoneDescriptions.push(String(desc).trim());
      }
    }
  }

  return block;
}

/**
 * Turns the raw 2D grid into a structured summary: buyer/date header info
 * plus one entry per jewelry style, in the order they appear top-to-bottom
 * in the sheet (this order becomes the slide grid order later).
 */
function analyzeWorkbook(rows) {
  const buyer = findLabeledValueInSheet(rows, config.EXCEL_LABELS.BUYER);
  const date = findLabeledValueInSheet(rows, config.EXCEL_LABELS.DATE);

  const blockStarts = findBlockStarts(rows);
  const styles = blockStarts.map((start, idx) => {
    const endRow = idx + 1 < blockStarts.length ? blockStarts[idx + 1].row : rows.length;
    const block = readBlock(rows, start, endRow);
    block.blockStartRow = start.row;
    return block;
  }).filter((block) => block.styleNo);

  return { buyer, date, styleCount: styles.length, styles };
}

module.exports = { parseExcel, analyzeWorkbook };
