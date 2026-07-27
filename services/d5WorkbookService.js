const fs = require('fs');
const ExcelJS = require('exceljs');
const sizeOf = require('image-size').default || require('image-size');

/**
 * Builds the D5 buyer-proposal workbook, matching the reference D5-OUTPUT
 * file's exact formatting (measured directly from that file - fonts, fill
 * colors, borders, column widths, row heights, number formats, freeze
 * panes, zoom - not approximated).
 */

const HEADERS = [
  'Vendor Style #',
  'NEW STYLE NUMBER',
  'IMAGE',
  'Product Description',
  'Product Category',
  'Diamond Quality',
  'TOTAL DIA WT',
  'Gemstone size (MM)',
  'Metal Type',
  'Cost',
  'Quantity Available ',
  'ADDL Notes',
  'Vendor Comments',
  'Conflict Review',
  'Comments From Buyer',
];

// Measured from the reference file's column_dimensions.
const COLUMN_WIDTHS = [21.71, 26, 23, 30.43, 22, 24.29, 16.43, 66, 14.71, 16.86, 12.29, 15.14, 26.86, 27, 26.71];

// Column indices (1-based) that wrap text on data rows, measured from the reference.
const WRAP_COLUMNS = new Set([1, 4, 6, 12, 13, 14, 15]);

// theme accent1 (4F81BD in this file's theme) tinted +60% lighter, computed
// with Excel's own HSL tint formula - the exact fill this file's header uses.
const HEADER_FILL_ARGB = 'FFB9CDE5';

const CURRENCY_FORMAT = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)';
const DECIMAL_FORMAT = '0.000';
const FRACTION_FORMAT = '# ?/?';

const THIN = { style: 'thin' };
const MEDIUM = { style: 'medium' };

const IMAGE_CELL_MAX_WIDTH_PX = 140;
const IMAGE_CELL_MAX_HEIGHT_PX = 95;

function forEachCellInRange(sheet, r1, c1, r2, c2, fn) {
  for (let r = r1; r <= r2; r += 1) {
    for (let c = c1; c <= c2; c += 1) {
      fn(sheet.getRow(r).getCell(c));
    }
  }
}

function setHeaderInfoCell(sheet, { row, col1, col2, value, font, align, border }) {
  const cell = sheet.getRow(row).getCell(col1);
  cell.value = value;
  if (col2 > col1) sheet.mergeCells(row, col1, row, col2);
  forEachCellInRange(sheet, row, col1, row, col2, (c) => {
    c.font = font;
    c.alignment = align;
    c.border = border;
  });
}

/** Computes a contained (letterboxed, aspect-preserving) pixel size for an embedded image. */
function computeContainedSize(imagePath, maxWidth, maxHeight) {
  try {
    const buffer = fs.readFileSync(imagePath);
    const dimensions = sizeOf(buffer);
    const scale = Math.min(maxWidth / dimensions.width, maxHeight / dimensions.height, 1);
    return { width: dimensions.width * scale, height: dimensions.height * scale };
  } catch {
    return { width: maxWidth, height: maxHeight };
  }
}

async function buildD5Workbook({ to, proposalTitle, vendorName, dateOfProposal, rows }) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Sheet1', {
    views: [{ state: 'frozen', ySplit: 4, zoomScale: 80 }],
  });

  sheet.columns = COLUMN_WIDTHS.map((width) => ({ width }));
  sheet.getRow(1).height = 21;
  sheet.getRow(2).height = 21;
  sheet.getRow(3).height = 18.75;
  sheet.getRow(4).height = 34.5;

  const centuryGothicBold = { name: 'Century Gothic', size: 12, bold: true };
  const calibriBold12 = { name: 'Calibri', size: 12, bold: true };
  const calibriBold14 = { name: 'Calibri', size: 14, bold: true };
  const leftCenterWrap = { horizontal: 'left', vertical: 'center', wrapText: true };
  const allThinBorder = { top: THIN, bottom: THIN, left: THIN, right: THIN };

  setHeaderInfoCell(sheet, {
    row: 1,
    col1: 1,
    col2: 4,
    value: `TO: ${to || ''}`.trim(),
    font: centuryGothicBold,
    align: leftCenterWrap,
    border: allThinBorder,
  });
  setHeaderInfoCell(sheet, {
    row: 1,
    col1: 14,
    col2: 15,
    value: `DATE OF PROPOSAL: ${dateOfProposal || ''}`.trim(),
    font: calibriBold14,
    align: leftCenterWrap,
    border: allThinBorder,
  });
  setHeaderInfoCell(sheet, {
    row: 2,
    col1: 1,
    col2: 6,
    value: `PROPOSAL TITLE: ${proposalTitle || ''}`.trim(),
    font: centuryGothicBold,
    align: leftCenterWrap,
    border: allThinBorder,
  });
  setHeaderInfoCell(sheet, {
    row: 3,
    col1: 1,
    col2: 4,
    value: `VENDOR NAME: ${vendorName || ''}`.trim(),
    font: calibriBold12,
    align: { horizontal: 'left', vertical: 'center' },
    border: { top: THIN, left: THIN, right: THIN },
  });

  const headerRowNum = 4;
  HEADERS.forEach((label, idx) => {
    const colNum = idx + 1;
    const cell = sheet.getRow(headerRowNum).getCell(colNum);
    cell.value = label;
    cell.font = { name: 'Calibri', size: 11, bold: true };
    cell.alignment = { horizontal: 'center', vertical: 'center', wrapText: true };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEADER_FILL_ARGB } };
    cell.border = {
      top: MEDIUM,
      left: colNum === 1 ? MEDIUM : THIN,
      right: colNum === HEADERS.length ? MEDIUM : THIN,
    };
  });

  rows.forEach((row, rowIdx) => {
    const rowNum = headerRowNum + 1 + rowIdx;
    sheet.getRow(rowNum).height = 80.1;

    const values = [
      row.vendorStyleNo,
      row.newStyleNumber,
      '', // IMAGE - populated below via floating image, not a cell value
      row.productDescription,
      row.productCategory,
      row.diamondQuality,
      row.totalDiaWt,
      row.gemstoneSize,
      row.metalType,
      row.cost,
      row.quantityAvailable,
      row.addlNotes,
      row.vendorComments,
      row.conflictReview,
      row.commentsFromBuyer,
    ];

    values.forEach((value, colIdx) => {
      const colNum = colIdx + 1;
      const cell = sheet.getRow(rowNum).getCell(colNum);
      cell.value = value === null || value === undefined ? '' : value;
      cell.font = { name: 'Calibri', size: 11 };
      cell.alignment = { horizontal: 'center', vertical: 'center', wrapText: WRAP_COLUMNS.has(colNum) };
      cell.border = allThinBorder;
      if (colNum === 7) cell.numFmt = DECIMAL_FORMAT;
      if (colNum === 8) cell.numFmt = FRACTION_FORMAT;
      if (colNum === 9 || colNum === 10 || colNum === 11) cell.numFmt = CURRENCY_FORMAT;
    });

    if (row.imagePath && fs.existsSync(row.imagePath)) {
      const ext = row.imagePath.split('.').pop().toLowerCase();
      const imageId = workbook.addImage({
        filename: row.imagePath,
        extension: ext === 'jpg' ? 'jpeg' : ext,
      });
      const { width, height } = computeContainedSize(row.imagePath, IMAGE_CELL_MAX_WIDTH_PX, IMAGE_CELL_MAX_HEIGHT_PX);
      sheet.addImage(imageId, {
        tl: { col: 2.05, row: rowNum - 1 + 0.05 },
        ext: { width, height },
      });
    }
  });

  return workbook;
}

async function exportD5Workbook(workbook, outputPath) {
  await workbook.xlsx.writeFile(outputPath);
  return outputPath;
}

module.exports = { buildD5Workbook, exportD5Workbook };
