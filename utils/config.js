/**
 * Central place for every "design token" pulled from the reference PPTX
 * (Sandeep Diamond Corp. catalogue) and every structural assumption pulled
 * from the reference XLS costing sheet. Nothing below is a magic number
 * buried in a service file - if the template changes, this is the only
 * file that should need editing.
 */

const path = require('path');

module.exports = {
  // The reference deck itself, used as a literal pptx-automizer template so
  // every position/size/gradient/line the reference has is reproduced
  // exactly - see backend/services/templatePptService.js. Its 32 grid-slot
  // shapes were renamed to ItemImage{1-8}/ItemName{1-8}/ItemSpecs{1-8}/
  // ItemPrice{1-8} (top-left to bottom-right) so they can be addressed by
  // slot; title-slide shapes kept their original addressable names
  // ("Title 1", "Subtitle 2", "Date Placeholder 4").
  TEMPLATE_PATH: path.join(__dirname, '..', 'templates', 'catalogue-template.pptx'),
  NO_PHOTO_PLACEHOLDER_PATH: path.join(__dirname, '..', 'assets', 'no-photo-placeholder.jpeg'),


  // Grid layout of the catalogue slide (4 columns x 2 rows, matches reference)
  GRID_COLS: 4,
  GRID_ROWS: 2,
  get ITEMS_PER_SLIDE() {
    return this.GRID_COLS * this.GRID_ROWS;
  },

  SLIDE_WIDTH_IN: 13.333,
  SLIDE_HEIGHT_IN: 7.5,

  // Grid drawing area (inches) - leaves margin for header space / footer disclaimer
  GRID_TOP_IN: 1.6,
  GRID_BOTTOM_IN: 6.95,
  GRID_LEFT_IN: 0.55,
  GRID_RIGHT_IN: 12.78,

  COLORS: {
    // Title-slide "master page" palette - overridable per-generation via the
    // UI color pickers (see mappingService/pptService for how overrides merge).
    GRADIENT_START: '243FFF', // theme accent2 (blue)
    GRADIENT_END: 'FF9022', // theme accent4 (orange)
    TITLE_PANEL: '10013F', // dark overlay panel behind the title text
    PRICE_TEXT: 'FF0000',
    DISCLAIMER_TEXT: 'C00000',
    GRID_LINE: '808080',
    BODY_TEXT: '404040',
    WHITE: 'FFFFFF',
    PLACEHOLDER_BG: 'E8E8E8',
    PLACEHOLDER_BORDER: 'BFBFBF',
    PLACEHOLDER_TEXT: '8A8A8A',
  },

  FONTS: {
    TITLE: 'Avenir Book',
    BODY: 'Avenir Light',
    PRICE: 'Avenir Light Oblique',
    FALLBACK: 'Calibri',
  },

  COMPANY_FOOTER: 'Sandeep Diamond Corp.',
  DISCLAIMER_TEXT: 'Selling Prices are subject to change after sample finish.',

  // Labels the Excel block-scanner looks for. Matching is case-insensitive
  // and ignores trailing punctuation, so "CTW." and "ctw" both match "ctw".
  EXCEL_LABELS: {
    BUYER: 'buyer',
    DATE: 'date',
    STYLE_NO: 'style #',
    QUALITY_CODE: 'qlty',
    METAL: 'metal',
    METAL_BASE: 'metal base (oz)',
    CTW: 'ctw',
    RAW_COST: 'raw cost with duty',
    SP: 'sp',
    RAW_GP: 'raw gp',
    RETAIL: 'retails',
    RETAIL_MARGIN: 'retails margin',
    // Optional - only present in some workbooks. When absent, the PPT
    // generator simply omits the quality-grade line rather than guessing.
    DIAMOND_QUALITY: 'diamond quality',
  },

  // Column offsets relative to the "Style #" label cell, matching the
  // reference workbook's E/F/G/H/I/J/K/L/M layout (offsets 0..8).
  BLOCK_COLUMN_OFFSETS: {
    LABEL: 0,
    VALUE: 1,
    STONE_DESCRIPTION: 2,
    STONE_QUALITY: 3,
    STONE_QTY: 4,
    STONE_AVG_WEIGHT: 5,
    STONE_PPC: 6,
    STONE_PIW: 7,
    COMMENT: 8,
  },

  UPLOAD_LIMITS: {
    EXCEL_MAX_BYTES: 15 * 1024 * 1024,
    IMAGE_MAX_BYTES: 25 * 1024 * 1024,
    MAX_IMAGE_FILES: 200,
  },
};
