const path = require('path');
const { v4: uuidv4 } = require('uuid');
const { parseExcel } = require('../services/excelService');
const { analyzeCostingWorkbook } = require('../services/costingParserService');
const { mapCostingStylesToD5Rows } = require('../services/costingToD5Mapper');
const { buildD5Workbook, exportD5Workbook } = require('../services/d5WorkbookService');
const { resolveQualityLines } = require('../services/qualityService');
const { extractEmbeddedImages, mapImagesToStyles } = require('../services/excelImageService');
const { convertXlsToXlsxIfPossible } = require('../services/xlsConversionService');
const { OUTPUTS_DIR, safeDelete, safeDeleteDir } = require('../utils/fileUtils');
const { sanitizeFilename } = require('../utils/textUtils');

/**
 * Excel -> Excel (costing -> D5 buyer proposal) converter. Fully additive:
 * reuses excelService.parseExcel (generic raw-grid reader),
 * qualityService.resolveQualityLines (same quality_master lookup), and
 * excelImageService/xlsConversionService (same embedded-photo extraction)
 * as-is from the PPT converter, but has its own parser/mapper/writer, so
 * nothing about the Excel -> PPT pipeline is touched by this feature.
 */

function buildOutputFilename(name) {
  const safeName = sanitizeFilename(name || 'D5 Proposal');
  return `${safeName} - ${uuidv4().slice(0, 8)}.xlsx`;
}

/**
 * Extracts every embedded photo from the uploaded workbook, converting a
 * legacy .xls to .xlsx first if needed - identical logic to
 * conversionController.js's extractWorkbookImages for the PPT converter.
 * Returns { images, workDir } so the caller can clean up the LibreOffice/
 * Excel-COM scratch directory afterward (null when none was needed).
 */
async function extractWorkbookImages(excelFile) {
  const ext = path.extname(excelFile.path).toLowerCase();

  if (ext !== '.xls') {
    return { images: extractEmbeddedImages(excelFile.path), workDir: null };
  }

  const converted = await convertXlsToXlsxIfPossible(excelFile.path);
  if (!converted) return { images: [], workDir: null };

  return { images: extractEmbeddedImages(converted.xlsxPath), workDir: converted.workDir };
}

/** Short M/D/YY date matching the D5 reference's "DATE OF PROPOSAL: 7/07/26" convention. */
function formatProposalDate(date) {
  const month = date.getMonth() + 1;
  const day = String(date.getDate()).padStart(2, '0');
  const year = String(date.getFullYear()).slice(-2);
  return `${month}/${day}/${year}`;
}

/**
 * POST /api/costing/analyze
 * Parses the uploaded costing workbook and returns a structural preview
 * (buyer, style count, per-style category/metal/quality-match preview)
 * WITHOUT generating a workbook yet.
 */
async function analyzeCosting(req, res, next) {
  const excelFile = req.file;
  try {
    if (!excelFile) {
      return res.status(400).json({ error: 'An Excel file (field name "excelFile") is required.' });
    }

    const { rows, sheetName } = parseExcel(excelFile.path);
    const analysis = analyzeCostingWorkbook(rows);

    if (analysis.styleCount === 0) {
      return res.status(422).json({
        error: 'No "Style #" blocks were found in this workbook. Check that the sheet follows the expected costing layout.',
      });
    }

    const qualityMap = await resolveQualityLines(
      analysis.buyer,
      analysis.styles.map((s) => s.qualityCode)
    );
    const rowsPreview = mapCostingStylesToD5Rows(analysis.styles, qualityMap);

    return res.json({
      sheetName,
      buyer: analysis.buyer,
      date: analysis.date,
      itemCount: analysis.styleCount,
      styles: rowsPreview.map((r) => ({
        styleNo: r.newStyleNumber,
        category: r.productCategory,
        metalType: r.metalType,
        diamondQuality: r.diamondQuality,
        qualityCode: r._qualityCode,
        qualityResolved: r._qualityResolved,
        gemstoneSize: r.gemstoneSize,
        cost: r.cost,
      })),
    });
  } catch (err) {
    return next(err);
  } finally {
    safeDelete(excelFile && excelFile.path);
  }
}

/**
 * POST /api/costing/convert
 * Full pipeline: parse -> map -> build D5 workbook -> respond with a
 * download filename (served by the existing GET /api/download/:filename).
 */
async function convertCosting(req, res, next) {
  const excelFile = req.file;
  let outputPath = null;
  let conversionWorkDir = null;
  let extractedImages = new Map();

  try {
    if (!excelFile) {
      return res.status(400).json({ error: 'An Excel file (field name "excelFile") is required.' });
    }

    const { rows } = parseExcel(excelFile.path);
    const analysis = analyzeCostingWorkbook(rows);

    if (analysis.styleCount === 0) {
      return res.status(422).json({
        error: 'No "Style #" blocks were found in this workbook. Check that the sheet follows the expected costing layout.',
      });
    }

    const qualityMap = await resolveQualityLines(
      analysis.buyer,
      analysis.styles.map((s) => s.qualityCode)
    );

    const { images: embeddedImages, workDir } = await extractWorkbookImages(excelFile);
    conversionWorkDir = workDir;
    extractedImages = mapImagesToStyles(embeddedImages, analysis.styles);

    const d5Rows = mapCostingStylesToD5Rows(analysis.styles, qualityMap, extractedImages);

    const to = (req.body.to || '').trim();
    const proposalTitle = (req.body.proposalTitle || '').trim();
    const vendorName = (req.body.vendorName || '').trim() || 'SDC';
    const dateOfProposal = (req.body.dateOfProposal || '').trim() || formatProposalDate(new Date());

    const workbook = await buildD5Workbook({ to, proposalTitle, vendorName, dateOfProposal, rows: d5Rows });

    const outputFilename = buildOutputFilename(proposalTitle || `D5 - ${analysis.buyer || 'Proposal'}`);
    outputPath = path.join(OUTPUTS_DIR, outputFilename);
    await exportD5Workbook(workbook, outputPath);

    return res.json({
      filename: outputFilename,
      itemCount: analysis.styleCount,
      downloadUrl: `/api/download/${encodeURIComponent(outputFilename)}`,
    });
  } catch (err) {
    if (outputPath) safeDelete(outputPath);
    return next(err);
  } finally {
    safeDelete(excelFile && excelFile.path);
    safeDeleteDir(conversionWorkDir);
    // Cleanup runs after exportD5Workbook has already read every embedded
    // image's bytes into the workbook, so it's safe to delete them here.
    for (const imagePath of extractedImages.values()) {
      safeDelete(imagePath);
    }
  }
}

module.exports = { analyzeCosting, convertCosting };
