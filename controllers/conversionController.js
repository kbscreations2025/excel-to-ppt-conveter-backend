const path = require('path');
const { parseExcel, analyzeWorkbook } = require('../services/excelService');
const { mapExcelToSlides } = require('../services/mappingService');
const { resolveStyleImages } = require('../services/imageService');
const { extractEmbeddedImages, mapImagesToStyles } = require('../services/excelImageService');
const { convertXlsToXlsxIfPossible } = require('../services/xlsConversionService');
const { resolveQualityLines } = require('../services/qualityService');
const { generateCatalogueFromTemplate, generateCatalogueWithCustomGrid } = require('../services/templatePptService');
const { OUTPUTS_DIR, safeDelete, safeDeleteDir, buildOutputFilename, expandImageUploads } = require('../utils/fileUtils');
const { deriveTitleFromFilename, buildUploadedImageMap } = require('../utils/textUtils');
const config = require('../utils/config');

const MAX_ITEMS_PER_ROW = 10;

/**
 * Parses the optional "itemsPerRow" form field. Returns null for
 * unset/invalid input (including the default of 4) so callers can treat
 * null as "use the exact reference-deck layout, unchanged" - only an
 * explicit, valid, non-default value switches to the computed grid layout.
 */
function parseItemsPerRow(rawValue) {
  const parsed = parseInt(rawValue, 10);
  if (!Number.isInteger(parsed) || parsed < 1 || parsed > MAX_ITEMS_PER_ROW) return null;
  return parsed === config.GRID_COLS ? null : parsed;
}

/**
 * Extracts every embedded photo from the uploaded workbook, converting a
 * legacy .xls to .xlsx first if needed (best-effort; returns [] if that
 * conversion isn't possible on this host - see xlsConversionService).
 * Returns { images, workDir } so the caller can clean up the LibreOffice
 * scratch directory afterward (null when no conversion was needed/possible).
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

/**
 * POST /api/analyze
 * Parses the uploaded workbook and returns a structural preview (buyer,
 * suggested title, item count, per-style summary) WITHOUT generating a
 * presentation, so the frontend can show a confirmation step first.
 */
async function analyze(req, res, next) {
  const excelFile = req.file;
  try {
    if (!excelFile) {
      return res.status(400).json({ error: 'An Excel file (field name "excelFile") is required.' });
    }

    const { rows, sheetName } = parseExcel(excelFile.path);
    const analysis = analyzeWorkbook(rows);

    if (analysis.styleCount === 0) {
      return res.status(422).json({
        error: 'No "Style #" blocks were found in this workbook. Check that the sheet follows the expected costing layout.',
      });
    }

    return res.json({
      sheetName,
      buyer: analysis.buyer,
      date: analysis.date,
      suggestedTitle: deriveTitleFromFilename(excelFile.originalname),
      itemCount: analysis.styleCount,
      styles: analysis.styles.map((s) => ({
        styleNo: s.styleNo,
        metal: s.metal,
        ctw: s.ctw,
        gemstoneDescriptions: s.stoneDescriptions,
        spPrice: s.spPrice,
        retailPrice: s.retailPrice,
        comment: s.comment,
      })),
    });
  } catch (err) {
    return next(err);
  } finally {
    safeDelete(excelFile && excelFile.path);
  }
}

/**
 * POST /api/convert
 * Full pipeline: parse -> analyze -> map -> generate -> respond with a
 * download filename. Accepts optional per-style images (field "images",
 * either individual files or one .zip) matched to styles by filename.
 */
async function convert(req, res, next) {
  const excelFile = req.files && req.files.excelFile && req.files.excelFile[0];
  const imageUploads = (req.files && req.files.images) || [];
  let outputPath = null;
  let resolvedImages = new Map();
  let extractedExcelImages = new Map();
  let zipExtractDir = null;
  let conversionWorkDir = null;

  try {
    if (!excelFile) {
      return res.status(400).json({ error: 'An Excel file (field name "excelFile") is required.' });
    }

    const { rows } = parseExcel(excelFile.path);
    const analysis = analyzeWorkbook(rows);

    if (analysis.styleCount === 0) {
      return res.status(422).json({
        error: 'No "Style #" blocks were found in this workbook. Check that the sheet follows the expected costing layout.',
      });
    }

    const { files: imageFiles, extractDir } = expandImageUploads(imageUploads);
    zipExtractDir = extractDir;
    const uploadedImageMap = buildUploadedImageMap(imageFiles);

    const { images: embeddedImages, workDir } = await extractWorkbookImages(excelFile);
    conversionWorkDir = workDir;
    extractedExcelImages = mapImagesToStyles(embeddedImages, analysis.styles);
    resolvedImages = resolveStyleImages(analysis.styles, uploadedImageMap, extractedExcelImages);

    const title = (req.body.title || '').trim() || deriveTitleFromFilename(excelFile.originalname) || 'Color Selections';
    const customer = (req.body.customer || '').trim() || analysis.buyer || '';
    const itemsPerRow = parseItemsPerRow(req.body.itemsPerRow);

    const qualityMap = await resolveQualityLines(customer, analysis.styles.map((s) => s.qualityCode));

    const slidePlan = mapExcelToSlides(analysis, {
      title,
      customer,
      date: analysis.date,
      resolvedImages,
      qualityMap,
      itemsPerSlide: itemsPerRow ? itemsPerRow * config.GRID_ROWS : config.ITEMS_PER_SLIDE,
    });

    const outputFilename = buildOutputFilename(title);
    outputPath = path.join(OUTPUTS_DIR, outputFilename);
    if (itemsPerRow) {
      await generateCatalogueWithCustomGrid(slidePlan, outputPath, itemsPerRow);
    } else {
      await generateCatalogueFromTemplate(slidePlan, outputPath);
    }

    return res.json({
      filename: outputFilename,
      itemCount: slidePlan.itemCount,
      slideCount: slidePlan.contentSlides.length + 2, // title + grid slides + summary table
      downloadUrl: `/api/download/${encodeURIComponent(outputFilename)}`,
    });
  } catch (err) {
    if (outputPath) safeDelete(outputPath);
    return next(err);
  } finally {
    safeDelete(excelFile && excelFile.path);
    safeDeleteDir(conversionWorkDir);
    imageUploads.forEach((f) => safeDelete(f.path));
    safeDeleteDir(zipExtractDir);
    // Every extracted embedded image gets deleted here, not just the ones
    // resolveStyleImages ended up using - a style with both an embedded
    // photo and an uploaded override still had its embedded copy written
    // to disk during extraction, and it would otherwise never get cleaned up.
    for (const imagePath of extractedExcelImages.values()) {
      safeDelete(imagePath);
    }
  }
}

/** GET /api/download/:filename - streams a previously generated deck, then removes it from disk. */
function download(req, res, next) {
  const filename = req.params.filename;
  if (!filename || filename.includes('..') || filename.includes('/') || filename.includes('\\')) {
    return res.status(400).json({ error: 'Invalid filename.' });
  }
  const filePath = path.join(OUTPUTS_DIR, filename);

  return res.download(filePath, filename, (err) => {
    if (err) return next(err);
    safeDelete(filePath);
  });
}

module.exports = { analyze, convert, download };
