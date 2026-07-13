const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');
const { XMLParser } = require('fast-xml-parser');
const { v4: uuidv4 } = require('uuid');
const { UPLOADS_DIR } = require('../utils/fileUtils');

const xmlParser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: '' });

function readZipEntryText(zip, entryName) {
  const entry = zip.getEntry(entryName);
  return entry ? zip.readAsText(entry) : null;
}

function readZipEntryBuffer(zip, entryName) {
  const entry = zip.getEntry(entryName);
  return entry ? zip.readFile(entry) : null;
}

/** Normalizes a possibly-single-object-or-array XML node into an array. */
function asArray(node) {
  if (node === undefined || node === null) return [];
  return Array.isArray(node) ? node : [node];
}

/**
 * Extracts every embedded picture from an .xlsx workbook's first worksheet,
 * returning each as { row, buffer, ext } where `row` is the 0-indexed
 * worksheet row the image is anchored to (same indexing SheetJS's
 * sheet_to_json({header:1}) rows use, so it lines up directly with
 * excelService's block-scanner rows). Returns [] for anything that isn't a
 * well-formed .xlsx zip (e.g. a legacy .xls that wasn't converted first) or
 * that simply has no drawings.
 */
function extractEmbeddedImages(xlsxPath) {
  let zip;
  try {
    zip = new AdmZip(xlsxPath);
  } catch {
    return [];
  }

  const sheetRelsXml = readZipEntryText(zip, 'xl/worksheets/_rels/sheet1.xml.rels');
  if (!sheetRelsXml) return [];

  const sheetRels = asArray(xmlParser.parse(sheetRelsXml)?.Relationships?.Relationship);
  const drawingRel = sheetRels.find((r) => r.Type && r.Type.endsWith('/drawing'));
  if (!drawingRel) return [];

  const drawingName = path.basename(drawingRel.Target);
  const drawingXml = readZipEntryText(zip, `xl/drawings/${drawingName}`);
  const drawingRelsXml = readZipEntryText(zip, `xl/drawings/_rels/${drawingName}.rels`);
  if (!drawingXml || !drawingRelsXml) return [];

  const mediaRels = asArray(xmlParser.parse(drawingRelsXml)?.Relationships?.Relationship);
  const mediaFileById = new Map(mediaRels.map((r) => [r.Id, path.basename(r.Target)]));

  const drawingRoot = xmlParser.parse(drawingXml)?.['xdr:wsDr'] || {};
  const anchors = [
    ...asArray(drawingRoot['xdr:oneCellAnchor']),
    ...asArray(drawingRoot['xdr:twoCellAnchor']),
  ];

  const images = [];
  for (const anchor of anchors) {
    const fromRow = anchor['xdr:from']?.['xdr:row'];
    const embedId = anchor['xdr:pic']?.['xdr:blipFill']?.['a:blip']?.['r:embed'];
    if (fromRow === undefined || !embedId) continue;

    const mediaFile = mediaFileById.get(embedId);
    if (!mediaFile) continue;

    const buffer = readZipEntryBuffer(zip, `xl/media/${mediaFile}`);
    if (!buffer) continue;

    images.push({ row: Number(fromRow), buffer, ext: path.extname(mediaFile).replace('.', '') || 'png' });
  }
  return images;
}

/**
 * Assigns each extracted image to whichever Style # block's row range
 * contains its anchor row, writes it to a temp file, and returns
 * Map<styleNo, localFilePath>. `styles` must be in the same top-to-bottom
 * order as excelService.analyzeWorkbook returns, each carrying the
 * `blockStartRow` it was read from.
 */
function mapImagesToStyles(images, styles) {
  const resolved = new Map();

  for (const image of images) {
    let owner = null;
    for (let i = 0; i < styles.length; i += 1) {
      const start = styles[i].blockStartRow;
      const end = i + 1 < styles.length ? styles[i + 1].blockStartRow : Infinity;
      if (image.row >= start && image.row < end) {
        owner = styles[i].styleNo;
        break;
      }
    }
    if (!owner || resolved.has(owner)) continue; // first image found for a style wins

    const localPath = path.join(UPLOADS_DIR, `excel-img-${uuidv4()}.${image.ext}`);
    fs.writeFileSync(localPath, image.buffer);
    resolved.set(owner, localPath);
  }

  return resolved;
}

module.exports = { extractEmbeddedImages, mapImagesToStyles };
