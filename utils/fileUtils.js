const fs = require('fs');
const path = require('path');
const AdmZip = require('adm-zip');
const { v4: uuidv4 } = require('uuid');
const { sanitizeFilename } = require('./textUtils');

const UPLOADS_DIR = path.join(__dirname, '..', 'uploads');
const OUTPUTS_DIR = path.join(__dirname, '..', 'outputs');

function ensureDirs() {
  [UPLOADS_DIR, OUTPUTS_DIR].forEach((dir) => {
    if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  });
}

/** Deletes a file if it exists; swallows errors since this is best-effort cleanup. */
function safeDelete(filePath) {
  if (!filePath) return;
  fs.promises.unlink(filePath).catch(() => {});
}

/** Recursively deletes a directory if it exists; swallows errors since this is best-effort cleanup. */
function safeDeleteDir(dirPath) {
  if (!dirPath) return;
  fs.promises.rm(dirPath, { recursive: true, force: true }).catch(() => {});
}

/** Builds a unique, sanitized output filename for the generated deck. */
function buildOutputFilename(title) {
  const safeTitle = sanitizeFilename(title || 'Presentation');
  return `${safeTitle} - ${uuidv4().slice(0, 8)}.pptx`;
}

/**
 * If the "images" upload was a single .zip archive, extracts it to a temp
 * folder and returns a flat list of { originalname, path } entries mimicking
 * multer's file shape so downstream matching code doesn't care which path was
 * taken. If given ordinary image files, returns them unchanged. `extractDir`
 * is returned so the caller can remove the extracted temp folder once done
 * (null when no zip was involved).
 */
function expandImageUploads(files) {
  if (!files || files.length === 0) return { files: [], extractDir: null };

  const zipFile = files.find((f) => f.originalname.toLowerCase().endsWith('.zip'));
  if (!zipFile) return { files, extractDir: null };

  const zip = new AdmZip(zipFile.path);
  const extractDir = path.join(UPLOADS_DIR, `zip-${uuidv4()}`);
  fs.mkdirSync(extractDir, { recursive: true });
  zip.extractAllTo(extractDir, true);

  const imageExtensions = new Set(['.jpg', '.jpeg', '.png', '.gif', '.bmp']);
  const extracted = [];
  const walk = (dir) => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const fullPath = path.join(dir, entry.name);
      if (entry.isDirectory()) walk(fullPath);
      else if (imageExtensions.has(path.extname(entry.name).toLowerCase())) {
        extracted.push({ originalname: entry.name, path: fullPath });
      }
    }
  };
  walk(extractDir);

  safeDelete(zipFile.path);
  return { files: extracted, extractDir };
}

module.exports = {
  UPLOADS_DIR,
  OUTPUTS_DIR,
  ensureDirs,
  safeDelete,
  safeDeleteDir,
  buildOutputFilename,
  expandImageUploads,
};
