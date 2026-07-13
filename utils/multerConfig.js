const multer = require('multer');
const path = require('path');
const { v4: uuidv4 } = require('uuid');
const config = require('./config');
const { UPLOADS_DIR } = require('./fileUtils');

const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, UPLOADS_DIR),
  filename: (req, file, cb) => {
    const ext = path.extname(file.originalname);
    cb(null, `${uuidv4()}${ext}`);
  },
});

const EXCEL_EXTENSIONS = new Set(['.xlsx', '.xls']);
const IMAGE_EXTENSIONS = new Set(['.jpg', '.jpeg', '.png', '.gif', '.bmp', '.zip']);

function fileFilter(req, file, cb) {
  const ext = path.extname(file.originalname).toLowerCase();
  if (file.fieldname === 'excelFile') {
    if (!EXCEL_EXTENSIONS.has(ext)) {
      return cb(new Error('Only .xlsx or .xls files are accepted for the Excel upload.'));
    }
  } else if (file.fieldname === 'images') {
    if (!IMAGE_EXTENSIONS.has(ext)) {
      return cb(new Error('Images must be .jpg, .jpeg, .png, .gif, .bmp, or a single .zip archive.'));
    }
  }
  return cb(null, true);
}

const upload = multer({
  storage,
  fileFilter,
  limits: {
    fileSize: Math.max(config.UPLOAD_LIMITS.EXCEL_MAX_BYTES, config.UPLOAD_LIMITS.IMAGE_MAX_BYTES),
  },
});

module.exports = { upload };
