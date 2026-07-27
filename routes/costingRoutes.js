const express = require('express');
const { upload } = require('../utils/multerConfig');
const { asyncHandler } = require('../utils/errorHandler');
const { analyzeCosting, convertCosting } = require('../controllers/costingConversionController');

/**
 * Excel -> Excel (costing -> D5 buyer proposal) routes. Downloads are
 * served by the existing, format-agnostic GET /api/download/:filename
 * route mounted for the PPT converter - it just streams a file by name out
 * of OUTPUTS_DIR, so the frontend calls that same endpoint rather than this
 * feature duplicating it.
 */

const router = express.Router();

router.post('/analyze', upload.single('excelFile'), asyncHandler(analyzeCosting));
router.post('/convert', upload.single('excelFile'), asyncHandler(convertCosting));

module.exports = router;
