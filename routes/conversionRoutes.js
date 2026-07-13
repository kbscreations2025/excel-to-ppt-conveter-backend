const express = require('express');
const { upload } = require('../utils/multerConfig');
const { asyncHandler } = require('../utils/errorHandler');
const { analyze, convert, download } = require('../controllers/conversionController');

const router = express.Router();

router.post('/analyze', upload.single('excelFile'), asyncHandler(analyze));

router.post(
  '/convert',
  upload.fields([
    { name: 'excelFile', maxCount: 1 },
    { name: 'images', maxCount: 200 },
  ]),
  asyncHandler(convert)
);

router.get('/download/:filename', asyncHandler(download));

module.exports = router;
