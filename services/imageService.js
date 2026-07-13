/**
 * Resolves one local image path per style: an uploaded file for that style
 * always wins (manual override); otherwise the photo embedded in the
 * source workbook itself (see excelImageService) is used; otherwise the
 * style is left unresolved and the PPT layer draws a placeholder.
 * Returns a Map<styleNo, localFilePath>.
 */
function resolveStyleImages(styles, uploadedImageMap, excelImageMap) {
  const resolved = new Map();

  for (const style of styles) {
    if (!style.styleNo) continue;

    const uploadedPath = uploadedImageMap.get(String(style.styleNo).trim().toLowerCase());
    if (uploadedPath) {
      resolved.set(style.styleNo, uploadedPath);
      continue;
    }

    const embeddedPath = excelImageMap.get(style.styleNo);
    if (embeddedPath) resolved.set(style.styleNo, embeddedPath);
  }

  return resolved;
}

module.exports = { resolveStyleImages };
