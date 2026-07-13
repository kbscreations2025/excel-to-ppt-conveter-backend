const multer = require('multer');

/** Wraps an async Express handler so rejected promises reach next(err) instead of hanging the request. */
function asyncHandler(fn) {
  return (req, res, next) => Promise.resolve(fn(req, res, next)).catch(next);
}

/** Centralized error responder - keeps stack traces out of API responses. */
function errorHandler(err, req, res, next) { // eslint-disable-line no-unused-vars
  if (err instanceof multer.MulterError) {
    return res.status(400).json({ error: err.message });
  }
  const status = err.status || 400;
  // eslint-disable-next-line no-console
  console.error(err);
  return res.status(status).json({ error: err.message || 'Unexpected server error.' });
}

module.exports = { asyncHandler, errorHandler };
