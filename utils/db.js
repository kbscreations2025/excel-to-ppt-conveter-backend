const mongoose = require('mongoose');

let connectionPromise = null;

/**
 * Lazily connects to MongoDB on first use and reuses the same connection
 * afterward. Returns null if MONGO_URI isn't configured - MongoDB backs one
 * optional enrichment (the quality-grade line), not the core Excel -> PPT
 * pipeline, so callers must treat null as "skip the lookup", never as a
 * reason to fail the whole request.
 *
 * `MONGO_DATABASE` is separate from `MONGO_URI` because Atlas connection
 * strings are commonly issued without a database segment in the path
 * (`.../?appName=...`) - passed as Mongoose's `dbName` option instead of
 * requiring the caller to hand-edit the URI.
 */
async function getMongoConnection() {
  const uri = process.env.MONGO_URI;
  if (!uri) return null;

  if (!connectionPromise) {
    const options = process.env.MONGO_DATABASE ? { dbName: process.env.MONGO_DATABASE } : undefined;
    connectionPromise = mongoose
      .connect(uri, options)
      .catch((err) => {
        connectionPromise = null; // allow a retry on the next call
        throw err;
      });
  }

  return connectionPromise;
}

module.exports = { getMongoConnection };
