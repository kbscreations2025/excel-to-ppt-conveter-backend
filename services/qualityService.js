const QualityMaster = require('../models/QualityMaster');
const { getMongoConnection } = require('../utils/db');

/**
 * Batch-resolves the "international quality" display line (e.g.
 * "HI-I2 Single Cut") for every distinct KBS Dia. Qlty code used in a
 * workbook, for one customer/buyer, in a single query - keyed by the
 * (customer, code) master data in the `quality_master` collection (see
 * backend/db/create-quality-master.mongosh.js).
 *
 * Returns Map<kbsQltyCode, internationalQuality>. Resolves to an empty Map
 * if MongoDB isn't configured/reachable, the customer is unset, or nothing
 * matches - this is an optional enrichment layered on top of the Excel
 * data, so callers must treat a miss as "omit the quality line", never
 * fabricate a grading or fail the conversion over it.
 */
async function resolveQualityLines(customer, qltyCodes) {
  const uniqueCodes = [...new Set((qltyCodes || []).filter(Boolean).map((c) => String(c).trim()))];
  if (!customer || uniqueCodes.length === 0) return new Map();

  try {
    const connection = await getMongoConnection();
    if (!connection) return new Map();

    const docs = await QualityMaster.find({
      customer: String(customer).trim().toUpperCase(),
      kbsQlty: { $in: uniqueCodes },
    }).lean();

    return new Map(docs.map((doc) => [doc.kbsQlty, doc.internationalQuality]));
  } catch (err) {
    // eslint-disable-next-line no-console
    console.error('[qualityService] lookup failed, continuing without quality lines:', err.message);
    return new Map();
  }
}

module.exports = { resolveQualityLines };
