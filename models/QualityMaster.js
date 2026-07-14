const mongoose = require('mongoose');

/**
 * Mirrors the `quality_master` collection created by
 * backend/db/create-quality-master.mongosh.js - the master lookup from
 * (Customer, KBS Dia. Qlty code) to the international-quality line shown
 * in the PPT. Kept in its own model file so the schema is defined once,
 * in code, rather than only living in the one-off mongosh script.
 */
const qualityMasterSchema = new mongoose.Schema(
  {
    customer: { type: String, required: true, trim: true, uppercase: true },
    kbsQlty: { type: String, required: true, trim: true },
    internationalQuality: { type: String, required: true, trim: true },
  },
  { collection: 'quality_master' }
);

qualityMasterSchema.index({ customer: 1, kbsQlty: 1 }, { unique: true });

module.exports = mongoose.models.QualityMaster
  || mongoose.model('QualityMaster', qualityMasterSchema);
