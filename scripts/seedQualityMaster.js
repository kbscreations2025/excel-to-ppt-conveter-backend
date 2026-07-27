/**
 * Creates the quality_master collection's indexes and seeds it with the
 * Customer + KBS Dia. Qlty -> International Quality mapping, using Mongoose
 * (for environments without the `mongosh` CLI installed). Equivalent to
 * backend/db/create-quality-master.mongosh.js - keep the two in sync if you
 * add rows to one.
 *
 * Usage (reads MONGO_URI / MONGO_DATABASE from backend/.env):
 *   node scripts/seedQualityMaster.js
 *
 * Safe to re-run: uses upsert, so it never creates duplicate rows.
 */
require('dotenv').config();
const mongoose = require('mongoose');
const QualityMaster = require('../models/QualityMaster');

const rows = [
  { customer: 'HELZBERG', kbsQlty: 'A97', internationalQuality: 'HI-I2I3' },
  { customer: 'HELZBERG', kbsQlty: 'SC4', internationalQuality: 'HI-I2I3 Single Cut' },
  { customer: 'HELZBERG', kbsQlty: 'A44', internationalQuality: 'HI-I2I3' },
  { customer: 'HELZBERG', kbsQlty: 'A44/A97', internationalQuality: 'HI-I2I3' },
  { customer: 'HELZBERG', kbsQlty: 'A44/SC4', internationalQuality: 'HI-I2I3 Single Cut' },
  { customer: 'HELZBERG', kbsQlty: 'I-I2', internationalQuality: 'HI-I2I3 Single Cut' },
  { customer: 'JARED', kbsQlty: 'I-I2', internationalQuality: 'I-I2' },
  { customer: 'JARED', kbsQlty: 'I-I2 SC', internationalQuality: 'I-I2 Single Cut' },
  { customer: 'RIDDLES', kbsQlty: 'SC3', internationalQuality: 'HI-I2 Single Cut' },
  { customer: 'RIDDLES', kbsQlty: 'A78', internationalQuality: 'HI-I2' },
  { customer: 'RIDDLES', kbsQlty: 'A44', internationalQuality: 'HI-I2' },
];

async function main() {
  if (!process.env.MONGO_URI) {
    console.error('MONGO_URI is not set (check backend/.env).');
    process.exit(1);
  }

  const options = process.env.MONGO_DATABASE ? { dbName: process.env.MONGO_DATABASE } : undefined;
  await mongoose.connect(process.env.MONGO_URI, options);
  console.log(`Connected to ${mongoose.connection.name}`);

  await QualityMaster.syncIndexes();

  for (const row of rows) {
    await QualityMaster.updateOne(
      { customer: row.customer.toUpperCase(), kbsQlty: row.kbsQlty },
      { $set: row },
      { upsert: true }
    );
  }

  const count = await QualityMaster.countDocuments({});
  console.log(`quality_master ready: ${count} row(s).`);

  await mongoose.disconnect();
}

main().catch((err) => {
  console.error('FAILED:', err);
  process.exit(1);
});
