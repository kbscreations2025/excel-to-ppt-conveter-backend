/**
 * Run this once against your MongoDB deployment to create the master
 * "quality lookup" collection and seed it with the mapping you supplied
 * (Customer + KBS Dia. Qlty code -> International Quality line shown in
 * the PPT). MongoDB doesn't have "CREATE TABLE" - db.createCollection()
 * with a $jsonSchema validator is the closest equivalent, giving you the
 * same "reject rows that don't match the shape" guarantee a SQL table
 * would.
 *
 * Usage:
 *   mongosh "<your connection string>" backend/db/create-quality-master.mongosh.js
 *   # or paste the contents into mongosh / MongoDB Compass's shell
 *
 * No mongosh CLI installed? backend/scripts/seedQualityMaster.js does the
 * same thing via Mongoose/Node instead - keep the two in sync if you add
 * rows to one.
 *
 * Re-running is safe: createCollection is skipped if it already exists,
 * and the seed uses updateOne(..., { upsert: true }) instead of insert,
 * so it won't create duplicates.
 */

// Switch to (or create) the database that holds this app's collections -
// must match MONGO_DATABASE in backend/.env.
db = db.getSiblingDB('KBSCreations');

const COLLECTION = 'quality_master';

if (!db.getCollectionNames().includes(COLLECTION)) {
  db.createCollection(COLLECTION, {
    validator: {
      $jsonSchema: {
        bsonType: 'object',
        required: ['customer', 'kbsQlty', 'internationalQuality'],
        additionalProperties: false,
        properties: {
          _id: {},
          customer: {
            bsonType: 'string',
            description: 'Buyer/customer name, matched against the Excel workbook\'s BUYER cell (case-insensitive) - e.g. "HELZBERG", "JARED", "RIDDLES".',
          },
          kbsQlty: {
            bsonType: 'string',
            description: 'KBS Dia. Qlty code exactly as it appears in the costing Excel\'s "Qlty" column - e.g. "SC3", "A97", "A44/SC4".',
          },
          internationalQuality: {
            bsonType: 'string',
            description: 'The quality-grade line to render in the PPT below the Metal/CTW line - e.g. "HI-I2 Single Cut".',
          },
        },
      },
    },
    validationAction: 'error',
  });
}

// One lookup is always "this exact customer + this exact code", so a
// unique compound index both enforces no-duplicates and makes the
// lookup an index hit rather than a collection scan.
db[COLLECTION].createIndex({ customer: 1, kbsQlty: 1 }, { unique: true });

// Seed data transcribed from the supplied mapping table.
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

rows.forEach((row) => {
  db[COLLECTION].updateOne(
    { customer: row.customer, kbsQlty: row.kbsQlty },
    { $set: row },
    { upsert: true }
  );
});

print(`quality_master ready: ${db[COLLECTION].countDocuments({})} row(s).`);
