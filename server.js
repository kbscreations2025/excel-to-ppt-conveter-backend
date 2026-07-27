require('dotenv').config();
const express = require('express');
const cors = require('cors');
const morgan = require('morgan');
const { ensureDirs } = require('./utils/fileUtils');
const { errorHandler } = require('./utils/errorHandler');
const conversionRoutes = require('./routes/conversionRoutes');
const costingRoutes = require('./routes/costingRoutes');

ensureDirs();

const app = express();
const PORT = process.env.PORT || 5000;

// CORS_ORIGIN can be set to the deployed frontend's exact origin in
// production (e.g. https://your-app.vercel.app); defaults to allow-all so
// local development against http://localhost:5173 works with no setup.
const corsOrigin = process.env.CORS_ORIGIN || '*';
app.use(cors({ origin: corsOrigin }));
app.use(morgan('dev'));
app.use(express.json());

app.get('/api/health', (req, res) => res.json({ status: 'ok' }));
app.use('/api', conversionRoutes);
app.use('/api/costing', costingRoutes);

app.use(errorHandler);

app.listen(PORT, () => {
  // eslint-disable-next-line no-console
  console.log(`Excel-to-PPT backend listening on http://localhost:${PORT}`);
});
