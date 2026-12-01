require('dotenv').config();
const express = require('express');
const cors = require('cors');
const db = require('./config/db');

const app = express();

app.use(cors({ origin: 'http://localhost:5173' }));
app.use(express.json());

app.get('/api/health', async (req, res) => {
  try {
    await db.query('SELECT 1');
    res.json({ success: true, message: 'LEIA API and MySQL database connected' });
  } catch (error) {
    console.error(error);
    res.status(500).json({ success: false, message: 'Database connection failed' });
  }
});

app.use('/api/incidents', require('./routes/incidents'));

const PORT = process.env.PORT || 5000;
app.listen(PORT, () => {
  console.log(`LEIA server running on http://localhost:${PORT}`);
});