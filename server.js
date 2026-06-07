const express = require('express');
const { buildIlawDocx } = require('./builder');

const app = express();
app.use(express.json({ limit: '10mb' }));

const PORT = process.env.PORT || 3000;
const API_KEY = process.env.API_KEY || 'vizta-dev-key';

// Health check
app.get('/', (req, res) => {
  res.json({ status: 'ok', service: 'vizta-docx-service' });
});

// Generate ILAW docx
app.post('/generate', async (req, res) => {
  // Simple API key auth
  const key = req.headers['x-api-key'];
  if (key !== API_KEY) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  try {
    const data = req.body;
    if (!data) {
      return res.status(400).json({ error: 'Missing request body' });
    }

    const buffer = await buildIlawDocx(data);
    const fileName = data.fileName || 'ILAW_LessonPlan.docx';

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
    res.send(buffer);

  } catch (err) {
    console.error('Build error:', err);
    res.status(500).json({ error: err.message });
  }
});

app.listen(PORT, () => {
  console.log(`Vizta DOCX service running on port ${PORT}`);
});
