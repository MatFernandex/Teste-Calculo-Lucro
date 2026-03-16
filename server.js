const express = require('express');
const path = require('path');
const {
  analyzeWorkbookBuffer,
  analyzeWorkbookFile,
  DEFAULT_SOURCE_FILE,
} = require('./analysis-engine');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json({ limit: '20mb' }));
app.use(express.static(path.join(__dirname, 'public')));

app.get('/api/analyze', (req, res, next) => {
  try {
    const result = analyzeWorkbookFile(DEFAULT_SOURCE_FILE);
    res.json(result);
  } catch (error) {
    next(error);
  }
});

app.post('/api/analyze', (req, res, next) => {
  try {
    const { workbookBase64, fileName, config } = req.body || {};
    const result = workbookBase64
      ? analyzeWorkbookBuffer(Buffer.from(workbookBase64, 'base64'), { fileName, config })
      : analyzeWorkbookFile(DEFAULT_SOURCE_FILE, { config });

    res.json(result);
  } catch (error) {
    next(error);
  }
});

app.use((req, res, next) => {
  if (req.path.startsWith('/api/')) {
    next();
    return;
  }

  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.use((req, res) => {
  res.status(404).json({ error: 'Rota não encontrada.' });
});

app.use((error, req, res, next) => {
  res.status(500).json({
    error: error.message || 'Erro interno ao analisar a planilha.',
  });
});

app.listen(PORT, () => {
  console.log(`Servidor iniciado em http://localhost:${PORT}`);
});