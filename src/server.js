import express from 'express';
import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import { fileURLToPath } from 'url';
import { getJob, listJobs, startExtraction } from './v8-extractor.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const STORAGE_DIR = process.env.STORAGE_DIR || path.resolve(__dirname, '../storage');
const PORT = Number(process.env.PORT || 3018);
const API_KEY = process.env.API_KEY || '';

if (!API_KEY || API_KEY === 'ALTERE-ESSA-CHAVE-FORTE') {
  console.error('Configure uma API_KEY forte no ambiente antes de iniciar o worker V8.');
  process.exit(1);
}

fs.mkdirSync(path.join(STORAGE_DIR, 'exports'), { recursive: true });

const app = express();
app.use(express.json({ limit: '1mb' }));

function secureEquals(a, b) {
  const left = Buffer.from(String(a || ''));
  const right = Buffer.from(String(b || ''));
  return left.length === right.length && crypto.timingSafeEqual(left, right);
}

app.use((req, res, next) => {
  if (req.path === '/health') return next();
  const key = req.header('x-api-key');
  if (!key || !secureEquals(key, API_KEY)) {
    return res.status(401).json({ ok: false, message: 'API key invalida.' });
  }
  return next();
});

app.get('/health', (req, res) => {
  res.json({
    ok: true,
    service: 'fluxia-v8-worker',
    ts: new Date().toISOString(),
    storageReady: fs.existsSync(STORAGE_DIR),
  });
});

app.get('/api/v1/v8-extractions', (req, res) => {
  res.json({ ok: true, jobs: listJobs() });
});

app.post('/api/v1/v8-extractions/start', async (req, res) => {
  const body = req.body || {};
  const required = ['loginUrl', 'proposalsUrl', 'username', 'password', 'dateFrom', 'dateTo'];
  const missing = required.filter((field) => !String(body[field] || '').trim());
  if (missing.length) {
    return res.status(422).json({ ok: false, message: 'Campos obrigatórios ausentes: ' + missing.join(', ') });
  }

  const job = startExtraction(body);
  return res.status(202).json({ ok: true, job });
});

app.get('/api/v1/v8-extractions/:id', (req, res) => {
  const job = getJob(req.params.id);
  if (!job) {
    return res.status(404).json({ ok: false, message: 'Execução não encontrada.' });
  }
  return res.json({ ok: true, job });
});

app.get('/api/v1/v8-extractions/:id/download', (req, res) => {
  const job = getJob(req.params.id);
  if (!job || !job.filePath || !fs.existsSync(job.filePath)) {
    return res.status(404).json({ ok: false, message: 'Arquivo XLSX não encontrado.' });
  }
  return res.download(job.filePath, `${req.params.id}.xlsx`);
});

app.get('/api/v1/v8-extractions/:id/download.csv', (req, res) => {
  const job = getJob(req.params.id);
  if (!job || !job.csvFilePath || !fs.existsSync(job.csvFilePath)) {
    return res.status(404).json({ ok: false, message: 'Arquivo CSV não encontrado.' });
  }
  return res.download(job.csvFilePath, `${req.params.id}.csv`);
});

app.listen(PORT, () => {
  console.log(`Fluxia V8 Worker escutando na porta ${PORT}`);
});
