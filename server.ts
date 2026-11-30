import express from 'express';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createServer as createViteServer } from 'vite';
import { fetchRemoteBufferSecure } from './src/core/adapters/node-images';
import { sniffImageFormat, validateRemoteImageUrl } from './src/core/images';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const FORMAT_MIME_MAP: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
};

const MAX_URL_LENGTH = 2048;

async function startServer() {
  const app = express();
  const port = Number(process.env.PORT) || 3000;
  const isProd = process.env.NODE_ENV === 'production';

  app.disable('x-powered-by');

  // Same-origin remote image proxy for browser DOCX generation (solves CORS blocks on external images)
  app.get('/api/image-proxy', async (req, res) => {
    const rawUrl = typeof req.query.url === 'string' ? req.query.url.trim() : '';

    if (!rawUrl || rawUrl.length > MAX_URL_LENGTH) {
      res.status(400).json({ error: 'Missing or invalid image URL' });
      return;
    }

    const urlCheck = validateRemoteImageUrl(rawUrl, { blockPrivateIps: true });
    if (!urlCheck.ok) {
      res.status(403).json({ error: urlCheck.reason });
      return;
    }

    try {
      const { buffer, contentType } = await fetchRemoteBufferSecure(rawUrl, {
        blockPrivateIps: true,
        maxImageBytes: 10 * 1024 * 1024,
        timeoutMs: 10_000,
        maxRedirects: 5,
      });

      const rawBytes = new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
      const sniffed = sniffImageFormat(rawBytes);

      if (!sniffed) {
        // Also allow image/avif or image/x-icon if server explicitly sent image/* and non-HTML
        const cleanCt = (contentType || '').split(';')[0].trim().toLowerCase();
        if (!cleanCt.startsWith('image/') || cleanCt.includes('html')) {
          res.status(415).json({ error: 'Remote resource is not a supported image' });
          return;
        }
        res.setHeader('Content-Type', cleanCt);
      } else {
        res.setHeader('Content-Type', FORMAT_MIME_MAP[sniffed] || 'application/octet-stream');
      }

      res.setHeader('X-Content-Type-Options', 'nosniff');
      res.setHeader('Content-Security-Policy', "default-src 'none'; sandbox");
      res.setHeader('Cache-Control', 'public, max-age=3600');
      res.status(200).send(buffer);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to fetch remote image';
      const status =
        msg.includes('Blocked') || msg.includes('private') || msg.includes('disallowed')
          ? 403
          : msg.includes('maxImageBytes')
            ? 413
            : 502;
      res.status(status).json({ error: msg });
    }
  });

  if (!isProd) {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      const indexFile = path.join(distDir, 'index.html');
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send('Build output not found. Run npm run build first.');
      }
    });
  }

  app.listen(port, '0.0.0.0', () => {
    console.log(`PaperMD server listening on http://localhost:${port}`);
  });
}

startServer();
