import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { VitePWA } from 'vite-plugin-pwa'
import fs from 'fs'
import path from 'path'
import { execFile } from 'child_process'

const apiPlugin = () => ({
  name: 'gysys-api-plugin',
  configureServer(server) {
    server.middlewares.use((req, res, next) => {
      if (req.url === '/api/save-articles' && req.method === 'POST') {
        let body = '';
        req.on('data', chunk => { body += chunk.toString(); });
        req.on('end', () => {
          try {
            const { fileName, data } = JSON.parse(body);
            const safeFiles = ['law_articles.json', 'regulation_articles.json', 'teblig_ticari.json', 'teblig_amator.json', 'excel_cezalar.json'];
            if (!safeFiles.includes(fileName)) {
              res.statusCode = 400;
              return res.end(JSON.stringify({ error: 'Geçersiz dosya adı' }));
            }
            const filePath = path.resolve('src/data', fileName);
            fs.writeFileSync(filePath, JSON.stringify(data, null, 2), 'utf-8');
            res.statusCode = 200;
            res.setHeader('Content-Type', 'application/json');
            res.end(JSON.stringify({ success: true }));
          } catch (error) {
            res.statusCode = 500;
            res.end(JSON.stringify({ error: error.message }));
          }
        });
      } else if (req.url === '/api/regenerate-booklets' && req.method === 'POST') {
        let body = '';
        req.on('data', chunk => { body += chunk.toString(); });
        req.on('end', () => {
          try {
            const { year } = body ? JSON.parse(body) : {};
            const scriptPath = path.resolve('scripts', 'generate_booklets.py');
            const args = ['-X', 'utf8', scriptPath];
            if (year) args.push('--year', String(year));
            execFile('python', args, { maxBuffer: 1024 * 1024 * 20 }, (error, stdout, stderr) => {
              res.setHeader('Content-Type', 'application/json');
              if (error) {
                res.statusCode = 500;
                return res.end(JSON.stringify({ success: false, error: stderr || error.message }));
              }
              const subeScript = path.resolve('scripts', 'generate_sube_booklets.py');
              const subeArgs = ['-X', 'utf8', subeScript];
              if (year) subeArgs.push('--year', String(year));
              execFile('python', subeArgs, { maxBuffer: 1024 * 1024 * 20 }, () => {
                try {
                  const parsed = JSON.parse(stdout.trim());
                  res.statusCode = parsed.success ? 200 : 500;
                  res.end(JSON.stringify(parsed));
                } catch {
                  res.statusCode = 500;
                  res.end(JSON.stringify({ success: false, error: 'Üretim çıktısı okunamadı.' }));
                }
              });
            });
          } catch (error) {
            res.statusCode = 500;
            res.end(JSON.stringify({ success: false, error: error.message }));
          }
        });
      } else if (req.url === '/api/publish' && req.method === 'POST') {
        execFile('cmd.exe', ['/c', 'vercel --prod --yes'], { maxBuffer: 1024 * 1024 * 10 }, (error, stdout, stderr) => {
          res.setHeader('Content-Type', 'application/json');
          if (error) {
            res.statusCode = 500;
            return res.end(JSON.stringify({ success: false, error: stderr || error.message }));
          }
          res.statusCode = 200;
          res.end(JSON.stringify({ success: true, message: 'GYSYS başarıyla Vercel üzerinde yayınlandı!', output: stdout.trim() }));
        });
      } else {
        next();
      }
    });
  }
});

export default defineConfig({
  plugins: [
    react(),
    apiPlugin(),
    VitePWA({
      registerType: 'autoUpdate',
      workbox: {
        maximumFileSizeToCacheInBytes: 6 * 1024 * 1024,
        navigateFallbackDenylist: [/^\/dokumanlar\//, /\.pdf$/i, /\.pptx$/i]
      },
      includeAssets: ['favicon.svg', 'icons.svg', 'login-bg.png'],
      manifest: {
        name: 'GYSYS - Gıda ve Yem Şubesi Yönetim Sistemi',
        short_name: 'GYSYS',
        description: '5996 Sayılı Kanun İdari Para Cezaları, Mevzuat ve Denetim Yönetim Sistemi',
        theme_color: '#059669',
        background_color: '#ffffff',
        display: 'standalone',
        icons: [
          {
            src: 'favicon.svg',
            sizes: 'any',
            type: 'image/svg+xml'
          }
        ]
      }
    })
  ],
  build: {
    chunkSizeWarningLimit: 2500
  }
})
