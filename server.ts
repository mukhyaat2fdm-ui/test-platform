import express from 'express';
import { createServer as createViteServer } from 'vite';
import path from 'path';
import { fileURLToPath } from 'url';
import { google } from 'googleapis';
import session from 'express-session';
import cookieParser from 'cookie-parser';
import dotenv from 'dotenv';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// Vite Integration
async function startServer() {
  const app = express();
  const PORT = process.env.PORT || 3000;

  app.set('trust proxy', 1);

  // Middleware
  app.use(express.json());
  app.use(cookieParser());
  app.use((req, res, next) => {
    console.log(`${new Date().toISOString()} - ${req.method} ${req.url}`);
    next();
  });
  app.use(session({
    secret: process.env.SESSION_SECRET || 'bloom-edu-secret',
    resave: false,
    saveUninitialized: true,
    proxy: true, // Required for secure cookies behind a proxy
    cookie: { 
      secure: true, // Required for SameSite=None in iframe
      sameSite: 'none',
      maxAge: 24 * 60 * 60 * 1000 // 1 day
    }
  }));

  // Helper to get OAuth client safely
  const getOAuthClient = (req?: express.Request) => {
    const clientId = process.env.GOOGLE_CLIENT_ID;
    const clientSecret = process.env.GOOGLE_CLIENT_SECRET;
    
    // Attempt to derive APP_URL from request if not in process.env
    const host = req ? `${req.protocol}://${req.get('host')}` : (process.env.APP_URL || '');
    const redirectUri = process.env.GOOGLE_REDIRECT_URI || `${host}/api/auth/google/callback`;

    if (!clientId || !clientSecret || clientId === '1234' || clientSecret === '1234') {
      console.error('Google OAuth credentials missing or invalid');
      throw new Error('Google OAuth credentials not configured. Please set GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET in Secrets.');
    }

    return new google.auth.OAuth2(clientId, clientSecret, redirectUri);
  };

  const SCOPES = ['https://www.googleapis.com/auth/drive.file'];

  app.get('/api/health', (req, res) => {
    res.json({ status: 'ok', timestamp: new Date().toISOString() });
  });

  // Auth Routes
  app.get('/api/auth/google/url', (req, res) => {
    try {
      const client = getOAuthClient(req);
      const url = client.generateAuthUrl({
        access_type: 'offline',
        scope: SCOPES,
        prompt: 'select_account consent'
      });
      res.json({ url });
    } catch (error: any) {
      res.status(400).json({ error: error.message });
    }
  });

  app.get('/api/auth/logout', (req, res) => {
    (req.session as any).tokens = null;
    req.session.destroy((err) => {
      if (err) {
        return res.status(500).json({ error: 'Failed to logout' });
      }
      res.json({ success: true });
    });
  });

  app.get('/api/auth/google/callback', async (req, res) => {
    const { code } = req.query;
    try {
      const client = getOAuthClient(req);
      const { tokens } = await client.getToken(code as string);
      (req.session as any).tokens = tokens;
      
      res.send(`
        <html>
          <body style="font-family: sans-serif; display: flex; align-items: center; justify-content: center; height: 100vh; margin: 0; background: #f8fafc;">
            <div style="text-align: center; padding: 2rem; background: white; border-radius: 1rem; shadow: 0 10px 15px -3px rgba(0,0,0,0.1);">
              <h1 style="color: #10b981;">Амжилттай холбогдлоо!</h1>
              <p>Энэ цонх удахгүй автоматаар хаагдах болно.</p>
              <script>
                if (window.opener) {
                  window.opener.postMessage({ type: 'OAUTH_AUTH_SUCCESS' }, '*');
                  setTimeout(() => window.close(), 1000);
                } else {
                  window.location.href = '/';
                }
              </script>
            </div>
          </body>
        </html>
      `);
    } catch (error) {
      console.error('Error exchanging code for tokens:', error);
      res.status(500).send('Authentication failed: ' + (error instanceof Error ? error.message : String(error)));
    }
  });

  app.get('/api/auth/status', (req, res) => {
    const tokens = (req.session as any).tokens;
    res.json({ connected: !!tokens });
  });

  app.post('/api/drive/upload', async (req, res) => {
    const tokens = (req.session as any).tokens;
    if (!tokens) {
      return res.status(401).json({ error: 'Not connected to Google Drive' });
    }

    const { fileName, content, mimeType } = req.body;
    
    try {
      const client = getOAuthClient(req);
      client.setCredentials(tokens);
      const drive = google.drive({ version: 'v3', auth: client });

      const fileMetadata = {
        name: fileName,
        mimeType: mimeType || 'text/plain',
      };
      const media = {
        mimeType: mimeType || 'text/plain',
        body: content,
      };

      const response = await drive.files.create({
        requestBody: fileMetadata,
        media: media,
        fields: 'id',
      });

      res.json({ success: true, fileId: response.data.id });
    } catch (error) {
      console.error('Error uploading to Drive:', error);
      res.status(500).json({ error: 'Failed to upload to Google Drive: ' + (error instanceof Error ? error.message : String(error)) });
    }
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
