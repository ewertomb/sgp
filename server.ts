import express from 'express';
import { createServer as createViteServer } from 'vite';
import path from 'path';
import { google } from 'googleapis';
import session from 'express-session';
import cookieParser from 'cookie-parser';
import dotenv from 'dotenv';

dotenv.config();

const app = express();
const PORT = 3000;

app.use(express.json({ limit: '10mb' }));
app.use(cookieParser());
app.use(session({
  secret: process.env.SESSION_SECRET || 'military-secret-sgp',
  resave: false,
  saveUninitialized: true,
  cookie: { 
    secure: true, 
    sameSite: 'none',
    maxAge: 1000 * 60 * 60 * 24 * 7 // 1 week
  }
}));

const oauth2Client = new google.auth.OAuth2(
  process.env.GOOGLE_CLIENT_ID,
  process.env.GOOGLE_CLIENT_SECRET,
  `${process.env.APP_URL || 'http://localhost:3000'}/auth/callback`
);

// Scopes for Sheets and User Profile
const SCOPES = [
  'https://www.googleapis.com/auth/spreadsheets',
  'https://www.googleapis.com/auth/userinfo.email',
  'https://www.googleapis.com/auth/userinfo.profile',
  'https://www.googleapis.com/auth/drive.metadata.readonly'
];

// Auth URL
app.get('/api/auth/google/url', (req, res) => {
  if (!process.env.GOOGLE_CLIENT_ID || !process.env.GOOGLE_CLIENT_SECRET) {
    return res.status(400).json({ error: 'Google OAuth credentials not configured in environment.' });
  }

  const url = oauth2Client.generateAuthUrl({
    access_type: 'offline',
    scope: SCOPES,
    prompt: 'consent'
  });
  res.json({ url });
});

// Callback
app.get('/auth/callback', async (req, res) => {
  const { code } = req.query;
  try {
    const { tokens } = await oauth2Client.getToken(code as string);
    req.session.tokens = tokens;
    
    res.send(`
      <html>
        <body style="background: #020617; color: white; font-family: sans-serif; display: flex; flex-direction: column; align-items: center; justify-content: center; height: 100vh; margin: 0;">
          <div style="background: #1e293b; padding: 2rem; rounded-xl: 1rem; border: 1px solid #334155; text-align: center;">
            <h2 style="color: #818cf8;">Autenticação Concluída</h2>
            <p style="color: #94a3b8;">Você já pode fechar esta janela.</p>
            <script>
              window.opener.postMessage({ type: 'GOOGLE_AUTH_SUCCESS' }, '*');
              setTimeout(() => window.close(), 1000);
            </script>
          </div>
        </body>
      </html>
    `);
  } catch (error) {
    console.error('Error exchanging code:', error);
    res.status(500).send('Authentication failed');
  }
});

// Check Auth Status
app.get('/api/auth/status', async (req, res) => {
  if (!req.session.tokens) {
    return res.json({ authenticated: false });
  }
  try {
    oauth2Client.setCredentials(req.session.tokens);
    const oauth2 = google.oauth2({ version: 'v2', auth: oauth2Client });
    const userInfo = await oauth2.userinfo.get();
    res.json({ authenticated: true, user: userInfo.data });
  } catch (error) {
    res.json({ authenticated: false });
  }
});

// Logout
app.post('/api/auth/logout', (req, res) => {
  req.session.tokens = undefined;
  res.json({ success: true });
});

// Sheets API Proxy - Read Data
app.get('/api/sheets/:spreadsheetId', async (req, res) => {
  if (!req.session.tokens) return res.status(401).json({ error: 'Unauthorized' });
  
  const { spreadsheetId } = req.params;
  oauth2Client.setCredentials(req.session.tokens);
  const sheets = google.sheets({ version: 'v4', auth: oauth2Client });

  try {
    const response = await sheets.spreadsheets.values.batchGet({
      spreadsheetId,
      ranges: ['Procedimentos!A:Z', 'Encarregados!A:Z'],
    });

    const data = response.data.valueRanges || [];
    res.json({
      procedimentos: data[0]?.values || [],
      encarregados: data[1]?.values || [],
    });
  } catch (error: any) {
    console.error('Sheets Read Error:', error);
    res.status(500).json({ error: error.message });
  }
});

// Sheets API Proxy - Write Data
app.post('/api/sheets/:spreadsheetId/sync', async (req, res) => {
  if (!req.session.tokens) return res.status(401).json({ error: 'Unauthorized' });
  
  const { spreadsheetId } = req.params;
  const { procedimentos, encarregados } = req.body;
  
  oauth2Client.setCredentials(req.session.tokens);
  const sheets = google.sheets({ version: 'v4', auth: oauth2Client });

  try {
    // We update the entire content (simple sync)
    await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId,
      requestBody: {
        valueInputOption: 'RAW',
        data: [
          {
            range: 'Procedimentos!A1',
            values: procedimentos
          },
          {
            range: 'Encarregados!A1',
            values: encarregados
          }
        ]
      }
    });

    res.json({ success: true });
  } catch (error: any) {
    console.error('Sheets Write Error:', error);
    res.status(500).json({ error: error.message });
  }
});

async function startServer() {
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static(path.join(process.cwd(), 'dist')));
  }

  // Drive API - List Spreadsheets
  app.get('/api/drive/list-sheets', async (req, res) => {
    if (!req.session.tokens) return res.status(401).json({ error: 'Unauthorized' });

    oauth2Client.setCredentials(req.session.tokens);
    const drive = google.drive({ version: 'v3', auth: oauth2Client });

    try {
      const response = await drive.files.list({
        q: "mimeType='application/vnd.google-apps.spreadsheet' and trashed=false",
        fields: 'files(id, name, modifiedTime)',
        orderBy: 'modifiedTime desc',
        pageSize: 20,
      });

      res.json({ files: response.data.files || [] });
    } catch (error: any) {
      console.error('Drive List Error:', error);
      res.status(500).json({ error: error.message });
    }
  });

  if (process.env.NODE_ENV === 'production') {
    app.get('*', (req, res) => {
      res.sendFile(path.join(process.cwd(), 'dist', 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running at http://localhost:${PORT}`);
  });
}

startServer();
