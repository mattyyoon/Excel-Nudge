const express = require('express');
const path    = require('path');
const app     = express();
const PORT    = process.env.PORT || 3000;

app.use((req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'ALLOWALL');
  res.setHeader('Content-Security-Policy',
    "default-src 'self' https://appsforoffice.microsoft.com https://ajax.aspnetcdn.com; " +
    "script-src 'self' 'unsafe-inline' https://appsforoffice.microsoft.com https://ajax.aspnetcdn.com; " +
    "style-src 'self' 'unsafe-inline'; " +
    "img-src 'self' data:; " +
    "connect-src 'self' https://*.office.com https://*.microsoft.com https://graph.microsoft.com;"
  );
  next();
});

app.use(express.static(path.join(__dirname, 'public')));

app.get('/', (req, res) => {
  res.send(`<!DOCTYPE html>
<html>
<head><meta charset="UTF-8"><title>Email Nudge for Excel</title>
<style>
  body{font-family:system-ui,sans-serif;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;background:#f8fafc}
  .box{text-align:center;padding:40px;max-width:420px}
  .icon{width:56px;height:56px;background:#1D6F42;border-radius:14px;display:flex;align-items:center;justify-content:center;margin:0 auto 20px;font-size:28px}
  h1{font-size:22px;color:#0f172a;margin:0 0 8px}
  p{color:#64748b;margin:0 0 24px;line-height:1.6}
  .badge{display:inline-block;background:#dcfce7;color:#166534;font-size:13px;font-weight:600;padding:6px 16px;border-radius:20px}
  .links{margin-top:24px;display:flex;gap:12px;justify-content:center;flex-wrap:wrap}
  a{font-size:13px;color:#1D6F42;text-decoration:none;padding:6px 14px;border:1px solid #86efac;border-radius:6px}
  a:hover{background:#f0fdf4}
</style></head>
<body>
<div class="box">
  <div class="icon">📬</div>
  <h1>Email Nudge for Excel</h1>
  <p>Your Excel add-in is deployed and running.<br>Install it using the manifest link below.</p>
  <div class="badge">&#10003; Server is online</div>
  <div class="links">
    <a href="/manifest.xml">manifest.xml</a>
    <a href="/taskpane.html">taskpane.html</a>
    <a href="/health">health check</a>
  </div>
</div>
</body></html>`);
});

app.get('/manifest.xml', (req, res) => {
  res.setHeader('Content-Type', 'application/xml');
  res.sendFile(path.join(__dirname, 'manifest.xml'));
});

app.get('/health', (req, res) => {
  res.json({ status: 'ok', service: 'excel-nudge', timestamp: new Date().toISOString() });
});

app.listen(PORT, () => console.log(`Excel Nudge running on port ${PORT}`));
