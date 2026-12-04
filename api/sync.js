const APPS_SCRIPT_API_URL =
  'https://script.google.com/macros/s/AKfycbzsLLSamgu2Zk2u261z0OkFfYAADaFnUQz6vtfhpmM4vzq3Y-GFj6YMRpPBx-PemvjbrQ/exec';

module.exports = async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store, max-age=0');

  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), 25000);

  try {
    if (req.method === 'GET') {
      const action = (req.query && req.query.action) || 'getCertificationsData';
      const targetUrl =
        APPS_SCRIPT_API_URL +
        '?action=' +
        encodeURIComponent(action) +
        '&_t=' +
        Date.now();

      const upstream = await fetch(targetUrl, {
        method: 'GET',
        redirect: 'follow',
        signal: controller.signal
      });
      const text = await upstream.text();
      res.status(upstream.status).setHeader('Content-Type', 'application/json; charset=utf-8').send(text);
      return;
    }

    if (req.method === 'POST') {
      const bodyStr =
        typeof req.body === 'string' ? req.body : JSON.stringify(req.body || {});

      const upstream = await fetch(APPS_SCRIPT_API_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: bodyStr,
        redirect: 'follow',
        signal: controller.signal
      });
      const text = await upstream.text();
      res.status(upstream.status).setHeader('Content-Type', 'application/json; charset=utf-8').send(text);
      return;
    }

    res.status(405).json({ ok: false, error: 'Método no permitido' });
  } catch (err) {
    const isAbort = err && err.name === 'AbortError';
    res.status(isAbort ? 504 : 502).json({
      ok: false,
      error: isAbort
        ? 'Tiempo de espera agotado al conectar con Google Drive.'
        : (err && err.message) || 'Error de conexión con Google Apps Script.'
    });
  } finally {
    clearTimeout(timeoutId);
  }
};
