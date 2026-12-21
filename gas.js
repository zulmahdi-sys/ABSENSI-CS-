'use strict';

const DEFAULT_GAS_WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbzZtsU4kanw7cwjv_X0RdI6R_v3ZSu_mc0eOazPM9f-jRH0TTqRBfzjkczR1tvyoPXS/exec';

module.exports = async function (req, res) {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ error: 'Metode tidak diizinkan.' });
  }

  const origin = req.headers.origin;
  if (origin) {
    try {
      if (new URL(origin).host !== req.headers.host) {
        return res.status(403).json({ error: 'Permintaan lintas origin ditolak.' });
      }
    } catch (error) {
      return res.status(403).json({ error: 'Origin permintaan tidak valid.' });
    }
  }

  const endpoint = process.env.GAS_WEB_APP_URL || DEFAULT_GAS_WEB_APP_URL;

  let endpointUrl;
  try {
    endpointUrl = new URL(endpoint);
  } catch (error) {
    return res.status(500).json({ error: 'GAS_WEB_APP_URL tidak valid.' });
  }
  const isStandardWebAppPath = /^\/macros\/s\/[A-Za-z0-9_-]+\/exec\/?$/.test(endpointUrl.pathname);
  const isDomainScopedWebAppPath = /^\/a\/macros\/[A-Za-z0-9.-]+\/s\/[A-Za-z0-9_-]+\/exec\/?$/.test(endpointUrl.pathname);
  if (endpointUrl.protocol !== 'https:' ||
    endpointUrl.hostname !== 'script.google.com' ||
    (!isStandardWebAppPath && !isDomainScopedWebAppPath)) {
    return res.status(500).json({ error: 'GAS_WEB_APP_URL harus berupa URL Web App Google Apps Script.' });
  }

  let body = req.body;
  if (typeof body === 'string') {
    try {
      body = JSON.parse(body);
    } catch (error) {
      return res.status(400).json({ error: 'JSON permintaan tidak valid.' });
    }
  }
  if (!body || typeof body.method !== 'string' || !Array.isArray(body.args) || body.args.length > 8) {
    return res.status(400).json({ error: 'Format permintaan tidak valid.' });
  }

  try {
    const upstream = await fetch(endpointUrl.toString(), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        method: body.method,
        args: body.args,
        sessionToken: typeof body.sessionToken === 'string' ? body.sessionToken : ''
      })
    });
    const text = await upstream.text();
    let payload;
    try {
      payload = JSON.parse(text);
    } catch (error) {
      console.error('Apps Script returned a non-JSON response:', upstream.status, upstream.headers.get('content-type'));
      const missingDeployment = /the page could not be found|page not found|script is not available/i.test(text);
      const missingDoPost = /fungsi skrip tidak ditemukan:\s*doPost/i.test(text);
      return res.status(502).json({
        error: missingDoPost
          ? 'Versi Apps Script pada URL ini belum memiliki doPost. Simpan Code.gs terbaru lalu terbitkan versi deployment baru.'
          : missingDeployment
            ? 'Web App Apps Script tidak ditemukan. Periksa GAS_WEB_APP_URL dan deploy ulang Apps Script sebagai Web App.'
            : 'Apps Script mengembalikan respons non-JSON. Periksa URL dan akses deployment Web App.'
      });
    }

    if (!upstream.ok || !payload.ok) {
      const status = payload.status >= 400 && payload.status <= 599 ? payload.status : 502;
      return res.status(status).json({ error: payload.error || 'Permintaan ke Apps Script gagal.' });
    }
    return res.status(200).json({ result: payload.result });
  } catch (error) {
    console.error('Apps Script proxy error:', error);
    return res.status(502).json({ error: 'Tidak dapat terhubung ke Apps Script.' });
  }
};
