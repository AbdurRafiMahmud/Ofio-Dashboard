/**
 * Vercel Serverless Function proxy between public/index.html and Google Apps Script doPost().
 * Keeps APPS_SCRIPT_WEBAPP_URL and OFIO_API_TOKEN strictly server-side.
 */
module.exports = async function handler(req, res) {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ ok: false, error: 'Method not allowed' });
  }

  var webAppUrl = process.env.APPS_SCRIPT_WEBAPP_URL;
  var apiToken = process.env.OFIO_API_TOKEN;
  if (!webAppUrl || !apiToken) {
    return res.status(500).json({
      ok: false,
      error: 'Missing APPS_SCRIPT_WEBAPP_URL or OFIO_API_TOKEN environment variables on Vercel.'
    });
  }

  try {
    var body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});
    var response = await fetch(webAppUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      redirect: 'follow',
      body: JSON.stringify({
        token: apiToken,
        fn: body.fn,
        args: Array.isArray(body.args) ? body.args : []
      })
    });

    var text = await response.text();
    var data;
    try {
      data = JSON.parse(text);
    } catch (parseErr) {
      return res.status(502).json({
        ok: false,
        error: 'Apps Script returned non-JSON response. Ensure Web App access is set to Anyone.'
      });
    }

    if (!data.ok) {
      return res.status(400).json({ ok: false, error: data.error || 'Apps Script error' });
    }
    return res.status(200).json({ ok: true, result: data.result });
  } catch (err) {
    return res.status(500).json({ ok: false, error: err && err.message ? err.message : String(err) });
  }
};
