// Penghubung Vercel -> Google Apps Script
module.exports = async (req, res) => {
  const url = process.env.APPS_SCRIPT_URL || '';
  const siap = url.startsWith('https://script.google.com/');
  if (req.method !== 'POST') return res.status(200).json({ siap });
  if (!siap) return res.status(200).json({ ok: false, message: 'APPS_SCRIPT_URL belum diisi di Vercel.' });
  try {
    const body = typeof req.body === 'string' ? req.body : JSON.stringify(req.body);
    const r = await fetch(url, { method: 'POST', body });
    res.status(200).json(await r.json());
  } catch (e) {
    res.status(200).json({ ok: false, message: 'Apps Script tidak merespons. Periksa deployment (akses: Anyone).' });
  }
};
