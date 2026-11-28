// Vercel Serverless Function: meneruskan request ke Google Apps Script
// URL & API key disimpan di Environment Variables Vercel (tidak terlihat di browser)
const ALLOWED = ['getAssets','getAssetByCode','addAsset','addAssetsBulk','deleteAsset','saveOpname','getRekap'];

module.exports = async (req, res) => {
  if (req.method !== 'POST') return res.status(405).json({ ok: false, error: 'Method not allowed' });
  const url = process.env.APPS_SCRIPT_URL;
  if (!url) return res.status(500).json({ ok: false, error: 'APPS_SCRIPT_URL belum diisi di Vercel' });

  const { fn, args } = req.body || {};
  if (!ALLOWED.includes(fn)) return res.status(400).json({ ok: false, error: 'Fungsi tidak dikenal' });

  try {
    const r = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ fn, args: args || [], key: process.env.API_KEY || '' }),
      redirect: 'follow'
    });
    const text = await r.text();
    let json;
    try { json = JSON.parse(text); }
    catch (e) { return res.status(502).json({ ok: false, error: 'Apps Script tidak mengembalikan JSON. Pastikan deployment: Who has access = Anyone.' }); }
    return res.status(200).json(json);
  } catch (e) {
    return res.status(502).json({ ok: false, error: 'Gagal menghubungi Apps Script: ' + e.message });
  }
};
