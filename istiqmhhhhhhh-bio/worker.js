const HTML_SOURCE_URL = 'https://raw.githubusercontent.com/istiqmhhhhhhh-pixel/landing-um-2027/main/istiqmhhhhhhh-bio/index.html?v=20261224-2';

const JSON_HEADERS = {
  'Content-Type': 'application/json; charset=UTF-8',
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type',
};

function json(data, status = 200) {
  return new Response(JSON.stringify(data), { status, headers: JSON_HEADERS });
}

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);

    if (url.pathname === '/api/minsi') {
      if (request.method === 'OPTIONS') {
        return new Response(null, { status: 204, headers: JSON_HEADERS });
      }
      if (request.method !== 'POST') {
        return json({ error: 'Method not allowed' }, 405);
      }
      if (!env.MINSI_API_KEY) {
        return json({ error: 'Minsi API key is not configured' }, 500);
      }
      let payload = {};
      try {
        payload = await request.json();
      } catch (err) {
        return json({ error: 'Invalid JSON' }, 400);
      }
      if (!Array.isArray(payload.messages) || payload.messages.length === 0) {
        return json({ error: 'messages array is required' }, 400);
      }
      const upstream = await fetch('https://api.nusagate.com/v1/chat/completions', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${env.MINSI_API_KEY}`,
        },
        body: JSON.stringify({
          model: payload.model || 'gpt-6-luna',
          messages: payload.messages,
          temperature: typeof payload.temperature === 'number' ? payload.temperature : 0.4,
          max_tokens: typeof payload.max_tokens === 'number' ? payload.max_tokens : 210,
        }),
      });
      const text = await upstream.text();
      return new Response(text, { status: upstream.status, headers: JSON_HEADERS });
    }

    if (url.pathname === '/api/submissions') {
      if (request.method === 'OPTIONS') {
        return new Response(null, { status: 204, headers: JSON_HEADERS });
      }

      if (request.method === 'GET') {
        const { results } = await env.DB.prepare(
          'SELECT id, created_at, nama, ig, wa, peran, waktu, kapasitas, pilar, target, kondisi, alasan, done FROM submissions ORDER BY id DESC'
        ).all();
        const { results: zoomRes } = await env.DB.prepare(
          'SELECT id, created_at, nama, phone, email, level, fokus, kendala FROM zoom_registrations ORDER BY id DESC'
        ).all();
        const cfg = await env.DB.prepare(
          "SELECT value FROM admin_config WHERE key = 'videoBedahUrl'"
        ).first();
        const items = (results || []).map((r) => ({
          id: Number(r.id),
          createdAt: r.created_at || '',
          nama: r.nama || '',
          ig: r.ig || '',
          wa: r.wa || '-',
          peran: r.peran || '',
          waktu: r.waktu || '',
          kapasitas: r.kapasitas || '',
          pilar: r.pilar || '',
          target: r.target || '',
          kondisi: r.kondisi || '',
          alasan: r.alasan || '-',
          done: Boolean(r.done),
        }));
        const zoomItems = (zoomRes || []).map((z) => ({
          id: Number(z.id),
          createdAt: z.created_at || '',
          nama: z.nama || '',
          phone: z.phone || '',
          email: z.email || '',
          level: z.level || '',
          fokus: z.fokus || '',
          kendala: z.kendala || '-',
        }));
        return json({ status: 'success', items, zoomItems, videoUrl: cfg?.value || '' });
      }

      if (request.method === 'POST') {
        let payload = {};
        try {
          payload = await request.json();
        } catch (err) {
          return json({ status: 'error', message: 'Invalid JSON' }, 400);
        }

        const action = payload.action || 'create';

        if (action === 'create' && payload.record) {
          const rec = payload.record;
          await env.DB.prepare(
            `INSERT INTO submissions (id, created_at, nama, ig, wa, peran, waktu, kapasitas, pilar, target, kondisi, alasan, done)
             VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
          ).bind(
            Number(rec.id || Date.now()),
            String(rec.createdAt || ''),
            String(rec.nama || ''),
            String(rec.ig || ''),
            String(rec.wa || '-'),
            String(rec.peran || ''),
            String(rec.waktu || ''),
            String(rec.kapasitas || ''),
            String(rec.pilar || ''),
            String(rec.target || ''),
            String(rec.kondisi || ''),
            String(rec.alasan || '-'),
            rec.done ? 1 : 0
          ).run();
          return json({ status: 'success' });
        }

        if (action === 'zoomCreate' && payload.record) {
          const z = payload.record;
          await env.DB.prepare(
            `INSERT INTO zoom_registrations (id, created_at, nama, phone, email, level, fokus, kendala)
             VALUES (?, ?, ?, ?, ?, ?, ?, ?)`
          ).bind(
            Number(z.id || Date.now()),
            String(z.createdAt || ''),
            String(z.nama || ''),
            String(z.phone || ''),
            String(z.email || ''),
            String(z.level || ''),
            String(z.fokus || ''),
            String(z.kendala || '-')
          ).run();
          return json({ status: 'success' });
        }

        if (action === 'zoomDelete') {
          await env.DB.prepare('DELETE FROM zoom_registrations WHERE id = ?')
            .bind(Number(payload.id))
            .run();
          return json({ status: 'success' });
        }

        if (action === 'toggle') {
          await env.DB.prepare('UPDATE submissions SET done = ? WHERE id = ?')
            .bind(payload.done ? 1 : 0, Number(payload.id))
            .run();
          return json({ status: 'success' });
        }

        if (action === 'delete') {
          await env.DB.prepare('DELETE FROM submissions WHERE id = ?')
            .bind(Number(payload.id))
            .run();
          return json({ status: 'success' });
        }

        if (action === 'clear') {
          await env.DB.prepare('DELETE FROM submissions').run();
          return json({ status: 'success' });
        }

        if (action === 'saveVideoUrl') {
          await env.DB.prepare(
            `INSERT INTO admin_config (key, value) VALUES ('videoBedahUrl', ?)
             ON CONFLICT(key) DO UPDATE SET value = excluded.value`
          ).bind(String(payload.videoUrl || '')).run();
          return json({ status: 'success' });
        }

        return json({ status: 'error', message: 'Unknown action' }, 400);
      }

      return json({ status: 'error', message: 'Method not allowed' }, 405);
    }

    const cache = caches.default;
    const cacheKey = new Request(HTML_SOURCE_URL, { method: 'GET' });
    let cached = await cache.match(cacheKey);
    if (!cached) {
      const upstream = await fetch(HTML_SOURCE_URL);
      if (!upstream.ok) {
        return new Response('Gagal memuat halaman.', { status: 502 });
      }
      const html = await upstream.text();
      cached = new Response(html, {
        headers: {
          'Content-Type': 'text/html; charset=UTF-8',
          'Cache-Control': 'public, max-age=60',
        },
      });
      ctx.waitUntil(cache.put(cacheKey, cached.clone()));
    }
    return cached;
  },
};
