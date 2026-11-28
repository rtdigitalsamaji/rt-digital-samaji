/**
 * Cloudflare Pages Function  ->  https://DOMAIN-ANDA/api
 *
 * Meneruskan panggilan dari situs/APK ke Web App Google Apps Script.
 * Keuntungan: tidak ada masalah CORS, URL Apps Script tersembunyi (tidak ada di kode publik),
 * dan bila URL Apps Script berubah cukup ubah variabel GAS_URL di Cloudflare (tanpa rilis ulang APK).
 *
 * Variabel lingkungan (Cloudflare Pages > Settings > Variables and Secrets):
 *   GAS_URL     (wajib)    URL Web App Apps Script yang berakhiran /exec
 *   API_SECRET  (opsional) kunci rahasia; harus sama dengan Script Property API_SECRET di Apps Script
 */
const MAX_BYTES = 14 * 1024 * 1024; // batas ukuran permintaan (unggah foto/PDF maks 10MB + overhead)

const JSON_HEADERS = {
  'Content-Type': 'application/json; charset=utf-8',
  'Cache-Control': 'no-store',
};

function reply(obj, status) {
  return new Response(JSON.stringify(obj), { status: status || 200, headers: JSON_HEADERS });
}

export async function onRequestGet({ env }) {
  return reply({ ok: true, service: 'rt-digital-api', gasConfigured: !!env.GAS_URL });
}

export async function onRequestPost({ request, env }) {
  if (!env.GAS_URL) return reply({ ok: false, error: 'GAS_URL belum diatur di Cloudflare Pages (Settings > Variables).' }, 500);

  const len = Number(request.headers.get('content-length') || 0);
  if (len > MAX_BYTES) return reply({ ok: false, error: 'Ukuran data terlalu besar.' }, 413);

  let text;
  try { text = await request.text(); } catch (e) { return reply({ ok: false, error: 'Permintaan tidak terbaca.' }, 400); }
  if (text.length > MAX_BYTES) return reply({ ok: false, error: 'Ukuran data terlalu besar.' }, 413);

  let payload;
  try { payload = JSON.parse(text); } catch (e) { return reply({ ok: false, error: 'Format permintaan tidak valid.' }, 400); }
  if (!payload || typeof payload.fn !== 'string') return reply({ ok: false, error: 'Format permintaan tidak valid.' }, 400);
  if (env.API_SECRET) payload.k = env.API_SECRET;

  try {
    // Apps Script menjawab POST dengan redirect 302 ke googleusercontent; fetch mengikutinya (sebagai GET) otomatis.
    const upstream = await fetch(env.GAS_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload),
      redirect: 'follow',
    });
    const body = await upstream.text();
    return new Response(body, { status: 200, headers: JSON_HEADERS });
  } catch (e) {
    return reply({ ok: false, error: 'Server Apps Script tidak dapat dihubungi. Coba lagi sebentar.' }, 502);
  }
}
