// Worker HakimScore: file statis dilayani dari public/; satu-satunya API adalah unggah bukti.
// Foto di-commit ke public/bukti/NIM.<ext> di repo GitHub, lalu Workers Builds men-deploy ulang.

const MAX_SIZE = 1024 * 1024; // 1 MB
const BUKTI_PATH = 'public/bukti';

const JENIS_GAMBAR = [
  { ext: 'jpg', cek: b => b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff },
  { ext: 'png', cek: b => b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47 },
  { ext: 'gif', cek: b => teks(b, 0, 4) === 'GIF8' },
  { ext: 'webp', cek: b => teks(b, 0, 4) === 'RIFF' && teks(b, 8, 12) === 'WEBP' },
];
const teks = (b, a, z) => String.fromCharCode(...b.slice(a, z));

const json = (data, status = 200) =>
  new Response(JSON.stringify(data), { status, headers: { 'content-type': 'application/json' } });

function base64(bytes) {
  let s = '';
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(s);
}

async function github(env, path, init = {}) {
  return fetch(`https://api.github.com/repos/${env.GITHUB_REPO}/contents/${path}`, {
    ...init,
    headers: {
      authorization: `Bearer ${String(env.GITHUB_TOKEN || '').trim().replace(/^["']|["']$/g, '')}`,
      accept: 'application/vnd.github+json',
      'user-agent': 'hakimscore-worker',
      ...(init.body ? { 'content-type': 'application/json' } : {}),
    },
  });
}

async function simpanBukti(env, nim, ext, bytes) {
  const branch = env.GITHUB_BRANCH || 'main';
  const res = await github(env, `${BUKTI_PATH}?ref=${branch}`);
  const isi = res.ok ? await res.json() : [];
  const lama = isi.filter(f => f.name.replace(/\.[^.]+$/, '') === nim);
  const nama = `${nim}.${ext}`;

  // Hapus bukti lama dengan ekstensi berbeda.
  for (const f of lama.filter(f => f.name !== nama)) {
    await github(env, f.path, {
      method: 'DELETE',
      body: JSON.stringify({ message: `bukti: hapus ${f.name}`, sha: f.sha, branch }),
    });
  }

  const sama = lama.find(f => f.name === nama);
  const put = await github(env, `${BUKTI_PATH}/${nama}`, {
    method: 'PUT',
    body: JSON.stringify({ message: `bukti: ${nama}`, content: base64(bytes), branch, ...(sama ? { sha: sama.sha } : {}) }),
  });
  if (!put.ok) throw Object.assign(new Error(`GitHub ${put.status}: ${await put.text()}`), { status: put.status });
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const m = url.pathname.match(/^\/api\/bukti\/(\d{1,20})$/);
    if (!m) return env.ASSETS.fetch(request);
    if (request.method !== 'POST') return json({ error: 'Method not allowed.' }, 405);

    const nim = m[1];
    let file;
    try {
      file = (await request.formData()).get('foto');
    } catch {
      return json({ error: 'Could not read the upload.' }, 400);
    }
    if (!file || typeof file === 'string') return json({ error: 'Please choose a photo first.' }, 400);
    if (file.size >= MAX_SIZE) return json({ error: 'Photo must be smaller than 1 MB.' }, 400);

    const bytes = new Uint8Array(await file.arrayBuffer());
    const jenis = JENIS_GAMBAR.find(j => j.cek(bytes));
    if (!jenis) return json({ error: 'File must be an image (JPG, PNG, GIF, or WebP).' }, 400);

    try {
      await simpanBukti(env, nim, jenis.ext, bytes);
    } catch (e) {
      // Token shape only (kind + length), never its value.
      const t = String(env.GITHUB_TOKEN || '');
      const kind = /^github_pat_/.test(t.trim()) ? 'fine-grained' : /^gh[pousr]_/.test(t.trim()) ? 'classic' : 'unknown';
      console.log(`UPLOAD_FAIL token=${kind} len=${t.length} trimmed=${t.trim().length} nim=${nim} ${String(e.message).replace(/\s+/g, ' ').slice(0, 500)}`);
      const hint = env.GITHUB_TOKEN ? `GitHub ${e.status ?? 'error'}` : 'GITHUB_TOKEN missing';
      return json({ error: `Could not save the photo, please try again. (${hint})` }, 502);
    }
    return json({ ok: true });
  },
};
