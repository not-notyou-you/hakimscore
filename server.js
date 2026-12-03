// Server HakimScore: membaca data.xlsx, mengelola foto bukti di folder "bukti".
const path = require('path');
const fs = require('fs');
const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');

const PORT = process.env.PORT || 3000;
const DATA_FILE = path.join(__dirname, 'data.xlsx');
const BUKTI_DIR = path.join(__dirname, 'bukti');
const MAX_SIZE = 1024 * 1024; // 1 MB
const JUMLAH_MINGGU = 14;

// Ekstensi disimpan menurut isi file (magic bytes), bukan nama aslinya.
const JENIS_GAMBAR = [
  { ext: 'jpg', cek: b => b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff },
  { ext: 'png', cek: b => b.slice(0, 8).equals(Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])) },
  { ext: 'gif', cek: b => b.slice(0, 4).toString('ascii') === 'GIF8' },
  { ext: 'webp', cek: b => b.slice(0, 4).toString('ascii') === 'RIFF' && b.slice(8, 12).toString('ascii') === 'WEBP' },
  { ext: 'bmp', cek: b => b[0] === 0x42 && b[1] === 0x4d },
  { ext: 'heic', cek: b => b.slice(4, 8).toString('ascii') === 'ftyp' && /^(heic|heix|mif1|msf1|avif)/.test(b.slice(8, 12).toString('ascii')) },
];
const EKSTENSI = new Set(JENIS_GAMBAR.map(j => j.ext).concat(['jpeg']));

fs.mkdirSync(BUKTI_DIR, { recursive: true });

const nimValid = nim => /^\d{1,20}$/.test(nim);

function cariBukti(nim) {
  return fs.readdirSync(BUKTI_DIR).filter(f => {
    const { name, ext } = path.parse(f);
    return name === nim && EKSTENSI.has(ext.slice(1).toLowerCase());
  });
}

// Dibaca ulang setiap permintaan, jadi cukup timpa data.xlsx tanpa restart.
function bacaNilai(nim) {
  const wb = XLSX.readFile(DATA_FILE);
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: null });
  const milik = rows.filter(r => String(r.NIM).trim() === nim);
  if (!milik.length) return null;
  return {
    nim,
    nama: milik[0].nama,
    kelas: milik[0].kelas,
    mataKuliah: milik.map(r => ({
      nama: r.mata_kuliah,
      minggu: Array.from({ length: JUMLAH_MINGGU }, (_, i) => {
        const v = r[`M${i + 1}`];
        return v === null || v === '' || isNaN(Number(v)) ? null : Number(v);
      }),
    })),
  };
}

const app = express();
app.use(express.static(path.join(__dirname, 'public')));

app.get('/api/status/:nim', (req, res) => {
  const { nim } = req.params;
  if (!nimValid(nim)) return res.status(400).json({ error: 'NIM harus angka.' });
  if (!bacaNilai(nim)) return res.status(404).json({ error: 'NIM tidak ditemukan.' });
  res.json({ bukti: cariBukti(nim).length > 0 });
});

app.get('/api/nilai/:nim', (req, res) => {
  const { nim } = req.params;
  if (!nimValid(nim)) return res.status(400).json({ error: 'NIM harus angka.' });
  const data = bacaNilai(nim);
  if (!data) return res.status(404).json({ error: 'NIM tidak ditemukan.' });
  if (!cariBukti(nim).length) return res.status(403).json({ error: 'Unggah foto bukti terlebih dahulu.' });
  res.json(data);
});

const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: MAX_SIZE, files: 1 } });

app.post('/api/bukti/:nim', (req, res) => {
  upload.single('foto')(req, res, err => {
    const { nim } = req.params;
    if (err) {
      const pesan = err.code === 'LIMIT_FILE_SIZE' ? 'Ukuran foto harus kurang dari 1 MB.' : 'Gagal mengunggah foto.';
      return res.status(400).json({ error: pesan });
    }
    if (!nimValid(nim)) return res.status(400).json({ error: 'NIM harus angka.' });
    if (!bacaNilai(nim)) return res.status(404).json({ error: 'NIM tidak ditemukan.' });
    if (!req.file) return res.status(400).json({ error: 'Pilih foto terlebih dahulu.' });
    const jenis = JENIS_GAMBAR.find(j => j.cek(req.file.buffer));
    if (!jenis) return res.status(400).json({ error: 'File harus berupa gambar.' });

    cariBukti(nim).forEach(f => fs.unlinkSync(path.join(BUKTI_DIR, f)));
    fs.writeFileSync(path.join(BUKTI_DIR, `${nim}.${jenis.ext}`), req.file.buffer);
    res.json({ ok: true });
  });
});

app.listen(PORT, () => console.log(`HakimScore berjalan di http://localhost:${PORT}`));
