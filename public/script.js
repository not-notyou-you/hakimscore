const $ = id => document.getElementById(id);
const studentIdInput = $('studentId');
const searchBtn = $('searchBtn');
const loadingArea = $('loadingArea');
const uploadArea = $('uploadArea');
const resultArea = $('resultArea');
const errorArea = $('errorArea');
const scoresList = $('scoresList');
const feedbackBadge = $('feedbackBadge');
const progressFill = $('progressFill');
const progressPercent = $('progressPercent');
const fotoInput = $('fotoInput');
const fotoLabel = $('fotoLabel');
const fotoPreview = $('fotoPreview');
const uploadBtn = $('uploadBtn');
const uploadError = $('uploadError');

const MAX_SIZE = 1024 * 1024;
const WARNA = ['#4a90e2', '#e2894a', '#5f8f6f', '#9b6bd1', '#c76e6e'];
let currentNim = '';
let chart = null;

function show(area) {
  [loadingArea, uploadArea, resultArea, errorArea].forEach(a => (a.style.display = a === area ? 'block' : 'none'));
}

function showError(msg) {
  errorArea.querySelector('.error-message').textContent = `⚠️ ${msg}`;
  show(errorArea);
}

const EKSTENSI = ['jpg', 'jpeg', 'png', 'gif', 'webp'];
let barisData = null;

// Excel dibaca langsung di browser; kolom: NIM | nama | kelas | mata_kuliah | M1..M14
async function muatData() {
  if (barisData) return barisData;
  const res = await fetch('data.xlsx', { cache: 'no-cache' });
  if (!res.ok) throw new Error('Data nilai belum tersedia.');
  const wb = XLSX.read(await res.arrayBuffer());
  barisData = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: null });
  return barisData;
}

function cariMahasiswa(rows, nim) {
  const milik = rows.filter(r => String(r.NIM).trim() === nim);
  if (!milik.length) return null;
  return {
    nama: milik[0].nama,
    kelas: milik[0].kelas,
    mataKuliah: milik.map(r => ({
      nama: r.mata_kuliah,
      minggu: Array.from({ length: 14 }, (_, i) => {
        const v = r[`M${i + 1}`];
        return v === null || v === '' || isNaN(Number(v)) ? null : Number(v);
      }),
    })),
  };
}

// Bukti dianggap ada bila bukti/NIM.<ext> bisa diambil sebagai gambar.
// Setelah unggah, deploy ulang butuh ±1 menit, jadi dicatat juga di localStorage.
async function adaBukti(nim) {
  if (localStorage.getItem(`bukti-${nim}`)) return true;
  const cek = await Promise.all(EKSTENSI.map(ext =>
    fetch(`bukti/${nim}.${ext}`, { method: 'HEAD', cache: 'no-cache' })
      .then(r => r.ok && (r.headers.get('content-type') || '').startsWith('image/'))
      .catch(() => false)));
  return cek.some(Boolean);
}

async function api(url, opts) {
  const res = await fetch(url, opts);
  const body = await res.json().catch(() => ({}));
  if (!res.ok) throw Object.assign(new Error(body.error || 'Terjadi kesalahan.'), { status: res.status });
  return body;
}

function animateNumber(el, target, duration = 5000) {
  const start = performance.now();
  const tick = now => {
    const t = Math.min((now - start) / duration, 1);
    el.textContent = Math.round(target * t);
    if (t < 1) requestAnimationFrame(tick);
  };
  requestAnimationFrame(tick);
}

const rata = arr => {
  const isi = arr.filter(v => v !== null);
  return isi.length ? isi.reduce((a, b) => a + b, 0) / isi.length : null;
};

function setFeedback(avg) {
  let msg, cls;
  if (avg === null) { msg = 'No scores yet.'; cls = 'keep'; }
  else if (avg >= 90) { msg = 'Excellent work!'; cls = 'excellent'; }
  else if (avg >= 80) { msg = 'Great job, keep it up!'; cls = 'great'; }
  else { msg = 'Keep learning and improving!'; cls = 'keep'; }
  feedbackBadge.textContent = msg;
  feedbackBadge.className = `feedback-badge ${cls}`;
}

function setProgress(p) {
  progressFill.style.width = `${p}%`;
  progressPercent.textContent = `${Math.round(p)}%`;
}

function renderChart(mataKuliah) {
  if (chart) chart.destroy();
  chart = new Chart($('weeklyChart'), {
    type: 'line',
    data: {
      labels: Array.from({ length: 14 }, (_, i) => `W${i + 1}`),
      datasets: mataKuliah.map((mk, i) => ({
        label: mk.nama,
        data: mk.minggu,
        borderColor: WARNA[i % WARNA.length],
        backgroundColor: WARNA[i % WARNA.length],
        tension: 0.3,
        pointRadius: 4,
        spanGaps: false,
      })),
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      animation: { duration: 2000 },
      scales: {
        y: { min: 0, max: 100, ticks: { stepSize: 20 }, grid: { color: 'rgba(154,167,189,0.3)' } },
        x: { grid: { display: false } },
      },
      plugins: { legend: { position: 'bottom', labels: { usePointStyle: true, font: { family: 'Inter' } } } },
    },
  });
}

function renderScores(mataKuliah) {
  scoresList.innerHTML = '';
  mataKuliah.forEach((mk, idx) => {
    const avg = rata(mk.minggu);
    const row = document.createElement('div');
    row.className = 'score-row';
    row.style.animationDelay = `${idx * 0.15}s`;
    const subject = document.createElement('span');
    subject.className = 'subject';
    subject.textContent = mk.nama;
    const count = document.createElement('span');
    count.className = 'score-count';
    count.textContent = avg === null ? '-' : '0';
    row.append(subject, count);
    scoresList.appendChild(row);
    if (avg !== null) setTimeout(() => animateNumber(count, avg), 200);
  });
}

async function tampilkanNilai() {
  show(loadingArea);
  setProgress(0);
  await new Promise(r => setTimeout(r, 1200));
  const data = cariMahasiswa(await muatData(), currentNim);
  $('studentName').textContent = data.nama;
  $('studentClass').textContent = data.kelas;
  const semua = rata(data.mataKuliah.flatMap(mk => mk.minggu));
  setFeedback(semua);
  show(resultArea);
  renderChart(data.mataKuliah);
  renderScores(data.mataKuliah);
  setTimeout(() => setProgress(semua ?? 0), 100);
}

function resetUpload() {
  fotoInput.value = '';
  fotoLabel.textContent = 'Choose photo';
  fotoPreview.style.display = 'none';
  uploadBtn.disabled = true;
  uploadError.style.display = 'none';
}

async function performSearch() {
  const nim = studentIdInput.value.trim();
  if (!nim) return showError('Masukkan NIM.');
  if (!/^\d+$/.test(nim)) return showError('NIM harus angka.');
  currentNim = nim;
  try {
    if (!cariMahasiswa(await muatData(), nim)) return showError('NIM tidak ditemukan.');
    if (await adaBukti(nim)) return await tampilkanNilai();
    resetUpload();
    show(uploadArea);
  } catch (e) {
    showError(e.message);
  }
}

function uploadErr(msg) {
  uploadError.textContent = `⚠️ ${msg}`;
  uploadError.style.display = 'block';
}

fotoInput.addEventListener('change', () => {
  const f = fotoInput.files[0];
  uploadError.style.display = 'none';
  uploadBtn.disabled = true;
  fotoPreview.style.display = 'none';
  if (!f) return;
  fotoLabel.textContent = f.name;
  if (!f.type.startsWith('image/')) return uploadErr('File harus berupa gambar.');
  if (f.size >= MAX_SIZE) return uploadErr('Ukuran foto harus kurang dari 1 MB.');
  fotoPreview.src = URL.createObjectURL(f);
  fotoPreview.style.display = 'block';
  uploadBtn.disabled = false;
});

uploadBtn.addEventListener('click', async () => {
  const fd = new FormData();
  fd.append('foto', fotoInput.files[0]);
  uploadBtn.disabled = true;
  uploadBtn.textContent = 'Uploading...';
  try {
    await api(`/api/bukti/${currentNim}`, { method: 'POST', body: fd });
    localStorage.setItem(`bukti-${currentNim}`, '1');
    await tampilkanNilai();
  } catch (e) {
    uploadErr(e.message);
    uploadBtn.disabled = false;
  } finally {
    uploadBtn.textContent = 'Upload';
  }
});

searchBtn.addEventListener('click', performSearch);
studentIdInput.addEventListener('keydown', e => { if (e.key === 'Enter') performSearch(); });
