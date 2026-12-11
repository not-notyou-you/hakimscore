const $ = id => document.getElementById(id);
const studentIdInput = $('studentId');
const loadingArea = $('loadingArea');
const uploadArea = $('uploadArea');
const resultArea = $('resultArea');
const errorArea = $('errorArea');
const scoresList = $('scoresList');
const feedbackBadge = $('feedbackBadge');
const progressFill = $('progressFill');
const progressPercent = $('progressPercent');
const progressTrack = $('progressTrack');
const fotoInput = $('fotoInput');
const cameraInput = $('cameraInput');
const fotoLabel = $('fotoLabel');
const fotoPreview = $('fotoPreview');
const uploadBtn = $('uploadBtn');
const uploadError = $('uploadError');

const WEEKS = 14;
Chart.defaults.font.family = "'Inter', sans-serif";
const MAX_SIZE = 1024 * 1024;
const COLORS = ['#2f6fc0', '#c0612a', '#3f7552', '#7a4cb3', '#a8484b'];
const EMPTY_COLOR = '#d64545';
const EXTENSIONS = ['jpg', 'jpeg', 'png', 'gif', 'webp'];
let currentNim = '';
let selectedFile = null;
let rows = null;
let chart = null;

/* ---------- data ---------- */

// Columns: NIM | nama | kelas | mata_kuliah | M1..M14
async function loadData() {
  if (rows) return rows;
  const res = await fetch('data.xlsx', { cache: 'no-cache' });
  if (!res.ok) throw new Error('Score data is not available yet.');
  const wb = XLSX.read(await res.arrayBuffer());
  rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: null });
  return rows;
}

function findStudent(data, nim) {
  const key = s => String(s).trim().replace(/^0+/, '');
  const own = data.filter(r => key(r.NIM) === key(nim));
  if (!own.length) return null;
  return {
    name: own[0].nama,
    className: own[0].kelas,
    courses: own.map(r => ({
      name: r.mata_kuliah,
      weeks: Array.from({ length: WEEKS }, (_, i) => {
        const v = r[`M${i + 1}`];
        return v === null || v === '' || isNaN(Number(v)) ? null : Number(v);
      }),
    })),
  };
}

// Proof exists if bukti/NIM.<ext> loads as an image. Redeploy after upload takes ~1 min,
// so a successful upload is also remembered in localStorage.
async function hasProof(nim) {
  if (localStorage.getItem(`bukti-${nim}`)) return true;
  const checks = await Promise.all(EXTENSIONS.map(ext =>
    fetch(`bukti/${nim}.${ext}`, { method: 'HEAD', cache: 'no-cache' })
      .then(r => r.ok && (r.headers.get('content-type') || '').startsWith('image/'))
      .catch(() => false)));
  return checks.some(Boolean);
}

/* ---------- ui helpers ---------- */

const WIDE = matchMedia('(min-width: 900px) and (min-height: 560px)');
const REDUCED = matchMedia('(prefers-reduced-motion: reduce)');
const NARROW = matchMedia('(max-width: 599px)');
const FLIP_ELEMENTS = ['.neumorph-header', '.search-card'].map(s => document.querySelector(s));

// FLIP: measure positions, switch layout, then animate each element from its old spot to the new one.
function show(area) {
  const toResult = area === resultArea;
  const changing = toResult !== document.body.classList.contains('has-result');
  const animate = changing && WIDE.matches && !REDUCED.matches;
  const first = animate ? FLIP_ELEMENTS.map(el => el.getBoundingClientRect()) : null;

  [loadingArea, uploadArea, resultArea, errorArea].forEach(a => (a.style.display = a === area ? 'block' : 'none'));
  document.body.classList.toggle('has-result', toResult);

  if (!animate) return;
  FLIP_ELEMENTS.forEach((el, i) => {
    const a = first[i];
    const b = el.getBoundingClientRect();
    // Center-to-center movement; the header also scales uniformly so the title size glides
    // instead of snapping (uniform scale keeps text undistorted).
    const scale = el.classList.contains('neumorph-header') ? a.height / b.height : 1;
    const dx = a.left + a.width / 2 - (b.left + b.width / 2);
    const dy = a.top + a.height / 2 - (b.top + b.height / 2);
    if (!dx && !dy && scale === 1) return;
    el.animate(
      [
        { transformOrigin: 'center', transform: `translate(${dx}px, ${dy}px) scale(${scale})` },
        { transformOrigin: 'center', transform: 'none' },
      ],
      { duration: 1100, easing: 'cubic-bezier(0.45, 0, 0.15, 1)' },
    );
  });
}

function showError(msg) {
  errorArea.querySelector('.error-message').textContent = `⚠️ ${msg}`;
  show(errorArea);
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

const average = arr => {
  const filled = arr.filter(v => v !== null);
  return filled.length ? filled.reduce((a, b) => a + b, 0) / filled.length : null;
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
  progressTrack.setAttribute('aria-valuenow', Math.round(p));
}

/* ---------- chart ---------- */

// Red band behind weeks where no course has a score yet.
const emptyWeeksPlugin = {
  id: 'emptyWeeks',
  beforeDatasetsDraw(c) {
    const { ctx, chartArea: area, scales: { x } } = c;
    const empty = c.$emptyWeeks || [];
    if (!empty.length) return;
    const half = (x.getPixelForValue(1) - x.getPixelForValue(0)) / 2;
    ctx.save();
    ctx.fillStyle = 'rgba(214, 69, 69, 0.12)';
    empty.forEach(i => {
      const cx = x.getPixelForValue(i);
      const left = Math.max(cx - half, area.left);
      const right = Math.min(cx + half, area.right);
      ctx.fillRect(left, area.top, right - left, area.bottom - area.top);
    });
    ctx.restore();
  },
};

// Dashed reference lines at the feedback thresholds (80, 90).
const thresholdPlugin = {
  id: 'thresholds',
  beforeDatasetsDraw(c) {
    if (!c.$hasValues) return; // no reference lines on an empty chart
    const { ctx, chartArea: area, scales: { y } } = c;
    ctx.save();
    ctx.setLineDash([4, 4]);
    ctx.lineWidth = 1;
    ctx.font = '600 10px Inter, sans-serif';
    ctx.textAlign = 'right';
    [[90, '#2f6fc0'], [80, '#3f7552']].forEach(([v, color]) => {
      if (v < y.min || v > y.max) return;
      const py = y.getPixelForValue(v);
      ctx.strokeStyle = color;
      ctx.beginPath();
      ctx.moveTo(area.left, py);
      ctx.lineTo(area.right, py);
      ctx.stroke();
      ctx.fillStyle = color;
      ctx.fillText(v, area.right - 2, py - 3);
    });
    ctx.restore();
  },
};

// Value label above every point, so scores are readable without hover on phones.
const valueLabelPlugin = {
  id: 'valueLabels',
  afterDatasetsDraw(c) {
    const { ctx } = c;
    ctx.save();
    ctx.font = '700 11px Inter, sans-serif';
    ctx.textAlign = 'center';
    c.data.datasets.forEach((ds, di) => {
      const meta = c.getDatasetMeta(di);
      if (meta.hidden) return;
      meta.data.forEach((pt, i) => {
        const v = ds.data[i];
        if (v === null) return;
        ctx.fillStyle = ds.borderColor;
        // Alternate above/below so labels of two close lines don't overlap.
        const below = di % 2 === 1;
        const step = Math.floor(di / 2) * 12;
        ctx.textBaseline = below ? 'top' : 'alphabetic';
        ctx.fillText(v, pt.x, below ? pt.y + 9 + step : pt.y - 9 - step);
      });
    });
    ctx.restore();
  },
};

// Left-to-right reveal: lines, area fill and labels are clipped to a growing rectangle.
// Must be the last plugin so its restore runs after the value labels are drawn.
const revealPlugin = {
  id: 'reveal',
  beforeDatasetsDraw(c) {
    const p = c.$reveal ?? 1;
    const { ctx, chartArea: area } = c;
    ctx.save();
    ctx.beginPath();
    ctx.rect(0, 0, area.left + (area.right - area.left) * p + 12, c.height);
    ctx.clip();
  },
  afterDatasetsDraw(c) { c.ctx.restore(); },
};

const easeInOut = t => (t < 0.5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2);

function startReveal(c, delay, duration) {
  c.$reveal = 0;
  c.draw();
  const t0 = performance.now() + delay;
  const step = now => {
    if (chart !== c) return; // chart was replaced
    const t = Math.min(Math.max((now - t0) / duration, 0), 1);
    c.$reveal = easeInOut(t);
    c.draw();
    if (t < 1) requestAnimationFrame(step);
  };
  requestAnimationFrame(step);
}

function areaGradient(color) {
  return ctx => {
    const { chart: c } = ctx;
    if (!c.chartArea) return 'transparent';
    const g = c.ctx.createLinearGradient(0, c.chartArea.top, 0, c.chartArea.bottom);
    g.addColorStop(0, color + '2e');
    g.addColorStop(0.7, color + '08');
    g.addColorStop(1, color + '00');
    return g;
  };
}

function renderChart(courses) {
  const empty = [...Array(WEEKS).keys()].filter(i => courses.every(c => c.weeks[i] === null));
  const values = courses.flatMap(c => c.weeks).filter(v => v !== null);
  const low = values.length ? Math.min(...values) : 60;
  const yMin = Math.max(0, Math.min(50, Math.floor((low - 10) / 10) * 10));

  if (chart) chart.destroy();
  chart = new Chart($('weeklyChart'), {
    type: 'line',
    data: {
      labels: Array.from({ length: WEEKS }, (_, i) => `W${i + 1}`),
      datasets: courses.map((c, i) => {
        const color = COLORS[i % COLORS.length];
        return {
          label: c.name,
          data: c.weeks,
          borderColor: color,
          backgroundColor: areaGradient(color),
          fill: 'start',
          borderWidth: 3,
          cubicInterpolationMode: 'monotone',
          pointRadius: 4.5,
          pointHoverRadius: 8,
          pointBorderWidth: 2.5,
          pointBackgroundColor: '#e0e5ec',
          pointBorderColor: color,
          pointHoverBackgroundColor: color,
          pointHoverBorderColor: '#ffffff',
          spanGaps: true,
          // Segments crossing an empty week are drawn as a dashed red line.
          segment: {
            borderColor: ctx => (ctx.p0.skip || ctx.p1.skip ? EMPTY_COLOR : undefined),
            borderDash: ctx => (ctx.p0.skip || ctx.p1.skip ? [6, 4] : undefined),
          },
        };
      }),
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      animation: false,
      layout: { padding: { top: 6 + Math.ceil(courses.length / 2) * 12 } },
      interaction: { mode: 'index', intersect: false },
      scales: {
        y: {
          min: yMin, max: 100, border: { display: false },
          ticks: { stepSize: 10, color: '#3d5068', padding: 8 },
          grid: { color: 'rgba(120,135,160,0.18)', drawTicks: false },
        },
        x: {
          border: { display: false },
          grid: { display: false },
          // Narrow screens: upright week numbers with an axis title instead of rotated "W1".
          ticks: { color: '#3d5068', padding: 6, maxRotation: 0, autoSkip: false, callback: (v, i) => (NARROW.matches ? i + 1 : `W${i + 1}`) },
          title: { display: NARROW.matches, text: 'Week', color: '#3d5068', font: { weight: '600', size: 11 } },
        },
      },
      plugins: {
        legend: {
          display: courses.length > 1, // a single course is already named in its score card
          position: 'bottom',
          labels: { usePointStyle: true, pointStyle: 'circle', boxWidth: 8, boxHeight: 8, padding: 18, color: '#2c3e50', font: { weight: '600' } },
        },
        tooltip: {
          backgroundColor: 'rgba(30, 42, 58, 0.92)',
          titleFont: { weight: '700' },
          bodyFont: { weight: '500' },
          padding: 12,
          cornerRadius: 12,
          boxPadding: 6,
          usePointStyle: true,
          callbacks: { label: ctx => ` ${ctx.dataset.label}: ${ctx.raw ?? 'no score yet'}` },
        },
      },
    },
    plugins: [emptyWeeksPlugin, thresholdPlugin, valueLabelPlugin, revealPlugin],
  });
  chart.$emptyWeeks = empty;
  chart.$hasValues = values.length > 0;
  // Wait for the chart card's entrance on wide screens before drawing the lines.
  if (REDUCED.matches) chart.draw();
  else startReveal(chart, WIDE.matches ? 1100 : 300, 1800);
}

function renderScores(courses) {
  scoresList.innerHTML = '';
  courses.forEach((c, idx) => {
    const avg = average(c.weeks);
    const row = document.createElement('div');
    row.className = 'score-row';
    row.style.animationDelay = `${0.65 + idx * 0.12}s`;
    const subject = document.createElement('span');
    subject.className = 'subject';
    subject.textContent = c.name;
    const count = document.createElement('span');
    count.className = 'score-count';
    count.textContent = avg === null ? '-' : '0';
    count.setAttribute('aria-label', avg === null ? 'no score yet' : `average ${Math.round(avg)}`);
    row.append(subject, count);
    scoresList.appendChild(row);
    if (avg !== null) setTimeout(() => animateNumber(count, avg), 200);
  });
}

/* ---------- flow ---------- */

async function showScores() {
  show(loadingArea);
  setProgress(0);
  await new Promise(r => setTimeout(r, 1200));
  const data = findStudent(await loadData(), currentNim);
  // Hide courses with no scores at all (unless every course is still empty).
  const scored = data.courses.filter(c => c.weeks.some(v => v !== null));
  if (scored.length) data.courses = scored;
  $('studentName').textContent = data.name;
  $('studentClass').textContent = data.className;
  const overall = average(data.courses.flatMap(c => c.weeks));
  setFeedback(overall);
  show(resultArea);
  renderChart(data.courses);
  renderScores(data.courses);
  setTimeout(() => setProgress(overall ?? 0), 100);
}

function resetUpload() {
  fotoInput.value = '';
  cameraInput.value = '';
  selectedFile = null;
  fotoLabel.textContent = '';
  fotoPreview.style.display = 'none';
  uploadBtn.disabled = true;
  uploadError.style.display = 'none';
}

function resetAll() {
  show(null);
  resetUpload();
  setProgress(0);
  studentIdInput.value = '';
  currentNim = '';
  studentIdInput.focus();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

async function performSearch() {
  const nim = studentIdInput.value.trim();
  if (!nim) return showError('Please enter your NIM.');
  if (!/^\d+$/.test(nim)) return showError('NIM must contain numbers only.');
  currentNim = nim;
  try {
    if (!findStudent(await loadData(), nim)) return showError('NIM not found, please try again.');
    if (await hasProof(nim)) return await showScores();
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

function onFilePicked(input) {
  const f = input.files[0];
  uploadError.style.display = 'none';
  uploadBtn.disabled = true;
  fotoPreview.style.display = 'none';
  selectedFile = null;
  if (!f) return;
  fotoLabel.textContent = f.name;
  if (!f.type.startsWith('image/')) return uploadErr('File must be an image.');
  if (f.size >= MAX_SIZE) return uploadErr('Photo must be smaller than 1 MB.');
  selectedFile = f;
  fotoPreview.src = URL.createObjectURL(f);
  fotoPreview.style.display = 'block';
  uploadBtn.disabled = false;
}

async function uploadProof() {
  const fd = new FormData();
  fd.append('foto', selectedFile);
  uploadBtn.disabled = true;
  uploadBtn.textContent = 'Uploading...';
  try {
    const res = await fetch(`/api/bukti/${currentNim}`, { method: 'POST', body: fd });
    const body = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(body.error || 'Upload failed, please try again.');
    localStorage.setItem(`bukti-${currentNim}`, '1');
    await showScores();
  } catch (e) {
    uploadErr(e.message);
    uploadBtn.disabled = false;
  } finally {
    uploadBtn.textContent = 'Upload';
  }
}

$('searchForm').addEventListener('submit', e => { e.preventDefault(); performSearch(); });
fotoInput.addEventListener('change', () => onFilePicked(fotoInput));
cameraInput.addEventListener('change', () => onFilePicked(cameraInput));
uploadBtn.addEventListener('click', uploadProof);
document.querySelectorAll('.reset-btn').forEach(b => b.addEventListener('click', resetAll));
