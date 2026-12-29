/**
 * aps.js - Client logic & API bridge untuk hosting eksternal
 * Ganti GAS_WEB_APP_URL dengan URL Web App Google Apps Script Anda.
 */
const GAS_WEB_APP_URL = 'https://script.google.com/macros/s/GANTI_DENGAN_DEPLOYMENT_ID/exec';
const SUBJECTS = ['Bahasa Indonesia', 'Matematika', 'IPAS', 'Pendidikan Pancasila', 'Mulok', 'Bahasa Inggris'];

let currentUser = null;
let currentPage = 'dashboard';
let currentSubject = '';
let currentGradeCategory = 'Tugas';

const store = {
  dashboard: null,
  students: [],
  journals: [],
  violations: [],
  attendanceRows: [],
  grades: {},
  semesterRecap: null,
  absenRecap: []
};

function showLoader(show) {
  const el = document.getElementById('loader');
  el.classList.toggle('hidden', !show);
  el.classList.toggle('flex', show);
}

function showToast(msg, isError = false) {
  const t = document.getElementById('toast');
  t.className = `toast-box ${isError ? 'bg-red-600' : 'bg-emerald-600'}`;
  t.innerHTML = `<i class="fa-solid ${isError ? 'fa-circle-exclamation' : 'fa-circle-check'}"></i> ${msg}`;
  t.classList.remove('hidden');
  setTimeout(() => t.classList.add('hidden'), 2800);
}

function toggleSidebar(open) {
  document.getElementById('sidebar').classList.toggle('-translate-x-full', !open);
  document.getElementById('sidebarBackdrop').classList.toggle('hidden', !open);
}

function openModal(title, html) {
  document.getElementById('modalTitle').textContent = title;
  document.getElementById('modalBody').innerHTML = html;
  const ov = document.getElementById('modalOverlay');
  ov.classList.remove('hidden');
  ov.classList.add('flex');
}

function closeModal() {
  const ov = document.getElementById('modalOverlay');
  ov.classList.add('hidden');
  ov.classList.remove('flex');
}

function todayISO() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function stripTimeDate(v) {
  if (!v) return '';
  const m = String(v).trim().match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : String(v).split(/[T\s]/)[0].substring(0, 10);
}

function formatHariTanggalClient(ds) {
  const c = stripTimeDate(ds);
  const p = c.split('-');
  if (p.length !== 3) return c;
  const d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2], 12, 0, 0));
  if (Number.isNaN(d.getTime())) return c;
  return `${['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'][d.getUTCDay()]}, ${p[2]}-${p[1]}-${p[0]}`;
}

async function callAPI(action, args = []) {
  if (typeof google !== 'undefined' && google.script && google.script.run) {
    return new Promise((resolve, reject) => {
      google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[action](...args);
    });
  }
  const resp = await fetch(GAS_WEB_APP_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ action, args })
  });
  return resp.json();
}

function downloadExcel(rows, fileName, sheetName = 'Data') {
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  XLSX.writeFile(wb, fileName);
}

function downloadPDF(title, headers, body, fileName, landscape = false) {
  const doc = new window.jspdf.jsPDF(landscape ? 'l' : 'p', 'mm', 'a4');
  doc.setFontSize(13);
  doc.text(title, 14, 15);
  doc.setFontSize(9);
  doc.text(`${currentUser.kelas} • ${currentUser.namaGuru}`, 14, 21);
  doc.autoTable({ head: [headers], body, startY: 26, styles: { fontSize: 8 } });
  doc.save(fileName);
}

/* AUTH */
document.getElementById('loginForm').addEventListener('submit', async (e) => {
  e.preventDefault();
  showLoader(true);
  try {
    const u = document.getElementById('loginUser').value.trim();
    const p = document.getElementById('loginPass').value.trim();
    const res = await callAPI('loginUser', [u, p]);
    if (!res || !res.success) return showToast(res?.message || 'Login gagal.', true);

    currentUser = res.user;
    document.getElementById('loginView').classList.add('hidden');
    document.getElementById('appView').classList.remove('hidden');
    document.getElementById('sideKelas').textContent = currentUser.kelas;
    document.getElementById('sideGuru').textContent = currentUser.namaGuru;
    document.getElementById('headerBadge').textContent = `${currentUser.namaGuru} • ${currentUser.kelas}`;
    await refreshAllData(false);
    navigate('dashboard');
  } catch (err) {
    showToast('Tidak dapat terhubung ke backend GAS.', true);
  } finally {
    showLoader(false);
  }
});

function logout() {
  currentUser = null;
  document.getElementById('appView').classList.add('hidden');
  document.getElementById('loginView').classList.remove('hidden');
}

async function refreshAllData(force = true) {
  showLoader(true);
  try {
    const b = await callAPI('getInitialBundle', [currentUser.kelas, force]);
    store.dashboard = b.dashboard;
    store.students = b.students || [];
    store.journals = b.journals || [];
    store.violations = b.violations || [];
    store.attendanceRows = b.attendanceRows || [];
    store.grades = {};
    store.semesterRecap = null;
    if (force) navigate(currentPage, currentSubject);
  } finally {
    showLoader(false);
  }
}

function navigate(page, subject = '') {
  currentPage = page;
  currentSubject = subject;
  toggleSidebar(false);

  document.querySelectorAll('.nav-btn').forEach((btn) => btn.classList.remove('nav-active'));
  const key = page === 'nilai' ? `nilai-${subject}` : page;
  const active = document.querySelector(`.nav-btn[data-page="${key}"]`);
  if (active) active.classList.add('nav-active');

  if (page === 'dashboard') renderDashboard();
  else if (page === 'siswa') renderStudents();
  else if (page === 'absensi') renderAttendance();
  else if (page === 'nilai') renderGrades(subject);
  else if (page === 'rekap-semester') renderSemesterRecap();
  else if (page === 'jurnal') renderJournals();
  else if (page === 'pelanggaran') renderViolations();
}

function renderDashboard() {
  document.getElementById('pageTitle').textContent = 'Dashboard Ringkasan';
  const d = store.dashboard || { todayStats: { H: 0 }, monthStats: { H: 0 } };
  document.getElementById('contentArea').innerHTML = `
    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
      <div class="bg-white p-5 rounded-xl border shadow-sm"><p class="text-xs text-slate-500">Total Siswa</p><p class="text-3xl font-bold text-blue-600 mt-1">${store.students.length}</p></div>
      <div class="bg-white p-5 rounded-xl border shadow-sm"><p class="text-xs text-slate-500">Hadir Hari Ini</p><p class="text-3xl font-bold text-emerald-600 mt-1">${d.todayStats.H}</p></div>
      <div class="bg-white p-5 rounded-xl border shadow-sm"><p class="text-xs text-slate-500">Hadir Bulan Ini</p><p class="text-3xl font-bold text-indigo-600 mt-1">${d.monthStats.H}</p></div>
      <div class="bg-white p-5 rounded-xl border shadow-sm"><p class="text-xs text-slate-500">Jurnal Harian</p><p class="text-3xl font-bold text-amber-600 mt-1">${store.journals.length}</p></div>
      <div class="bg-white p-5 rounded-xl border shadow-sm"><p class="text-xs text-slate-500">Pelanggaran</p><p class="text-3xl font-bold text-red-600 mt-1">${store.violations.length}</p></div>
    </div>`;
}

/* 1. DATA SISWA */
function renderStudents() {
  document.getElementById('pageTitle').textContent = 'Data Siswa';
  document.getElementById('contentArea').innerHTML = `
    <div class="bg-white rounded-xl border shadow-sm p-5">
      <div class="flex flex-col lg:flex-row gap-3 justify-between mb-4">
        <input id="searchSiswa" oninput="filterStudentsTable()" placeholder="Cari siswa..." class="input-field lg:w-72">
        <div class="flex flex-wrap gap-2">
          <button onclick="downloadExcel([{Nama_Lengkap:'Ahmad Fauzi',Nama_Panggilan:'Fauzi'}],'Template_Siswa.xlsx')" class="border px-3 py-2 rounded-lg text-sm"><i class="fa-solid fa-download mr-1"></i> Template</button>
          <label class="bg-amber-600 text-white px-3 py-2 rounded-lg text-sm cursor-pointer"><i class="fa-solid fa-file-import mr-1"></i> Import<input type="file" accept=".xlsx,.xls,.csv" onchange="handleImportStudents(event)" class="hidden"></label>
          <button onclick="openStudentModal()" class="btn-primary text-sm"><i class="fa-solid fa-plus mr-1"></i> Tambah</button>
        </div>
      </div>
      <div class="overflow-x-auto"><table class="w-full text-sm text-left"><thead class="bg-slate-50 border-y"><tr><th class="py-3 px-4 w-12">No</th><th class="py-3 px-4">Nama Lengkap</th><th class="py-3 px-4">Nama Panggilan</th><th class="py-3 px-4 text-right w-24">Aksi</th></tr></thead><tbody id="siswaTableBody"></tbody></table></div>
    </div>`;
  filterStudentsTable();
}

function filterStudentsTable() {
  const q = (document.getElementById('searchSiswa')?.value || '').toLowerCase();
  const list = store.students.filter((s) => s.namaLengkap.toLowerCase().includes(q) || s.namaPanggilan.toLowerCase().includes(q));
  document.getElementById('siswaTableBody').innerHTML = list.length
    ? list.map((s, i) => `<tr class="border-b hover:bg-slate-50"><td class="py-3 px-4">${i + 1}</td><td class="py-3 px-4 font-medium">${s.namaLengkap}</td><td class="py-3 px-4">${s.namaPanggilan}</td><td class="py-3 px-4 text-right space-x-2"><button onclick="openStudentModal('${s.id}')" class="text-blue-600"><i class="fa-solid fa-pen"></i></button><button onclick="removeStudent('${s.id}')" class="text-red-600"><i class="fa-solid fa-trash"></i></button></td></tr>`).join('')
    : `<tr><td colspan="4" class="py-8 text-center text-slate-400">Belum ada data.</td></tr>`;
}

function openStudentModal(id = '') {
  const s = store.students.find((x) => x.id === id);
  openModal(s ? 'Edit Siswa' : 'Tambah Siswa', `
    <form id="studentForm" class="space-y-4">
      <div><label class="block text-sm font-medium mb-1">Nama Lengkap</label><input id="sFull" required value="${s ? s.namaLengkap : ''}" class="input-field"></div>
      <div><label class="block text-sm font-medium mb-1">Nama Panggilan</label><input id="sNick" required value="${s ? s.namaPanggilan : ''}" class="input-field"></div>
      <div class="flex justify-end gap-2"><button type="button" onclick="closeModal()" class="px-4 py-2 border rounded-lg text-sm">Batal</button><button class="btn-primary text-sm">Simpan</button></div>
    </form>`);
  document.getElementById('studentForm').onsubmit = async (e) => {
    e.preventDefault();
    showLoader(true);
    const res = await callAPI('saveStudent', [currentUser.kelas, { id, namaLengkap: sFull.value.trim(), namaPanggilan: sNick.value.trim() }]);
    closeModal();
    showToast(res.message, !res.success);
    await refreshAllData(true);
  };
}

async function handleImportStudents(ev) {
  const f = ev.target.files[0];
  if (!f) return;
  const buf = await f.arrayBuffer();
  const wb = XLSX.read(new Uint8Array(buf), { type: 'array' });
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]])
    .map((r) => ({ namaLengkap: r.Nama_Lengkap || r['Nama Lengkap'] || '', namaPanggilan: r.Nama_Panggilan || r['Nama Panggilan'] || '' }))
    .filter((r) => r.namaLengkap);
  if (!rows.length) return showToast('Template kosong.', true);
  showLoader(true);
  const res = await callAPI('importStudentsBatch', [currentUser.kelas, rows]);
  showToast(res.message, !res.success);
  await refreshAllData(true);
  ev.target.value = '';
}

async function removeStudent(id) {
  if (!confirm('Hapus siswa ini?')) return;
  showLoader(true);
  const res = await callAPI('deleteStudent', [currentUser.kelas, id]);
  showToast(res.message, !res.success);
  await refreshAllData(true);
}

/* 2. ABSENSI */
function renderAttendance() {
  document.getElementById('pageTitle').textContent = 'Absensi Siswa';
  document.getElementById('contentArea').innerHTML = `
    <div class="bg-white rounded-xl border shadow-sm p-5">
      <div class="flex gap-6 border-b mb-5 text-sm">
        <button id="tabAbsenInput" onclick="switchAbsenTab('input')" class="pb-3 tab-active">Input Harian</button>
        <button id="tabAbsenMonth" onclick="switchAbsenTab('month')" class="pb-3 text-slate-500">Rekap Bulanan</button>
        <button id="tabAbsenSemester" onclick="switchAbsenTab('semester')" class="pb-3 text-slate-500">Rekap Semester</button>
      </div>
      <div id="absenTabBody"></div>
    </div>`;
  switchAbsenTab('input');
}

function switchAbsenTab(tab) {
  ['input', 'month', 'semester'].forEach((t) => {
    document.getElementById('tabAbsen' + t[0].toUpperCase() + t.slice(1)).className = t === tab ? 'pb-3 tab-active' : 'pb-3 text-slate-500';
  });
  const body = document.getElementById('absenTabBody');
  if (tab === 'input') {
    body.innerHTML = `<div class="flex gap-3 mb-4"><input type="date" id="absenDate" value="${todayISO()}" onchange="renderAttendanceDate()" class="input-field w-auto"><button onclick="saveAttendanceAll()" class="ml-auto btn-primary text-sm">Simpan</button></div><table class="w-full text-sm text-left"><thead class="bg-slate-50 border-y"><tr><th class="py-3 px-4 w-12">No</th><th class="py-3 px-4">Nama</th><th class="py-3 px-4">Status</th></tr></thead><tbody id="absenInputBody"></tbody></table>`;
    renderAttendanceDate();
  } else if (tab === 'month') {
    body.innerHTML = `<div class="flex gap-3 mb-4"><input type="month" id="rekapMonth" value="${todayISO().substring(0, 7)}" onchange="renderAbsenRecap('month')" class="input-field w-auto"><div class="ml-auto flex gap-2"><button onclick="exportAbsenExcel('Bulanan')" class="bg-emerald-600 text-white px-3 py-2 rounded-lg text-sm">Excel</button><button onclick="exportAbsenPDF('Bulanan')" class="bg-red-600 text-white px-3 py-2 rounded-lg text-sm">PDF</button></div></div>${absenTableHTML()}`;
    renderAbsenRecap('month');
  } else {
    body.innerHTML = `<div class="flex gap-3 mb-4"><select id="rekapSem" onchange="renderAbsenRecap('semester')" class="input-field w-auto"><option value="ganjil">Ganjil (Jul-Des)</option><option value="genap">Genap (Jan-Jun)</option></select><input type="number" id="rekapYear" value="${new Date().getFullYear()}" onchange="renderAbsenRecap('semester')" class="input-field w-28"><div class="ml-auto flex gap-2"><button onclick="exportAbsenExcel('Semester')" class="bg-emerald-600 text-white px-3 py-2 rounded-lg text-sm">Excel</button><button onclick="exportAbsenPDF('Semester')" class="bg-red-600 text-white px-3 py-2 rounded-lg text-sm">PDF</button></div></div>${absenTableHTML()}`;
    renderAbsenRecap('semester');
  }
}

function absenTableHTML() {
  return `<div class="overflow-x-auto"><table class="w-full text-sm text-left"><thead class="bg-slate-50 border-y"><tr><th class="py-3 px-4 w-12">No</th><th class="py-3 px-4">Nama</th><th class="py-3 px-4 text-center">H</th><th class="py-3 px-4 text-center">I</th><th class="py-3 px-4 text-center">S</th><th class="py-3 px-4 text-center">A</th></tr></thead><tbody id="absenRekapBody"></tbody></table></div>`;
}

function renderAttendanceDate() {
  const ds = document.getElementById('absenDate').value;
  const map = {};
  store.attendanceRows.filter((r) => r.tanggal === ds).forEach((r) => { map[r.idSiswa] = r.status; });
  document.getElementById('absenInputBody').innerHTML = store.students.map((s, i) => `
    <tr class="border-b absen-row" data-id="${s.id}" data-nama="${s.namaLengkap}">
      <td class="py-3 px-4">${i + 1}</td><td class="py-3 px-4 font-medium">${s.namaLengkap}</td>
      <td class="py-3 px-4"><select class="absen-status input-field w-auto py-1.5">${['H', 'I', 'S', 'A'].map((st) => `<option value="${st}" ${(map[s.id] || 'H') === st ? 'selected' : ''}>${st}</option>`).join('')}</select></td>
    </tr>`).join('');
}

async function saveAttendanceAll() {
  const ds = document.getElementById('absenDate').value;
  const records = [...document.querySelectorAll('.absen-row')].map((tr) => ({ idSiswa: tr.dataset.id, namaLengkap: tr.dataset.nama, status: tr.querySelector('.absen-status').value }));
  showLoader(true);
  const res = await callAPI('saveAttendanceBatch', [currentUser.kelas, ds, records]);
  showToast(res.message, !res.success);
  await refreshAllData(false);
  showLoader(false);
}

function renderAbsenRecap(mode) {
  const map = {};
  store.students.forEach((s) => { map[s.id] = { id: s.id, namaLengkap: s.namaLengkap, H: 0, I: 0, S: 0, A: 0 }; });
  const month = document.getElementById('rekapMonth')?.value || '';
  const sem = document.getElementById('rekapSem')?.value || 'ganjil';
  const yr = document.getElementById('rekapYear')?.value || new Date().getFullYear();
  const allowed = sem === 'ganjil'
    ? [`${yr}-07`, `${yr}-08`, `${yr}-09`, `${yr}-10`, `${yr}-11`, `${yr}-12`]
    : [`${yr}-01`, `${yr}-02`, `${yr}-03`, `${yr}-04`, `${yr}-05`, `${yr}-06`];

  store.attendanceRows.forEach((r) => {
    if (mode === 'month' && month && !r.tanggal.startsWith(month)) return;
    if (mode === 'semester' && !allowed.includes(r.tanggal.substring(0, 7))) return;
    if (map[r.idSiswa] && Object.prototype.hasOwnProperty.call(map[r.idSiswa], r.status)) map[r.idSiswa][r.status]++;
  });
  store.absenRecap = Object.values(map);
  document.getElementById('absenRekapBody').innerHTML = store.absenRecap.map((r, i) => `<tr class="border-b"><td class="py-3 px-4">${i + 1}</td><td class="py-3 px-4 font-medium">${r.namaLengkap}</td><td class="py-3 px-4 text-center font-bold text-emerald-600">${r.H}</td><td class="py-3 px-4 text-center font-bold text-amber-600">${r.I}</td><td class="py-3 px-4 text-center font-bold text-blue-600">${r.S}</td><td class="py-3 px-4 text-center font-bold text-red-600">${r.A}</td></tr>`).join('');
}

function exportAbsenExcel(lbl) { downloadExcel(store.absenRecap.map((r, i) => ({ No: i + 1, 'Nama Siswa': r.namaLengkap, H: r.H, I: r.I, S: r.S, A: r.A })), `Rekap_Absensi_${lbl}_${currentUser.kelas}.xlsx`); }
function exportAbsenPDF(lbl) { downloadPDF(`Rekap Absensi ${lbl}`, ['No', 'Nama Siswa', 'H', 'I', 'S', 'A'], store.absenRecap.map((r, i) => [i + 1, r.namaLengkap, r.H, r.I, r.S, r.A]), `Rekap_Absensi_${lbl}_${currentUser.kelas}.pdf`); }

/* 3-8. NILAI & REKAP SEMESTER */
async function renderGrades(subject) {
  document.getElementById('pageTitle').textContent = `Nilai ${subject}`;
  if (!store.grades[subject]) {
    showLoader(true);
    store.grades[subject] = await callAPI('getGradesBySubject', [currentUser.kelas, subject, false]);
    showLoader(false);
  }
  document.getElementById('contentArea').innerHTML = `
    <div class="bg-white rounded-xl border shadow-sm p-5">
      <div class="flex flex-wrap gap-3 justify-between items-center mb-4">
        <div class="flex gap-2">${['Tugas', 'PH', 'ASTS', 'ASAS'].map((k) => `<button onclick="currentGradeCategory='${k}';renderGrades('${subject}')" class="px-4 py-2 rounded-lg text-sm border ${currentGradeCategory === k ? 'bg-blue-600 text-white border-blue-600' : 'bg-white'}">${k}</button>`).join('')}</div>
        <div class="flex gap-2">
          <button onclick="openBatchGradeModal()" class="btn-primary text-sm">+ Input ${currentGradeCategory}</button>
          <button onclick="exportSubjectExcel()" class="bg-emerald-600 text-white px-3 py-2 rounded-lg text-sm">Excel</button>
          <button onclick="exportSubjectPDF()" class="bg-red-600 text-white px-3 py-2 rounded-lg text-sm">PDF</button>
        </div>
      </div>
      <table class="w-full text-sm text-left"><thead class="bg-slate-50 border-y"><tr><th class="py-3 px-4 w-12">No</th><th class="py-3 px-4">Nama</th><th class="py-3 px-4">Judul</th><th class="py-3 px-4 text-center">Nilai</th><th class="py-3 px-4 text-right w-20">Aksi</th></tr></thead><tbody id="gradeTableBody"></tbody></table>
    </div>`;
  const list = (store.grades[subject] || []).filter((g) => g.kategori === currentGradeCategory);
  document.getElementById('gradeTableBody').innerHTML = list.length
    ? list.map((g, i) => `<tr class="border-b"><td class="py-3 px-4">${i + 1}</td><td class="py-3 px-4 font-medium">${g.namaLengkap}</td><td class="py-3 px-4">${g.judul}</td><td class="py-3 px-4 text-center font-bold">${g.nilai}</td><td class="py-3 px-4 text-right"><button onclick="removeGrade('${g.id}')" class="text-red-600"><i class="fa-solid fa-trash"></i></button></td></tr>`).join('')
    : `<tr><td colspan="5" class="py-8 text-center text-slate-400">Belum ada nilai.</td></tr>`;
}

function openBatchGradeModal() {
  openModal(`Input ${currentGradeCategory} • ${currentSubject}`, `
    <form id="bgForm" class="space-y-4">
      <input id="bgJudul" required placeholder="Judul (misal: Tugas 1)" class="input-field">
      <div class="max-h-64 overflow-y-auto border rounded-lg divide-y">${store.students.map((s) => `<div class="flex justify-between px-3 py-2 text-sm bg-row" data-id="${s.id}" data-nama="${s.namaLengkap}"><span>${s.namaLengkap}</span><input type="number" min="0" max="100" step="0.1" class="bg-val w-24 px-2 py-1 border rounded text-center"></div>`).join('')}</div>
      <div class="flex justify-end gap-2"><button type="button" onclick="closeModal()" class="px-4 py-2 border rounded-lg text-sm">Batal</button><button class="btn-primary text-sm">Simpan</button></div>
    </form>`);
  document.getElementById('bgForm').onsubmit = async (e) => {
    e.preventDefault();
    const records = [...document.querySelectorAll('.bg-row')].map((r) => ({ idSiswa: r.dataset.id, namaLengkap: r.dataset.nama, nilai: r.querySelector('.bg-val').value }));
    showLoader(true);
    const res = await callAPI('saveGradeBatch', [currentUser.kelas, currentSubject, currentGradeCategory, bgJudul.value.trim(), records]);
    delete store.grades[currentSubject];
    store.semesterRecap = null;
    closeModal();
    showToast(res.message, !res.success);
    await renderGrades(currentSubject);
    showLoader(false);
  };
}

async function removeGrade(id) {
  if (!confirm('Hapus nilai?')) return;
  showLoader(true);
  const res = await callAPI('deleteGrade', [currentUser.kelas, currentSubject, id]);
  delete store.grades[currentSubject];
  store.semesterRecap = null;
  showToast(res.message, !res.success);
  await renderGrades(currentSubject);
  showLoader(false);
}

function buildSubjectRows() {
  const gs = store.grades[currentSubject] || [];
  return store.students.map((s, i) => {
    const avg = (k) => {
      const v = gs.filter((g) => g.idSiswa === s.id && g.kategori === k).map((g) => g.nilai);
      return v.length ? Math.round((v.reduce((a, b) => a + b, 0) / v.length) * 10) / 10 : '-';
    };
    return { No: i + 1, 'Nama Siswa': s.namaLengkap, Tugas: avg('Tugas'), PH: avg('PH'), ASTS: avg('ASTS'), ASAS: avg('ASAS') };
  });
}

function exportSubjectExcel() { downloadExcel(buildSubjectRows(), `Nilai_${currentSubject}_${currentUser.kelas}.xlsx`); }
function exportSubjectPDF() { const r = buildSubjectRows(); downloadPDF(`Nilai ${currentSubject}`, ['No', 'Nama Siswa', 'Tugas', 'PH', 'ASTS', 'ASAS'], r.map((x) => [x.No, x['Nama Siswa'], x.Tugas, x.PH, x.ASTS, x.ASAS]), `Nilai_${currentSubject}_${currentUser.kelas}.pdf`); }

async function renderSemesterRecap() {
  document.getElementById('pageTitle').textContent = 'Rekap Semester';
  if (!store.semesterRecap) {
    showLoader(true);
    store.semesterRecap = await callAPI('getSemesterRecapAllSubjects', [currentUser.kelas, false]);
    showLoader(false);
  }
  const { subjects, data } = store.semesterRecap;
  document.getElementById('contentArea').innerHTML = `<div class="bg-white rounded-xl border shadow-sm p-5 overflow-x-auto"><table class="w-full text-sm text-left"><thead class="bg-slate-50 border-y"><tr><th class="py-3 px-3">No</th><th class="py-3 px-3">Nama</th>${subjects.map((s) => `<th class="py-3 px-2 text-center text-xs">${s}</th>`).join('')}<th class="py-3 px-3 text-center">Rata</th></tr></thead><tbody>${data.map((r, i) => `<tr class="border-b"><td class="py-3 px-3">${i + 1}</td><td class="py-3 px-3 font-medium">${r.namaLengkap}</td>${subjects.map((s) => `<td class="py-3 px-2 text-center">${r.mapel[s] ?? '-'}</td>`).join('')}<td class="py-3 px-3 text-center font-bold text-blue-700">${r.rataTotal}</td></tr>`).join('')}</tbody></table></div>`;
}

/* 9. JURNAL */
function renderJournals() {
  document.getElementById('pageTitle').textContent = 'Jurnal Harian';
  document.getElementById('contentArea').innerHTML = `
    <div class="bg-white rounded-xl border shadow-sm p-5">
      <div class="flex flex-wrap gap-2 justify-between mb-4">
        <input id="searchJurnal" oninput="filterJurnal()" placeholder="Cari jurnal..." class="input-field w-72">
        <div class="flex gap-2">
          <button onclick="downloadExcel(store.journals.map((j,i)=>({No:i+1,Tanggal:j.tanggal,Mapel:j.mapel,Tujuan:j.tujuan,Materi:j.materi,Media:j.media,Kegiatan:j.kegiatan})),'Jurnal_${currentUser.kelas}.xlsx')" class="bg-emerald-600 text-white px-3 py-2 rounded-lg text-sm">Excel</button>
          <button onclick="downloadPDF('Jurnal Harian',['No','Tanggal','Mapel','Tujuan','Materi','Media','Kegiatan'],store.journals.map((j,i)=>[i+1,j.tanggal,j.mapel,j.tujuan,j.materi,j.media,j.kegiatan]),'Jurnal_${currentUser.kelas}.pdf',true)" class="bg-red-600 text-white px-3 py-2 rounded-lg text-sm">PDF</button>
          <button onclick="openJournalModal()" class="btn-primary text-sm">+ Tambah</button>
        </div>
      </div>
      <div class="overflow-x-auto"><table class="w-full text-sm text-left"><thead class="bg-slate-50 border-y"><tr><th class="py-3 px-3">Tanggal</th><th class="py-3 px-3">Mapel</th><th class="py-3 px-3">Tujuan</th><th class="py-3 px-3">Materi</th><th class="py-3 px-3">Media</th><th class="py-3 px-3">Kegiatan</th><th class="py-3 px-3 text-right">Aksi</th></tr></thead><tbody id="jurnalTableBody"></tbody></table></div>
    </div>`;
  filterJurnal();
}

function filterJurnal() {
  const q = (document.getElementById('searchJurnal')?.value || '').toLowerCase();
  const list = store.journals.filter((j) => (j.mapel + j.tujuan + j.materi + j.media).toLowerCase().includes(q));
  document.getElementById('jurnalTableBody').innerHTML = list.map((j) => `<tr class="border-b align-top"><td class="py-3 px-3 whitespace-nowrap">${stripTimeDate(j.tanggal)}</td><td class="py-3 px-3 font-medium">${j.mapel}</td><td class="py-3 px-3">${j.tujuan}</td><td class="py-3 px-3">${j.materi}</td><td class="py-3 px-3">${j.media}</td><td class="py-3 px-3">${j.kegiatan}</td><td class="py-3 px-3 text-right space-x-2"><button onclick="openJournalModal('${j.id}')" class="text-blue-600"><i class="fa-solid fa-pen"></i></button><button onclick="removeJournal('${j.id}')" class="text-red-600"><i class="fa-solid fa-trash"></i></button></td></tr>`).join('');
}

function openJournalModal(id = '') {
  const j = store.journals.find((x) => x.id === id);
  openModal(j ? 'Edit Jurnal' : 'Tambah Jurnal', `
    <form id="jForm" class="space-y-3">
      <input type="date" id="jTgl" required value="${j ? stripTimeDate(j.tanggal) : todayISO()}" class="input-field">
      <select id="jMapel" class="input-field">${SUBJECTS.map((s) => `<option ${j && j.mapel === s ? 'selected' : ''}>${s}</option>`).join('')}</select>
      <textarea id="jTujuan" rows="2" required placeholder="Tujuan Pembelajaran" class="input-field">${j ? j.tujuan : ''}</textarea>
      <input id="jMateri" required placeholder="Materi" value="${j ? j.materi : ''}" class="input-field">
      <input id="jMedia" required placeholder="Media / Alat Peraga" value="${j ? j.media : ''}" class="input-field">
      <textarea id="jKegiatan" rows="2" required placeholder="Kegiatan" class="input-field">${j ? j.kegiatan : ''}</textarea>
      <div class="flex justify-end gap-2"><button type="button" onclick="closeModal()" class="px-4 py-2 border rounded-lg text-sm">Batal</button><button class="btn-primary text-sm">Simpan</button></div>
    </form>`);
  document.getElementById('jForm').onsubmit = async (e) => {
    e.preventDefault();
    showLoader(true);
    const res = await callAPI('saveJournal', [currentUser.kelas, { id, tanggal: jTgl.value, mapel: jMapel.value, tujuan: jTujuan.value.trim(), materi: jMateri.value.trim(), media: jMedia.value.trim(), kegiatan: jKegiatan.value.trim() }]);
    closeModal();
    showToast(res.message, !res.success);
    await refreshAllData(true);
  };
}

async function removeJournal(id) {
  if (!confirm('Hapus jurnal?')) return;
  showLoader(true);
  const res = await callAPI('deleteJournal', [currentUser.kelas, id]);
  showToast(res.message, !res.success);
  await refreshAllData(true);
}

/* 10. PELANGGARAN */
function renderViolations() {
  document.getElementById('pageTitle').textContent = 'Pelanggaran Siswa';
  document.getElementById('contentArea').innerHTML = `
    <div class="bg-white rounded-xl border shadow-sm p-5">
      <div class="flex flex-wrap gap-2 justify-between mb-4">
        <input id="searchPelanggaran" oninput="filterViolation()" placeholder="Cari siswa/pelanggaran..." class="input-field w-72">
        <div class="flex gap-2">
          <button onclick="downloadExcel(store.violations.map((v,i)=>({No:i+1,'Hari / Tanggal':formatHariTanggalClient(v.tanggal),'Nama Siswa':v.namaSiswa,'Jenis Pelanggaran':v.jenisPelanggaran})),'Pelanggaran_${currentUser.kelas}.xlsx')" class="bg-emerald-600 text-white px-3 py-2 rounded-lg text-sm">Excel</button>
          <button onclick="downloadPDF('Pelanggaran Siswa',['No','Hari / Tanggal','Nama Siswa','Jenis Pelanggaran'],store.violations.map((v,i)=>[i+1,formatHariTanggalClient(v.tanggal),v.namaSiswa,v.jenisPelanggaran]),'Pelanggaran_${currentUser.kelas}.pdf')" class="bg-red-600 text-white px-3 py-2 rounded-lg text-sm">PDF</button>
          <button onclick="openViolationModal()" class="bg-red-600 text-white px-4 py-2 rounded-lg text-sm">+ Catat</button>
        </div>
      </div>
      <table class="w-full text-sm text-left"><thead class="bg-slate-50 border-y"><tr><th class="py-3 px-4 w-12">No</th><th class="py-3 px-4">Hari / Tanggal</th><th class="py-3 px-4">Nama Siswa</th><th class="py-3 px-4">Jenis Pelanggaran</th><th class="py-3 px-4 text-right w-20">Aksi</th></tr></thead><tbody id="pelanggaranTableBody"></tbody></table>
    </div>`;
  filterViolation();
}

function filterViolation() {
  const q = (document.getElementById('searchPelanggaran')?.value || '').toLowerCase();
  const list = store.violations.filter((v) => (v.namaSiswa + v.jenisPelanggaran + formatHariTanggalClient(v.tanggal)).toLowerCase().includes(q));
  document.getElementById('pelanggaranTableBody').innerHTML = list.map((v, i) => `<tr class="border-b"><td class="py-3 px-4">${i + 1}</td><td class="py-3 px-4 whitespace-nowrap">${formatHariTanggalClient(v.tanggal)}</td><td class="py-3 px-4 font-medium">${v.namaSiswa}</td><td class="py-3 px-4"><span class="bg-red-50 text-red-700 px-2.5 py-1 rounded text-xs">${v.jenisPelanggaran}</span></td><td class="py-3 px-4 text-right space-x-2"><button onclick="openViolationModal('${v.id}')" class="text-blue-600"><i class="fa-solid fa-pen"></i></button><button onclick="removeViolation('${v.id}')" class="text-red-600"><i class="fa-solid fa-trash"></i></button></td></tr>`).join('');
}

function openViolationModal(id = '') {
  const v = store.violations.find((x) => x.id === id);
  openModal(v ? 'Edit Pelanggaran' : 'Catat Pelanggaran', `
    <form id="vForm" class="space-y-4">
      <input type="date" id="vTgl" required value="${v ? stripTimeDate(v.tanggal) : todayISO()}" class="input-field">
      <select id="vSiswa" class="input-field">${store.students.map((s) => `<option value="${s.id}" data-nama="${s.namaLengkap}" ${v && v.idSiswa === s.id ? 'selected' : ''}>${s.namaLengkap}</option>`).join('')}</select>
      <input id="vJenis" required value="${v ? v.jenisPelanggaran : ''}" placeholder="Jenis pelanggaran" class="input-field">
      <div class="flex justify-end gap-2"><button type="button" onclick="closeModal()" class="px-4 py-2 border rounded-lg text-sm">Batal</button><button class="bg-red-600 text-white px-4 py-2 rounded-lg text-sm">Simpan</button></div>
    </form>`);
  document.getElementById('vForm').onsubmit = async (e) => {
    e.preventDefault();
    const sel = vSiswa;
    showLoader(true);
    const res = await callAPI('saveViolation', [currentUser.kelas, { id, tanggal: stripTimeDate(vTgl.value), idSiswa: sel.value, namaSiswa: sel.options[sel.selectedIndex].dataset.nama, jenisPelanggaran: vJenis.value.trim() }]);
    closeModal();
    showToast(res.message, !res.success);
    await refreshAllData(true);
  };
}

async function removeViolation(id) {
  if (!confirm('Hapus catatan?')) return;
  showLoader(true);
  const res = await callAPI('deleteViolation', [currentUser.kelas, id]);
  showToast(res.message, !res.success);
  await refreshAllData(true);
}