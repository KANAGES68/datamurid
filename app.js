let studentData = [];
let columns = [];
let currentEditId = null;
let currentProfileId = null;
let photoStore = {};          // { _local_id: "data:image/...base64..." }

// ─── localStorage keys ────────────────────────────────────────────────────────
const LS_DATA = 'studentData';
const LS_COLS = 'studentColumns';
const LS_PHOTOS = 'studentPhotos';

// DOM
const uploadInput = document.getElementById('excel-upload');
const tableHeader = document.getElementById('table-header');
const tableBody = document.getElementById('table-body');
const searchInput = document.getElementById('search-input');
const classFilter = document.getElementById('class-filter');
const yearFilter = document.getElementById('year-filter');
const studentCount = document.getElementById('student-count');
const uploadSection = document.getElementById('upload-section');
const dataControls = document.getElementById('data-controls');
const tableView = document.getElementById('table-view');
const noData = document.getElementById('no-data');
const studentModal = document.getElementById('student-modal');
const studentForm = document.getElementById('student-form');
const formFields = document.getElementById('form-fields');
const addStudentBtn = document.getElementById('add-student-btn');
const exportBtn = document.getElementById('export-btn');
const profileModal = document.getElementById('profile-modal');
const profileName = document.getElementById('profile-name');
const profileBody = document.getElementById('profile-body');

// Columns to show in the compact table view
const TABLE_COLS = ['BIL.', 'ID MURID', 'NAMA', 'NO. PENGENALAN', 'TAHUN / TINGKATAN', 'NAMA KELAS', 'JANTINA', 'KAUM'];

// Section groupings for the full profile display
const PROFILE_SECTIONS = {
    'Maklumat Diri': ['BIL.', 'ID MURID', 'NAMA', 'NO. PENGENALAN', 'JENIS PENGENALAN', 'TARIKH LAHIR', 'JANTINA', 'KAUM', 'AGAMA', 'WARGANEGARA', 'NEGARA ASAL'],
    'Maklumat Pendidikan': ['STATUS PENGAJIAN', 'TARIKH MASUK SEKOLAH', 'TARIKH MASUK KELAS', 'TAHUN / TINGKATAN', 'NAMA KELAS', 'STATUS DLP', 'JENIS KELAS', 'KETERANGAN ALIRAN', 'KETERANGAN BIDANG', 'NAMA GURU KELAS'],
    'Maklumat OKU': ['STATUS OKU', 'TARIKH SAH OKU', 'NO. PENDAFTARAN OKU', 'TARIKH DAFTAR OKU', 'TARIKH KAD OKU', 'KATEGORI KETIDAKUPAYAAN', 'SUBKATEGORI KETIDAKUPAYAAN'],
    'Status & Bantuan': ['STATUS ASRAMA', 'NAMA ASRAMA', 'STATUS YATIM', 'NO. AKAUN BANK', 'NAMA BANK'],
    'Penjaga 1': ['PENJAGA 1', 'NO. PENGENALAN PENJAGA 1', 'JNS. PENGENALAN PENJAGA 1', 'HUBUNGAN PENJAGA 1', 'PEKERJAAN PENJAGA 1', 'STATUS KERJA PENJAGA 1', 'NAMA MAJIKAN PENJAGA 1', 'PENDAPATAN PENJAGA 1', 'NO. TEL. PEJABAT PENJAGA 1', 'NO. TEL. BIMBIT PENJAGA 1', 'TANGGUNGAN'],
    'Penjaga 2': ['PENJAGA 2', 'NO. PENGENALAN PENJAGA 2', 'JNS. PENGENALAN PENJAGA 2', 'HUBUNGAN PENJAGA 2', 'PEKERJAAN PENJAGA 2', 'STATUS KERJA PENJAGA 2', 'NAMA MAJIKAN PENJAGA 2', 'PENDAPATAN PENJAGA 2', 'NO. TEL. PEJABAT PENJAGA 2', 'NO. TEL. BIMBIT PENJAGA 2'],
    'Alamat': ['ALAMAT 1', 'ALAMAT 2', 'ALAMAT 3', 'POSKOD', 'BANDAR', 'DAERAH', 'NEGERI'],
};

// ─── localStorage helpers ─────────────────────────────────────────────────────
function saveToStorage() {
    try {
        localStorage.setItem(LS_DATA, JSON.stringify(studentData));
        localStorage.setItem(LS_COLS, JSON.stringify(columns));
    } catch (e) { console.warn('localStorage simpan gagal:', e); }
}

function savePhotos() {
    try { localStorage.setItem(LS_PHOTOS, JSON.stringify(photoStore)); }
    catch (e) { console.warn('Photo simpan gagal:', e); }
}

function loadFromStorage() {
    try {
        const savedData = localStorage.getItem(LS_DATA);
        const savedCols = localStorage.getItem(LS_COLS);
        const savedPhoto = localStorage.getItem(LS_PHOTOS);
        if (savedData && savedCols) {
            studentData = JSON.parse(savedData);
            columns = JSON.parse(savedCols);
            photoStore = savedPhoto ? JSON.parse(savedPhoto) : {};
            return true;
        }
    } catch (e) { console.warn('localStorage baca gagal:', e); }
    return false;
}

function clearStorage() {
    localStorage.removeItem(LS_DATA);
    localStorage.removeItem(LS_COLS);
    localStorage.removeItem(LS_PHOTOS);
}

// ─── Auto-load on startup ─────────────────────────────────────────────────────
(function init() {
    if (loadFromStorage()) {
        populateFilters();
        initUI();
        renderTable();
    }
})();

// ─── File Upload ─────────────────────────────────────────────────────────────
uploadInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
        const workbook = XLSX.read(evt.target.result, { type: 'binary', cellDates: true });
        const ws = workbook.Sheets[workbook.SheetNames[0]];
        const raw = XLSX.utils.sheet_to_json(ws, { header: 1 });

        let hIdx = 0;
        for (let i = 0; i < Math.min(raw.length, 10); i++) {
            if (raw[i].includes('NAMA') || raw[i].includes('ID MURID')) { hIdx = i; break; }
        }
        columns = raw[hIdx];

        studentData = raw.slice(hIdx + 1)
            .filter(row => row.length > 0 && row[columns.indexOf('NAMA')])
            .map((row, idx) => {
                const obj = { _local_id: idx + 1 };
                columns.forEach((col, i) => { obj[col] = row[i] !== undefined ? String(row[i]) : ''; });
                return obj;
            });

        saveToStorage();
        populateFilters();
        initUI();
        renderTable();
    };
    reader.readAsBinaryString(file);
});

function initUI() {
    uploadSection.style.display = 'none';
    dataControls.style.display = 'flex';
    tableView.style.display = 'block';
    noData.style.display = 'none';
    lucide.createIcons();
}

// ─── Populate Filters ─────────────────────────────────────────────────────────
function populateFilters() {
    const classes = [...new Set(studentData.map(s => s['NAMA KELAS']).filter(Boolean))].sort();
    const years = [...new Set(studentData.map(s => s['TAHUN / TINGKATAN']).filter(Boolean))].sort();

    classFilter.innerHTML = '<option value="">-- Semua Kelas --</option>';
    classes.forEach(c => {
        const opt = document.createElement('option');
        opt.value = c; opt.textContent = c;
        classFilter.appendChild(opt);
    });

    yearFilter.innerHTML = '<option value="">-- Semua Tahun --</option>';
    years.forEach(y => {
        const opt = document.createElement('option');
        opt.value = y; opt.textContent = y;
        yearFilter.appendChild(opt);
    });
}

// ─── Get Filtered Data ────────────────────────────────────────────────────────
function getFiltered() {
    const term = searchInput.value.toLowerCase();
    const cls = classFilter.value;
    const yr = yearFilter.value;
    return studentData.filter(s => {
        const matchSearch = !term || Object.values(s).some(v => String(v).toLowerCase().includes(term));
        const matchClass = !cls || s['NAMA KELAS'] === cls;
        const matchYear = !yr || s['TAHUN / TINGKATAN'] === yr;
        return matchSearch && matchClass && matchYear;
    });
}

// ─── Photo helpers ────────────────────────────────────────────────────────────
function getPhoto(id) { return photoStore[id] || null; }

function avatarHTML(id, size = 36) {
    const photo = getPhoto(id);
    if (photo) {
        return `<img src="${photo}" style="width:${size}px;height:${size}px;border-radius:50%;object-fit:cover;border:2px solid var(--border-color);">`;
    }
    return `<div style="width:${size}px;height:${size}px;border-radius:50%;background:var(--surface-3);border:2px solid var(--border-color);display:flex;align-items:center;justify-content:center;">
        <i data-lucide="user" style="width:${Math.round(size * 0.5)}px;height:${Math.round(size * 0.5)}px;color:var(--text-muted);"></i>
    </div>`;
}

// ─── Render Table ─────────────────────────────────────────────────────────────
function renderTable() {
    const data = getFiltered();
    const visibleCols = TABLE_COLS.filter(c => columns.includes(c));

    // Header
    tableHeader.innerHTML = '';
    const thPhoto = document.createElement('th'); thPhoto.textContent = 'FOTO';
    tableHeader.appendChild(thPhoto);
    visibleCols.forEach(col => {
        const th = document.createElement('th'); th.textContent = col;
        tableHeader.appendChild(th);
    });
    const thAct = document.createElement('th'); thAct.textContent = 'TINDAKAN';
    tableHeader.appendChild(thAct);

    // Rows
    tableBody.innerHTML = '';
    data.forEach(student => {
        const tr = document.createElement('tr');
        tr.style.cursor = 'pointer';
        tr.title = 'Klik untuk lihat profil penuh';

        // Photo thumbnail
        const tdPhoto = document.createElement('td');
        tdPhoto.innerHTML = avatarHTML(student._local_id, 38);
        tr.appendChild(tdPhoto);

        visibleCols.forEach(col => {
            const td = document.createElement('td'); td.textContent = student[col] || '-';
            tr.appendChild(td);
        });

        // Action buttons
        const tdAct = document.createElement('td');
        tdAct.innerHTML = `
            <div style="display:flex;gap:0.5rem;">
                <button class="btn btn-secondary" style="padding:0.4rem;" title="Lihat profil" onclick="event.stopPropagation();viewProfile(${student._local_id})">
                    <i data-lucide="eye" style="width:16px;height:16px;color:var(--secondary);"></i>
                </button>
                <button class="btn btn-secondary" style="padding:0.4rem;" title="Edit" onclick="event.stopPropagation();editStudent(${student._local_id})">
                    <i data-lucide="edit-2" style="width:16px;height:16px;color:var(--primary);"></i>
                </button>
                <button class="btn btn-secondary" style="padding:0.4rem;" title="Padam" onclick="event.stopPropagation();deleteStudent(${student._local_id})">
                    <i data-lucide="trash-2" style="width:16px;height:16px;color:var(--danger);"></i>
                </button>
            </div>`;
        tr.appendChild(tdAct);

        tr.addEventListener('click', () => viewProfile(student._local_id));
        tableBody.appendChild(tr);
    });

    studentCount.textContent = `${data.length} Murid`;
    lucide.createIcons();
}

// ─── Event Listeners for Filters ──────────────────────────────────────────────
searchInput.addEventListener('input', renderTable);
classFilter.addEventListener('change', renderTable);
yearFilter.addEventListener('change', renderTable);

// ─── Full Profile View ────────────────────────────────────────────────────────
function viewProfile(id) {
    const s = studentData.find(s => s._local_id === id);
    currentProfileId = id;
    profileName.textContent = '';   // cleared — name shown inside card

    const photo = getPhoto(id);
    const photoSrc = photo || null;

    // ── Student ID Card ──────────────────────────────────────────────────────
    let html = `
    <div class="student-id-card">
        <div class="id-card-header">
            <div class="id-card-school-logo">
                <i data-lucide="graduation-cap" style="width:22px;height:22px;color:white;"></i>
            </div>
            <div class="id-card-school-info">
                <span class="id-card-school-name">SJK(T) Sungai Tok Pawang</span>
                <span class="id-card-school-code">KBD3081</span>
            </div>
            <span class="id-card-badge">KAD MURID</span>
        </div>
        <div class="id-card-body">
            <div class="id-card-photo-wrap">
                ${photoSrc
            ? `<img src="${photoSrc}" class="id-card-photo" alt="Foto Murid">`
            : `<div class="id-card-photo-placeholder"><i data-lucide="user" style="width:48px;height:48px;color:var(--text-muted);"></i></div>`
        }
            </div>
            <div class="id-card-details">
                <div class="id-card-name">${s['NAMA'] || '-'}</div>
                <div class="id-card-row"><span class="id-card-label">ID Murid</span><span class="id-card-val">${s['ID MURID'] || '-'}</span></div>
                <div class="id-card-row"><span class="id-card-label">No. IC</span><span class="id-card-val">${s['NO. PENGENALAN'] || '-'}</span></div>
                <div class="id-card-row"><span class="id-card-label">Kelas</span><span class="id-card-val">${s['NAMA KELAS'] || '-'}</span></div>
                <div class="id-card-row"><span class="id-card-label">Tahun</span><span class="id-card-val">${s['TAHUN / TINGKATAN'] || '-'}</span></div>
                <div class="id-card-row"><span class="id-card-label">Jantina</span><span class="id-card-val">${s['JANTINA'] || '-'}</span></div>
            </div>
        </div>
        <div class="id-card-stripe"></div>
    </div>`;

    // ── Full Data Sections ───────────────────────────────────────────────────
    Object.entries(PROFILE_SECTIONS).forEach(([section, fields]) => {
        const rows = fields.filter(f => columns.includes(f) && s[f] && s[f] !== '' && s[f] !== '-');
        if (rows.length === 0) return;
        html += `<div class="profile-section">
            <h3 class="profile-section-title">${section}</h3>
            <div class="profile-grid">`;
        rows.forEach(f => {
            html += `<div class="profile-field">
                <span class="profile-label">${f}</span>
                <span class="profile-value">${s[f]}</span>
            </div>`;
        });
        html += `</div></div>`;
    });

    // Remaining columns
    const allSectionCols = Object.values(PROFILE_SECTIONS).flat();
    const remaining = columns.filter(c => !allSectionCols.includes(c) && c !== '_local_id' && s[c] && s[c] !== '');
    if (remaining.length > 0) {
        html += `<div class="profile-section">
            <h3 class="profile-section-title">Maklumat Lain</h3>
            <div class="profile-grid">`;
        remaining.forEach(f => {
            html += `<div class="profile-field">
                <span class="profile-label">${f}</span>
                <span class="profile-value">${s[f]}</span>
            </div>`;
        });
        html += `</div></div>`;
    }

    profileBody.innerHTML = html;
    document.getElementById('profile-edit-btn').onclick = () => { closeProfile(); editStudent(id); };
    profileModal.style.display = 'flex';
    lucide.createIcons();
}

function closeProfile() { profileModal.style.display = 'none'; }

// ─── CRUD ─────────────────────────────────────────────────────────────────────
addStudentBtn.addEventListener('click', () => {
    currentEditId = null;
    document.getElementById('modal-title').textContent = 'Tambah Murid Baru';
    generateForm();
    studentModal.style.display = 'flex';
});

function editStudent(id) {
    currentEditId = id;
    const s = studentData.find(s => s._local_id === id);
    document.getElementById('modal-title').textContent = 'Kemaskini Maklumat Murid';
    generateForm(s);
    studentModal.style.display = 'flex';
}

function deleteStudent(id) {
    if (confirm('Adakah anda pasti mahu memadam rekod ini?')) {
        studentData = studentData.filter(s => s._local_id !== id);
        delete photoStore[id];
        saveToStorage();
        savePhotos();
        renderTable();
    }
}

function generateForm(data = null) {
    formFields.innerHTML = '';

    // ── Photo Upload Section ─────────────────────────────────────────────────
    const photoSection = document.createElement('div');
    photoSection.className = 'photo-upload-section';
    const existingPhoto = data ? getPhoto(data._local_id) : null;

    photoSection.innerHTML = `
        <div class="photo-upload-label">Foto Murid</div>
        <div class="photo-upload-box" id="photo-upload-box" title="Klik untuk muat naik foto">
            ${existingPhoto
            ? `<img src="${existingPhoto}" id="photo-preview" class="photo-preview-img">`
            : `<div id="photo-placeholder" class="photo-placeholder-inner">
                    <i data-lucide="camera" style="width:32px;height:32px;color:var(--text-muted);"></i>
                    <span>Klik untuk muat naik foto</span>
                   </div>
                   <img id="photo-preview" class="photo-preview-img" style="display:none;">`
        }
        </div>
        <input type="file" id="photo-file-input" accept="image/*" style="display:none;">
        <div style="font-size:0.78rem;color:var(--text-muted);margin-top:0.4rem;">Format: JPG, PNG, WEBP (maks 2MB)</div>`;

    formFields.appendChild(photoSection);

    // Bind photo upload interaction
    setTimeout(() => {
        const box = document.getElementById('photo-upload-box');
        const input = document.getElementById('photo-file-input');
        const prev = document.getElementById('photo-preview');
        const plac = document.getElementById('photo-placeholder');

        box.addEventListener('click', () => input.click());
        input.addEventListener('change', (e) => {
            const file = e.target.files[0];
            if (!file) return;
            if (file.size > 2 * 1024 * 1024) {
                alert('Fail terlalu besar. Sila pilih gambar di bawah 2MB.');
                return;
            }
            const reader = new FileReader();
            reader.onload = (ev) => {
                prev.src = ev.target.result;
                prev.style.display = 'block';
                if (plac) plac.style.display = 'none';
            };
            reader.readAsDataURL(file);
        });
        lucide.createIcons();
    }, 0);

    // ── Data Fields ──────────────────────────────────────────────────────────
    const priority = ['NAMA', 'NO. PENGENALAN', 'JENIS PENGENALAN', 'TARIKH LAHIR', 'JANTINA', 'KAUM', 'AGAMA', 'WARGANEGARA',
        'TAHUN / TINGKATAN', 'NAMA KELAS', 'STATUS PENGAJIAN', 'NAMA GURU KELAS',
        'PENJAGA 1', 'HUBUNGAN PENJAGA 1', 'NO. TEL. BIMBIT PENJAGA 1',
        'ALAMAT 1', 'ALAMAT 2', 'ALAMAT 3', 'POSKOD', 'BANDAR', 'NEGERI'];
    const colsToShow = [...priority.filter(c => columns.includes(c)),
    ...columns.filter(c => !priority.includes(c) && c !== 'BIL.' && c !== 'ID MURID')];

    colsToShow.forEach(col => {
        const group = document.createElement('div');
        group.className = 'form-group';
        const label = document.createElement('label'); label.textContent = col;
        const input = document.createElement('input');
        input.name = col;
        input.value = data ? (data[col] || '') : '';
        group.appendChild(label); group.appendChild(input);
        formFields.appendChild(group);
    });
}

studentForm.addEventListener('submit', (e) => {
    e.preventDefault();
    const fd = new FormData(studentForm);
    const updated = {};
    fd.forEach((val, key) => { updated[key] = val; });

    // Save photo if a new one was selected
    const prevEl = document.getElementById('photo-preview');
    if (prevEl && prevEl.src && prevEl.src.startsWith('data:')) {
        const targetId = currentEditId || (Math.max(...studentData.map(s => s._local_id), 0) + 1);
        photoStore[targetId] = prevEl.src;
        savePhotos();
    }

    if (currentEditId) {
        const idx = studentData.findIndex(s => s._local_id === currentEditId);
        studentData[idx] = { ...studentData[idx], ...updated };
    } else {
        updated._local_id = Math.max(...studentData.map(s => s._local_id), 0) + 1;
        updated['BIL.'] = studentData.length + 1;
        studentData.push(updated);
        populateFilters();
    }
    saveToStorage();
    closeModal();
    renderTable();
});

function closeModal() { studentModal.style.display = 'none'; }

// ─── Change File ──────────────────────────────────────────────────────────────
function changeFile() {
    if (confirm('Ini akan mengganti semua data sedia ada dengan fail baru. Teruskan?')) {
        clearStorage();
        studentData = []; columns = []; photoStore = {};
        uploadSection.style.display = '';
        dataControls.style.display = 'none';
        tableView.style.display = 'none';
        noData.style.display = '';
        uploadInput.value = '';
        uploadInput.click();
    }
}

// ─── Export ───────────────────────────────────────────────────────────────────
exportBtn.addEventListener('click', () => {
    const exportData = studentData.map(({ _local_id, ...rest }) => rest);
    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Murid');
    XLSX.writeFile(wb, `Data_Murid_${new Date().toISOString().slice(0, 10)}.xlsx`);
});

// Close modals on outside click
window.addEventListener('click', (e) => {
    if (e.target === studentModal) closeModal();
    if (e.target === profileModal) closeProfile();
});
