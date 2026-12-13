const DB_NAME = 'ProjectVaultDB';
const DB_VERSION = 2;
const STORE_NAME = 'projects';
const SETTINGS_STORE = 'settings';

const DEFAULT_GAS_URL = '';

let dbInstance = null;
let allProjects = [];
let gasWebAppUrl = DEFAULT_GAS_URL;
let isAdminLoggedIn = sessionStorage.getItem('pv_admin_logged') === 'true';
let removeExistingFileFlag = false;
let currentDetailSnippets = [];

let secretClickCount = 0;
let secretClickTimer = null;

const GAS_TEMPLATE_CODE = `// ============================================================
// N2Repository - Backend (Code.gs)
// ============================================================
const SHEET_NAME = 'N2Repository_DB';
const LOG_SHEET_NAME = 'log';
const DRIVE_FOLDER_NAME = 'N2Repository_Files';
const TIMEZONE = 'Asia/Jakarta';

const HEADERS = [
  'id', 'title', 'description', 'requireAuth', 'accessUser', 'accessPass',
  'textSnippets', 'externalLinks', 'fileName', 'fileSize', 'fileType',
  'fileDriveId', 'fileDownloadUrl', 'createdAt'
];

const LOG_HEADERS = ['Tanggal', 'Waktu', 'Aktivitas', 'Detail', 'Aktor'];

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET_NAME);
    sheet.appendRow(LOG_HEADERS);
    sheet.getRange(1, 1, 1, LOG_HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function appendActivityLog(activity, detail, actor) {
  const logSheet = getOrCreateLogSheet();
  const now = new Date();
  const tanggal = Utilities.formatDate(now, TIMEZONE, 'dd/MM/yyyy');
  const waktu = Utilities.formatDate(now, TIMEZONE, 'HH:mm:ss') + ' WIB';
  logSheet.appendRow([
    tanggal,
    waktu,
    String(activity || '-'),
    String(detail || '-'),
    String(actor || 'admin')
  ]);
}

function getOrCreateFolder() {
  const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(DRIVE_FOLDER_NAME);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Mengambil semua data repository dari Google Sheets
function doGet(e) {
  try {
    const sheet = getOrCreateSheet();
    getOrCreateLogSheet(); // Pastikan sheet 'log' otomatis terbuat
    const data = sheet.getDataRange().getValues();
    const projects = [];

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;

      let textSnippets = [];
      let externalLinks = [];
      try { textSnippets = JSON.parse(row[6] || '[]'); } catch (_) {}
      try { externalLinks = JSON.parse(row[7] || '[]'); } catch (_) {}

      projects.push({
        id: String(row[0]),
        title: String(row[1] || ''),
        description: String(row[2] || ''),
        requireAuth: row[3] === true || String(row[3]).toLowerCase() === 'true',
        accessUser: String(row[4] || ''),
        accessPass: String(row[5] || ''),
        textSnippets: textSnippets,
        externalLinks: externalLinks,
        fileName: row[8] ? String(row[8]) : null,
        fileSize: Number(row[9] || 0),
        fileType: row[10] ? String(row[10]) : null,
        fileDriveId: row[11] ? String(row[11]) : null,
        fileDownloadUrl: row[12] ? String(row[12]) : null,
        createdAt: Number(row[13] || Date.now())
      });
    }

    projects.sort(function(a, b) { return b.createdAt - a.createdAt; });
    return jsonResponse({ status: 'success', projects: projects });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

// Menyimpan, mengedit, menghapus repository, dan mencatat log aktivitas
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);

    // Pencatatan log langsung dari frontend (Login Admin / Logout Admin)
    if (payload.action === 'log') {
      appendActivityLog(payload.activity, payload.detail, payload.actor);
      return jsonResponse({ status: 'success', message: 'Logged' });
    }

    const sheet = getOrCreateSheet();
    const data = sheet.getDataRange().getValues();

    if (payload.action === 'delete') {
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(payload.id)) {
          const deletedTitle = String(data[i][1] || payload.id);
          const driveId = data[i][11];
          if (driveId) {
            try { DriveApp.getFileById(String(driveId)).setTrashed(true); } catch (_) {}
          }
          sheet.deleteRow(i + 1);
          appendActivityLog('Hapus Repository', deletedTitle + ' (ID: ' + payload.id + ')', 'admin');
          return jsonResponse({ status: 'success', message: 'Deleted' });
        }
      }
      return jsonResponse({ status: 'success', message: 'Not found' });
    }

    if (payload.action === 'save') {
      const p = payload.project;
      let rowIndex = -1;
      let existingDriveId = p.fileDriveId || '';
      let existingDownloadUrl = p.fileDownloadUrl || '';

      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(p.id)) {
          rowIndex = i + 1;
          existingDriveId = data[i][11] ? String(data[i][11]) : '';
          existingDownloadUrl = data[i][12] ? String(data[i][12]) : '';
          break;
        }
      }

      // Hapus file lama di Drive jika diminta atau jika ada file baru yang diunggah
      if ((payload.removeFile || payload.fileBase64) && existingDriveId) {
        try { DriveApp.getFileById(existingDriveId).setTrashed(true); } catch (_) {}
        existingDriveId = '';
        existingDownloadUrl = '';
      }

      let finalFileName = payload.removeFile ? '' : (p.fileName || '');
      let finalFileSize = payload.removeFile ? 0 : (p.fileSize || 0);
      let finalFileType = payload.removeFile ? '' : (p.fileType || '');

      // Simpan file baru ke folder Google Drive
      if (payload.fileBase64 && p.fileName) {
        const folder = getOrCreateFolder();
        const bytes = Utilities.base64Decode(payload.fileBase64);
        const blob = Utilities.newBlob(bytes, p.fileType || 'application/octet-stream', p.fileName);
        const driveFile = folder.createFile(blob);
        driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        existingDriveId = driveFile.getId();
        existingDownloadUrl = 'https://drive.google.com/uc?export=download&id=' + existingDriveId;
        finalFileName = p.fileName;
        finalFileSize = p.fileSize || bytes.length;
        finalFileType = p.fileType || 'application/octet-stream';
      }

      const rowValues = [
        p.id,
        p.title,
        p.description,
        !!p.requireAuth,
        p.accessUser || '',
        p.accessPass || '',
        JSON.stringify(p.textSnippets || []),
        JSON.stringify(p.externalLinks || []),
        finalFileName,
        finalFileSize,
        finalFileType,
        existingDriveId,
        existingDownloadUrl,
        p.createdAt || Date.now()
      ];

      if (rowIndex > 0) {
        sheet.getRange(rowIndex, 1, 1, HEADERS.length).setValues([rowValues]);
        appendActivityLog('Edit Repository', p.title + ' (ID: ' + p.id + ')', 'admin');
      } else {
        sheet.appendRow(rowValues);
        appendActivityLog('Tambah Repository', p.title + ' (ID: ' + p.id + ')', 'admin');
      }

      return jsonResponse({
        status: 'success',
        fileDriveId: existingDriveId || null,
        fileDownloadUrl: existingDownloadUrl || null
      });
    }

    return jsonResponse({ status: 'error', message: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}`;

function getProjectTexts(proj) {
    if (Array.isArray(proj.textSnippets) && proj.textSnippets.length > 0) {
        return proj.textSnippets.filter(t => t && t.content && t.content.trim() !== '');
    }
    if (proj.textSnippet && proj.textSnippet.trim() !== '') {
        return [{ title: 'Teks / Source Code #1', content: proj.textSnippet }];
    }
    return [];
}

function getProjectLinks(proj) {
    if (Array.isArray(proj.externalLinks) && proj.externalLinks.length > 0) {
        return proj.externalLinks.filter(l => l && l.url && l.url.trim() !== '');
    }
    if (proj.externalLink && proj.externalLink.trim() !== '') {
        return [{ label: '', url: proj.externalLink.trim() }];
    }
    return [];
}

function isProjectProtected(proj) {
    if (typeof proj.requireAuth === 'boolean') {
        return proj.requireAuth;
    }
    return !!(proj.accessUser && proj.accessUser.trim() !== '');
}

// Membuka koneksi IndexedDB
function initDB() {
    return new Promise((resolve, reject) => {
        const request = indexedDB.open(DB_NAME, DB_VERSION);

        request.onupgradeneeded = (event) => {
            const db = event.target.result;
            if (!db.objectStoreNames.contains(STORE_NAME)) {
                db.createObjectStore(STORE_NAME, { keyPath: 'id' });
            }
            if (!db.objectStoreNames.contains(SETTINGS_STORE)) {
                db.createObjectStore(SETTINGS_STORE, { keyPath: 'key' });
            }
        };

        request.onsuccess = (event) => {
            dbInstance = event.target.result;
            resolve(dbInstance);
        };

        request.onerror = (event) => {
            console.error('IndexedDB Error:', event.target.error);
            reject(event.target.error);
        };
    });
}

function getSettingFromDB(key) {
    return new Promise((resolve) => {
        try {
            const tx = dbInstance.transaction(SETTINGS_STORE, 'readonly');
            const store = tx.objectStore(SETTINGS_STORE);
            const req = store.get(key);
            req.onsuccess = () => resolve(req.result ? req.result.value : null);
            req.onerror = () => resolve(null);
        } catch (_) {
            resolve(null);
        }
    });
}

function saveSettingToDB(key, value) {
    return new Promise((resolve, reject) => {
        const tx = dbInstance.transaction(SETTINGS_STORE, 'readwrite');
        const store = tx.objectStore(SETTINGS_STORE);
        const req = store.put({ key, value });
        req.onsuccess = () => resolve(true);
        req.onerror = () => reject(req.error);
    });
}

function getAllProjectsFromDB() {
    return new Promise((resolve, reject) => {
        const tx = dbInstance.transaction(STORE_NAME, 'readonly');
        const store = tx.objectStore(STORE_NAME);
        const req = store.getAll();

        req.onsuccess = () => {
            const sorted = (req.result || []).sort((a, b) => b.createdAt - a.createdAt);
            resolve(sorted);
        };
        req.onerror = () => reject(req.error);
    });
}

function saveProjectToDB(projectObj) {
    return new Promise((resolve, reject) => {
        const tx = dbInstance.transaction(STORE_NAME, 'readwrite');
        const store = tx.objectStore(STORE_NAME);
        const req = store.put(projectObj);

        req.onsuccess = () => resolve(true);
        req.onerror = () => reject(req.error);
    });
}

function deleteProjectFromDB(id) {
    return new Promise((resolve, reject) => {
        const tx = dbInstance.transaction(STORE_NAME, 'readwrite');
        const store = tx.objectStore(STORE_NAME);
        const req = store.delete(id);

        req.onsuccess = () => resolve(true);
        req.onerror = () => reject(req.error);
    });
}

async function seedInitialProjectsIfEmpty() {
    const existing = await getAllProjectsFromDB();
    if (existing.length > 0) {
        allProjects = existing;
        return;
    }

    const sampleContent = "=========================================\n" +
                          "PANDUAN INSTALASI & SOURCE CODE PROJEK\n" +
                          "=========================================\n\n" +
                          "Selamat! File ini berhasil diunduh langsung dari penyimpanan IndexedDB ProjectVault.\n" +
                          "Kredensial projek ini menggunakan default: user / user 123\n";
    const sampleBlob = new Blob([sampleContent], { type: 'text/plain;charset=utf-8' });

    const demoProject = {
        id: 'proj_' + Date.now(),
        title: 'Starter Kit Web E-Commerce Fullstack',
        description: 'Repository lengkap berisi template konfigurasi database, API endpoint dokumentasi, serta paket panduan instalasi yang siap diunduh.',
        requireAuth: true,
        accessUser: 'user',
        accessPass: 'user 123',
        textSnippets: [
            {
                title: 'Konfigurasi Environment (.env)',
                content: `DB_HOST=localhost\nDB_PORT=5432\nDB_USER=postgres\nDB_PASS=secret_vault_2025\nJWT_SECRET=super_secure_token_key`
            },
            {
                title: 'Perintah Instalasi Terminal',
                content: `npm install\nnpm run build\nnpm run dev`
            }
        ],
        externalLinks: [
            { label: 'Repository GitHub', url: 'https://github.com/tailwindlabs/tailwindcss' },
            { label: 'Dokumentasi Resmi', url: 'https://tailwindcss.com/docs' }
        ],
        textSnippet: `DB_HOST=localhost\nDB_PORT=5432`,
        externalLink: 'https://github.com/tailwindlabs/tailwindcss',
        fileData: sampleBlob,
        fileName: 'Paket_Instalasi_Ecommerce_v1.txt',
        fileSize: sampleBlob.size,
        fileType: 'text/plain',
        createdAt: Date.now()
    };

    await saveProjectToDB(demoProject);
    allProjects = await getAllProjectsFromDB();
}

function updateNavbarAuth() {
    const navAuth = document.getElementById('nav-auth-section');
    if (isAdminLoggedIn) {
        navAuth.innerHTML = `
            <div class="flex items-center gap-2">
                <button onclick="openStorageModal()" class="text-xs sm:text-sm px-3 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-slate-300 border border-slate-800 transition flex items-center gap-2" title="Lihat lokasi penyimpanan file">
                    <i class="fa-solid fa-database text-amber-400"></i>
                    <span class="hidden md:inline">Lokasi File & DB</span>
                </button>
                <button onclick="switchView('admin')" class="text-xs sm:text-sm px-3.5 py-2 rounded-xl bg-brand-600 hover:bg-brand-500 text-white font-medium transition flex items-center gap-2 shadow-lg shadow-brand-600/20">
                    <i class="fa-solid fa-gauge-high"></i>
                    <span>Panel Admin</span>
                </button>
                <button onclick="handleAdminLogout()" class="text-xs sm:text-sm px-3 py-2 rounded-xl bg-rose-500/10 hover:bg-rose-500/20 text-rose-400 border border-rose-500/20 transition" title="Logout Admin">
                    <i class="fa-solid fa-right-from-bracket"></i>
                </button>
            </div>
        `;
    } else {
        navAuth.innerHTML = '';
    }
}

function triggerHiddenAdminAccess() {
    if (isAdminLoggedIn) {
        switchView('admin');
    } else {
        openModal('modal-admin-login');
    }
}

function handleSecretFooterClick() {
    secretClickCount++;
    clearTimeout(secretClickTimer);
    if (secretClickCount >= 5) {
        secretClickCount = 0;
        triggerHiddenAdminAccess();
        return;
    }
    secretClickTimer = setTimeout(() => {
        secretClickCount = 0;
    }, 2000);
}

document.addEventListener('keydown', function(e) {
    if (e.ctrlKey && e.shiftKey && e.key.toLowerCase() === 'l') {
        e.preventDefault();
        triggerHiddenAdminAccess();
    }
});

function checkAdminUrlTrigger() {
    const hash = window.location.hash.toLowerCase();
    const params = new URLSearchParams(window.location.search);
    if (hash === '#admin' || hash === '#login' || params.has('admin')) {
        triggerHiddenAdminAccess();
    }
}
window.addEventListener('hashchange', checkAdminUrlTrigger);

function switchView(viewName) {
    const dashView = document.getElementById('view-dashboard');
    const adminView = document.getElementById('view-admin');

    if (viewName === 'admin') {
        if (!isAdminLoggedIn) {
            openModal('modal-admin-login');
            return;
        }
        dashView.classList.add('hidden');
        adminView.classList.remove('hidden');
        document.getElementById('apps-script-code').textContent = GAS_TEMPLATE_CODE;
        document.getElementById('gsheet-url-input').value = gasWebAppUrl || '';
        updateGSheetUIStatus();
        renderAdminTable();
    } else {
        adminView.classList.add('hidden');
        dashView.classList.remove('hidden');
        renderProjects();
    }
}

function switchAdminTab(tabName) {
    const tabRepos = document.getElementById('admin-tab-repos');
    const tabGsheet = document.getElementById('admin-tab-gsheet');
    const btnRepos = document.getElementById('tab-btn-repos');
    const btnGsheet = document.getElementById('tab-btn-gsheet');

    if (tabName === 'gsheet') {
        tabRepos.classList.add('hidden');
        tabGsheet.classList.remove('hidden');

        btnGsheet.className = 'px-4 py-2.5 rounded-xl text-sm font-medium transition flex items-center gap-2 bg-emerald-600 text-white shadow-lg shadow-emerald-600/20';
        btnRepos.className = 'px-4 py-2.5 rounded-xl text-sm font-medium transition flex items-center gap-2 bg-slate-900 text-slate-400 hover:text-white border border-slate-800 hover:border-slate-700';

        document.getElementById('apps-script-code').textContent = GAS_TEMPLATE_CODE;
        document.getElementById('gsheet-url-input').value = gasWebAppUrl || '';
        updateGSheetUIStatus();
    } else {
        tabGsheet.classList.add('hidden');
        tabRepos.classList.remove('hidden');

        btnRepos.className = 'px-4 py-2.5 rounded-xl text-sm font-medium transition flex items-center gap-2 bg-brand-600 text-white shadow-lg shadow-brand-600/20';
        btnGsheet.className = 'px-4 py-2.5 rounded-xl text-sm font-medium transition flex items-center gap-2 bg-slate-900 text-slate-400 hover:text-white border border-slate-800 hover:border-slate-700';

        renderAdminTable();
    }
}

function formatBytes(bytes) {
    if (!bytes || bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}

function formatDate(timestamp) {
    return new Date(timestamp).toLocaleDateString('id-ID', {
        day: 'numeric', month: 'short', year: 'numeric',
        hour: '2-digit', minute: '2-digit'
    });
}

// Render Grid Projek untuk User
function renderProjects() {
    const grid = document.getElementById('user-projects-grid');
    const query = (document.getElementById('search-input')?.value || '').toLowerCase();

    const filtered = allProjects.filter(p => 
        p.title.toLowerCase().includes(query) || 
        p.description.toLowerCase().includes(query)
    );

    if (filtered.length === 0) {
        grid.innerHTML = `
            <div class="col-span-full py-16 text-center bg-slate-900/40 border border-slate-800/80 rounded-2xl">
                <div class="w-14 h-14 rounded-2xl bg-slate-800/80 text-slate-500 flex items-center justify-center mx-auto mb-3">
                    <i class="fa-solid fa-folder-open text-2xl"></i>
                </div>
                <h3 class="text-base font-semibold text-slate-300">Belum Ada Projek Ditemukan</h3>
                <p class="text-xs text-slate-500 mt-1">Belum ada repository projek yang tersedia saat ini.</p>
            </div>
        `;
        return;
    }

    grid.innerHTML = filtered.map(proj => {
        const hasFile = !!proj.fileName;
        const textsList = getProjectTexts(proj);
        const linksList = getProjectLinks(proj);
        const locked = isProjectProtected(proj);

        return `
            <div class="group bg-slate-900/90 hover:bg-slate-900 border border-slate-800 hover:border-brand-500/50 rounded-2xl p-6 flex flex-col justify-between transition duration-200 shadow-lg hover:shadow-brand-500/5">
                <div>
                    <div class="flex items-center justify-between gap-2 mb-4">
                        ${locked ? `
                            <span class="inline-flex items-center gap-1.5 text-[11px] font-medium px-2.5 py-1 rounded-full bg-amber-500/10 text-amber-400 border border-amber-500/20">
                                <i class="fa-solid fa-lock text-[10px]"></i> Akses Terkunci
                            </span>
                        ` : `
                            <span class="inline-flex items-center gap-1.5 text-[11px] font-medium px-2.5 py-1 rounded-full bg-emerald-500/10 text-emerald-400 border border-emerald-500/20">
                                <i class="fa-solid fa-lock-open text-[10px]"></i> Akses Publik (Tanpa Login)
                            </span>
                        `}
                        <span class="text-[11px] text-slate-500">${formatDate(proj.createdAt)}</span>
                    </div>

                    <h3 class="text-lg font-bold text-white group-hover:text-brand-400 transition line-clamp-1">${escapeHtml(proj.title)}</h3>
                    <p class="text-xs text-slate-400 mt-2 line-clamp-3 leading-relaxed">${escapeHtml(proj.description)}</p>
                </div>

                <div class="mt-6 pt-4 border-t border-slate-800/80 space-y-4">
                    <!-- Indikator Isi Repository -->
                    <div class="flex flex-wrap items-center gap-2 text-[11px]">
                        ${hasFile ? `
                            <span class="px-2 py-1 rounded-md bg-slate-800 text-amber-300 flex items-center gap-1">
                                <i class="fa-solid fa-file-arrow-down"></i> File (${formatBytes(proj.fileSize)})
                            </span>
                        ` : ''}
                        ${textsList.length > 0 ? `
                            <span class="px-2 py-1 rounded-md bg-slate-800 text-brand-300 flex items-center gap-1">
                                <i class="fa-solid fa-code"></i> ${textsList.length} Teks/Code
                            </span>
                        ` : ''}
                        ${linksList.length > 0 ? `
                            <span class="px-2 py-1 rounded-md bg-slate-800 text-sky-300 flex items-center gap-1">
                                <i class="fa-solid fa-link"></i> ${linksList.length} Link
                            </span>
                        ` : ''}
                    </div>

                    <button onclick="promptUserProjectLogin('${proj.id}')" class="w-full py-2.5 px-4 rounded-xl bg-slate-800 group-hover:bg-brand-600 text-slate-200 group-hover:text-white font-medium text-xs transition flex items-center justify-center gap-2">
                        <i class="fa-solid ${locked ? 'fa-key' : 'fa-folder-open'}"></i> ${locked ? 'Buka' : 'Lihat Isi Projek'}
                    </button>
                </div>
            </div>
        `;
    }).join('');
}

function renderAdminTable() {
    const tbody = document.getElementById('admin-projects-tbody');
    const countBadge = document.getElementById('admin-project-count');
    countBadge.textContent = `${allProjects.length} Projek`;

    if (allProjects.length === 0) {
        tbody.innerHTML = `
            <tr>
                <td colspan="5" class="py-10 text-center text-slate-500 text-sm">
                    Belum ada projek. Klik tombol <strong>Tambah Repository Baru</strong> di kanan atas.
                </td>
            </tr>
        `;
        return;
    }

    tbody.innerHTML = allProjects.map(proj => {
        const badges = [];
        const textsList = getProjectTexts(proj);
        const linksList = getProjectLinks(proj);
        const locked = isProjectProtected(proj);

        if (proj.fileName) badges.push(`<span class="px-2 py-0.5 rounded bg-amber-500/10 text-amber-300 border border-amber-500/20 text-xs"><i class="fa-solid fa-paperclip mr-1"></i>${escapeHtml(proj.fileName)} (${formatBytes(proj.fileSize)})</span>`);
        if (textsList.length > 0) badges.push(`<span class="px-2 py-0.5 rounded bg-brand-500/10 text-brand-300 border border-brand-500/20 text-xs">${textsList.length} Teks</span>`);
        if (linksList.length > 0) badges.push(`<span class="px-2 py-0.5 rounded bg-sky-500/10 text-sky-300 border border-sky-500/20 text-xs">${linksList.length} Link</span>`);

        return `
            <tr class="hover:bg-slate-800/40 transition">
                <td class="py-4 px-6 max-w-xs">
                    <p class="font-semibold text-white truncate">${escapeHtml(proj.title)}</p>
                    <p class="text-xs text-slate-400 truncate mt-0.5">${escapeHtml(proj.description)}</p>
                </td>
                <td class="py-4 px-6">
                    ${locked ? `
                        <div class="inline-flex flex-col gap-1 bg-slate-950 px-3 py-1.5 rounded-lg border border-slate-800 font-mono text-xs">
                            <div><span class="text-slate-500">User:</span> <span class="text-emerald-400">${escapeHtml(proj.accessUser)}</span></div>
                            <div><span class="text-slate-500">Pass:</span> <span class="text-emerald-400">${escapeHtml(proj.accessPass)}</span></div>
                        </div>
                    ` : `
                        <span class="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-emerald-500/10 text-emerald-400 border border-emerald-500/20 text-xs font-medium">
                            <i class="fa-solid fa-globe"></i> Publik (Tanpa Login)
                        </span>
                    `}
                </td>
                <td class="py-4 px-6">
                    <div class="flex flex-wrap gap-1.5">
                        ${badges.length > 0 ? badges.join('') : '<span class="text-xs text-slate-500">Kosong</span>'}
                    </div>
                </td>
                <td class="py-4 px-6 text-xs text-slate-400 whitespace-nowrap">
                    ${formatDate(proj.createdAt)}
                </td>
                <td class="py-4 px-6 text-right whitespace-nowrap">
                    <div class="inline-flex items-center gap-2">
                        <button onclick="openProjectDetailDirect('${proj.id}')" class="p-2 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-300 transition" title="Lihat Isi">
                            <i class="fa-solid fa-eye"></i>
                        </button>
                        <button onclick="openProjectFormModal('${proj.id}')" class="p-2 rounded-lg bg-brand-500/10 hover:bg-brand-500/20 text-brand-400 border border-brand-500/20 transition" title="Edit Projek & Kredensial">
                            <i class="fa-solid fa-pen-to-square"></i>
                        </button>
                        <button onclick="handleDeleteProject('${proj.id}')" class="p-2 rounded-lg bg-rose-500/10 hover:bg-rose-500/20 text-rose-400 border border-rose-500/20 transition" title="Hapus Projek">
                            <i class="fa-solid fa-trash-can"></i>
                        </button>
                    </div>
                </td>
            </tr>
        `;
    }).join('');
}

async function sendActivityLogToGSheet(activity, detail, actor = 'admin') {
    if (!gasWebAppUrl) return;
    try {
        await fetch(gasWebAppUrl, {
            method: 'POST',
            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
            body: JSON.stringify({
                action: 'log',
                activity: activity,
                detail: detail,
                actor: actor
            })
        });
    } catch (err) {
        console.error('Gagal mengirim log aktivitas:', err);
    }
}

function handleAdminLogin(e) {
    e.preventDefault();
    const u = document.getElementById('admin-user-input').value.trim();
    const p = document.getElementById('admin-pass-input').value;

    if (u === 'ntwoodevadmin' && p === 'wCFn2Repo*') {
        isAdminLoggedIn = true;
        sessionStorage.setItem('pv_admin_logged', 'true');
        closeModal('modal-admin-login');
        updateNavbarAuth();
        switchView('admin');
        sendActivityLogToGSheet('Login Admin', 'Masuk ke Panel Admin', u);
        showToast('Berhasil login sebagai Administrator!', 'success');
    } else {
        showToast('Username atau Password Admin salah!', 'error');
    }
}

function handleAdminLogout() {
    sendActivityLogToGSheet('Logout Admin', 'Keluar dari sesi Panel Admin', 'admin');
    isAdminLoggedIn = false;
    sessionStorage.removeItem('pv_admin_logged');
    if (window.location.hash) {
        history.replaceState(null, '', window.location.pathname + window.location.search);
    }
    updateNavbarAuth();
    switchView('dashboard');
    showToast('Sesi Admin telah diakhiri.', 'info');
}

function toggleProjectAuthFields() {
    const useAuth = document.getElementById('proj-use-auth').checked;
    const fieldsContainer = document.getElementById('proj-auth-fields');
    const defaultBtn = document.getElementById('btn-default-creds');
    const helperText = document.getElementById('proj-auth-helper');
    const userInp = document.getElementById('proj-user');
    const passInp = document.getElementById('proj-pass');

    if (useAuth) {
        fieldsContainer.classList.remove('hidden');
        defaultBtn.classList.remove('hidden');
        userInp.required = true;
        passInp.required = true;
        helperText.textContent = 'User harus memasukkan username & password di bawah ini saat ingin mengakses detail repository.';
    } else {
        fieldsContainer.classList.add('hidden');
        defaultBtn.classList.add('hidden');
        userInp.required = false;
        passInp.required = false;
        helperText.textContent = 'Mode Publik.';
    }
}

function fillDefaultUserCreds() {
    document.getElementById('proj-use-auth').checked = true;
    toggleProjectAuthFields();
    document.getElementById('proj-user').value = 'user';
    document.getElementById('proj-pass').value = 'user 123';
    showToast('Kredensial diisi ke default: user / user 123', 'info');
}

function addTextSnippetInput(titleVal = '', contentVal = '') {
    const container = document.getElementById('proj-texts-container');
    const item = document.createElement('div');
    item.className = 'proj-text-item p-3 rounded-xl bg-slate-950/70 border border-slate-800 space-y-2 relative';
    item.innerHTML = `
        <div class="flex items-center justify-between gap-2">
            <input type="text" placeholder="Judul / Label Teks (Opsional, misal: Konfigurasi .env)" value="${escapeHtml(titleVal)}"
                class="proj-text-title w-full px-3 py-1.5 bg-slate-900 border border-slate-800 rounded-lg text-xs text-white focus:outline-none focus:border-brand-500">
            <button type="button" onclick="removeDynamicItem(this, 'proj-texts-container')" class="px-2.5 py-1.5 rounded-lg bg-rose-500/10 hover:bg-rose-500/20 text-rose-400 border border-rose-500/20 text-xs transition shrink-0" title="Hapus blok teks ini">
                <i class="fa-solid fa-trash-can"></i>
            </button>
        </div>
        <textarea rows="3" placeholder="Paste kode program, panduan instalasi, token, atau catatan penting di sini..."
            class="proj-text-content w-full px-3 py-2 bg-slate-900 border border-slate-800 rounded-lg text-xs font-mono text-slate-200 focus:outline-none focus:border-brand-500">${escapeHtml(contentVal)}</textarea>
    `;
    container.appendChild(item);
}

function addLinkInput(labelVal = '', urlVal = '') {
    const container = document.getElementById('proj-links-container');
    const item = document.createElement('div');
    item.className = 'proj-link-item flex flex-col sm:flex-row items-stretch sm:items-center gap-2 p-2.5 rounded-xl bg-slate-950/70 border border-slate-800';
    item.innerHTML = `
        <input type="text" placeholder="Nama Link (Opsional, misal: Demo / GitHub)" value="${escapeHtml(labelVal)}"
            class="proj-link-label sm:w-2/5 px-3 py-2 bg-slate-900 border border-slate-800 rounded-lg text-xs text-white focus:outline-none focus:border-sky-500">
        <div class="flex items-center gap-2 flex-1">
            <input type="url" placeholder="https://github.com/... atau https://drive.google.com/..." value="${escapeHtml(urlVal)}"
                class="proj-link-url w-full px-3 py-2 bg-slate-900 border border-slate-800 rounded-lg text-xs text-white font-mono focus:outline-none focus:border-sky-500">
            <button type="button" onclick="removeDynamicItem(this, 'proj-links-container')" class="px-2.5 py-2 rounded-lg bg-rose-500/10 hover:bg-rose-500/20 text-rose-400 border border-rose-500/20 text-xs transition shrink-0" title="Hapus link ini">
                <i class="fa-solid fa-trash-can"></i>
            </button>
        </div>
    `;
    container.appendChild(item);
}

function removeDynamicItem(btn, containerId) {
    const container = document.getElementById(containerId);
    const item = btn.closest(containerId === 'proj-texts-container' ? '.proj-text-item' : '.proj-link-item');
    if (!item) return;

    if (container.children.length <= 1) {
        item.querySelectorAll('input, textarea').forEach(inp => inp.value = '');
        return;
    }
    item.remove();
}

function validateFileSize(input) {
    const infoEl = document.getElementById('file-selected-info');
    if (!input.files || input.files.length === 0) {
        infoEl.textContent = 'Batas ukuran maksimal: 20 MB';
        infoEl.className = 'text-[11px] text-slate-500';
        return;
    }

    const file = input.files[0];
    const maxBytes = 20 * 1024 * 1024; // 20 MB

    if (file.size > maxBytes) {
        showToast(`Ukuran file terlalu besar (${formatBytes(file.size)}). Maksimal adalah 20 MB!`, 'error');
        input.value = '';
        infoEl.textContent = 'File ditolak! Pilih file di bawah 20 MB.';
        infoEl.className = 'text-[11px] text-rose-400 font-semibold';
        return;
    }

    infoEl.textContent = `File terpilih: ${file.name} (${formatBytes(file.size)})`;
    infoEl.className = 'text-[11px] text-emerald-400 font-medium';
}

function markRemoveExistingFile() {
    removeExistingFileFlag = true;
    document.getElementById('existing-file-badge').classList.add('hidden');
    showToast('File lama akan dihapus saat Anda menyimpan perubahan.', 'info');
}

function openProjectFormModal(projectId = null) {
    const form = document.getElementById('project-form');
    form.reset();
    removeExistingFileFlag = false;

    const titleEl = document.getElementById('form-modal-title');
    const existingFileBadge = document.getElementById('existing-file-badge');
    const fileInfo = document.getElementById('file-selected-info');
    const textsContainer = document.getElementById('proj-texts-container');
    const linksContainer = document.getElementById('proj-links-container');

    textsContainer.innerHTML = '';
    linksContainer.innerHTML = '';
    fileInfo.textContent = 'Batas ukuran maksimal: 20 MB';
    fileInfo.className = 'text-[11px] text-slate-500';

    if (projectId) {
        const proj = allProjects.find(p => p.id === projectId);
        if (!proj) return;

        titleEl.textContent = 'Edit Repository Projek & Kredensial';
        document.getElementById('proj-id').value = proj.id;
        document.getElementById('proj-title').value = proj.title;
        document.getElementById('proj-desc').value = proj.description;

        const locked = isProjectProtected(proj);
        document.getElementById('proj-use-auth').checked = locked;
        document.getElementById('proj-user').value = proj.accessUser || 'user';
        document.getElementById('proj-pass').value = proj.accessPass || 'user 123';
        toggleProjectAuthFields();

        const existingTexts = getProjectTexts(proj);
        if (existingTexts.length > 0) {
            existingTexts.forEach(t => addTextSnippetInput(t.title || '', t.content || ''));
        } else {
            addTextSnippetInput();
        }

        const existingLinks = getProjectLinks(proj);
        if (existingLinks.length > 0) {
            existingLinks.forEach(l => addLinkInput(l.label || '', l.url || ''));
        } else {
            addLinkInput();
        }

        if (proj.fileName) {
            existingFileBadge.classList.remove('hidden');
            document.getElementById('existing-file-name').textContent = `${proj.fileName} (${formatBytes(proj.fileSize)})`;
        } else {
            existingFileBadge.classList.add('hidden');
        }
    } else {
        titleEl.textContent = 'Repository Project Baru';
        document.getElementById('proj-id').value = '';
        document.getElementById('proj-use-auth').checked = true;
        document.getElementById('proj-user').value = 'user';
        document.getElementById('proj-pass').value = 'user 123';
        toggleProjectAuthFields();

        addTextSnippetInput();
        addLinkInput();
        existingFileBadge.classList.add('hidden');
    }

    openModal('modal-project-form');
}

async function handleSaveProject(e) {
    e.preventDefault();
    const btn = document.getElementById('btn-save-project');
    btn.disabled = true;
    btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Menyimpan...`;

    try {
        const idInput = document.getElementById('proj-id').value;
        const isEdit = !!idInput;
        const existingProj = isEdit ? allProjects.find(p => p.id === idInput) : null;

        const useAuth = document.getElementById('proj-use-auth').checked;
        const accessUserVal = useAuth ? document.getElementById('proj-user').value.trim() : '';
        const accessPassVal = useAuth ? document.getElementById('proj-pass').value : '';

        if (useAuth && (!accessUserVal || !accessPassVal)) {
            showToast('Harap isi Username & Password!', 'error');
            btn.disabled = false;
            btn.innerHTML = `<i class="fa-solid fa-cloud-arrow-up"></i> Simpan & Upload Repository`;
            return;
        }

        const textSnippets = [];
        document.querySelectorAll('#proj-texts-container .proj-text-item').forEach((item, idx) => {
            const tTitle = item.querySelector('.proj-text-title').value.trim();
            const tContent = item.querySelector('.proj-text-content').value;
            if (tContent && tContent.trim() !== '') {
                textSnippets.push({
                    title: tTitle || `Teks / Code #${idx + 1}`,
                    content: tContent
                });
            }
        });

        const externalLinks = [];
        document.querySelectorAll('#proj-links-container .proj-link-item').forEach((item) => {
            const lLabel = item.querySelector('.proj-link-label').value.trim();
            const lUrl = item.querySelector('.proj-link-url').value.trim();
            if (lUrl !== '') {
                externalLinks.push({
                    label: lLabel,
                    url: lUrl
                });
            }
        });

        const fileInput = document.getElementById('proj-file');
        const newFile = fileInput.files && fileInput.files[0] ? fileInput.files[0] : null;

        let finalFileData = existingProj ? existingProj.fileData : null;
        let finalFileName = existingProj ? existingProj.fileName : null;
        let finalFileSize = existingProj ? existingProj.fileSize : 0;
        let finalFileType = existingProj ? existingProj.fileType : null;
        let finalFileDriveId = existingProj ? (existingProj.fileDriveId || null) : null;
        let finalFileDownloadUrl = existingProj ? (existingProj.fileDownloadUrl || null) : null;

        if (removeExistingFileFlag) {
            finalFileData = null;
            finalFileName = null;
            finalFileSize = 0;
            finalFileType = null;
            finalFileDriveId = null;
            finalFileDownloadUrl = null;
        }

        if (newFile) {
            finalFileData = newFile;
            finalFileName = newFile.name;
            finalFileSize = newFile.size;
            finalFileType = newFile.type || 'application/octet-stream';
            finalFileDriveId = null;
            finalFileDownloadUrl = null;
        }

        const projectData = {
            id: isEdit ? idInput : 'proj_' + Date.now(),
            title: document.getElementById('proj-title').value.trim(),
            description: document.getElementById('proj-desc').value.trim(),
            requireAuth: useAuth,
            accessUser: accessUserVal,
            accessPass: accessPassVal,
            textSnippets: textSnippets,
            externalLinks: externalLinks,
            textSnippet: textSnippets.length > 0 ? textSnippets[0].content : '',
            externalLink: externalLinks.length > 0 ? externalLinks[0].url : '',
            fileData: finalFileData,
            fileName: finalFileName,
            fileSize: finalFileSize,
            fileType: finalFileType,
            fileDriveId: finalFileDriveId,
            fileDownloadUrl: finalFileDownloadUrl,
            createdAt: isEdit && existingProj ? existingProj.createdAt : Date.now()
        };

        if (gasWebAppUrl) {
            btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Mengunggah ke Google Sheets & Drive...`;
            let fileBase64 = null;
            if (newFile) {
                fileBase64 = await fileToBase64(newFile);
            }

            const payload = {
                action: 'save',
                project: {
                    id: projectData.id,
                    title: projectData.title,
                    description: projectData.description,
                    requireAuth: projectData.requireAuth,
                    accessUser: projectData.accessUser,
                    accessPass: projectData.accessPass,
                    textSnippets: projectData.textSnippets,
                    externalLinks: projectData.externalLinks,
                    fileName: projectData.fileName,
                    fileSize: projectData.fileSize,
                    fileType: projectData.fileType,
                    fileDriveId: projectData.fileDriveId,
                    fileDownloadUrl: projectData.fileDownloadUrl,
                    createdAt: projectData.createdAt
                },
                fileBase64: fileBase64,
                removeFile: removeExistingFileFlag
            };

            const resp = await fetch(gasWebAppUrl, {
                method: 'POST',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify(payload)
            });
            const result = await resp.json();
            if (result.status !== 'success') {
                throw new Error(result.message || 'Gagal menyimpan ke Google Sheets');
            }

            projectData.fileDriveId = result.fileDriveId || null;
            projectData.fileDownloadUrl = result.fileDownloadUrl || null;
        }

        await saveProjectToDB(projectData);
        if (gasWebAppUrl) {
            await syncFromGoogleSheets(false);
        } else {
            allProjects = await getAllProjectsFromDB();
        }

        closeModal('modal-project-form');
        renderAdminTable();
        renderProjects();
        showToast(
            gasWebAppUrl
                ? (isEdit ? 'Projek berhasil diperbarui di database!' : 'Projek baru berhasil disimpan ke database Google Sheets & Drive!')
                : (isEdit ? 'Projek berhasil diperbarui!' : 'Projek baru berhasil ditambahkan ke Repository!'),
            'success'
        );
    } catch (err) {
        console.error(err);
        showToast('Gagal menyimpan projek: ' + (err.message || 'Periksa koneksi Google Sheets.'), 'error');
    } finally {
        btn.disabled = false;
        btn.innerHTML = `<i class="fa-solid fa-cloud-arrow-up"></i> Simpan & Upload Repository`;
    }
}

async function handleDeleteProject(projectId) {
    const proj = allProjects.find(p => p.id === projectId);
    if (!proj) return;

    try {
        if (gasWebAppUrl) {
            showToast(`Menghapus "${proj.title}" dari Google Sheets...`, 'info');
            const resp = await fetch(gasWebAppUrl, {
                method: 'POST',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify({ action: 'delete', id: projectId })
            });
            const result = await resp.json();
            if (result.status !== 'success') {
                throw new Error(result.message || 'Gagal menghapus di Google Sheets');
            }
        }

        await deleteProjectFromDB(projectId);
        if (gasWebAppUrl) {
            await syncFromGoogleSheets(false);
        } else {
            allProjects = await getAllProjectsFromDB();
        }

        renderAdminTable();
        renderProjects();
        showToast(`Projek "${proj.title}" telah dihapus.`, 'info');
    } catch (err) {
        console.error(err);
        showToast('Gagal menghapus projek: ' + err.message, 'error');
    }
}

function promptUserProjectLogin(projectId) {
    const proj = allProjects.find(p => p.id === projectId);
    if (!proj) return;

    if (!isProjectProtected(proj)) {
        showProjectDetailModal(proj);
        return;
    }

    document.getElementById('unlock-proj-id').value = proj.id;
    document.getElementById('unlock-proj-title').textContent = proj.title;
    document.getElementById('unlock-user-input').value = '';
    document.getElementById('unlock-pass-input').value = '';

    openModal('modal-user-auth');
}

function handleVerifyProjectAccess(e) {
    e.preventDefault();
    const projId = document.getElementById('unlock-proj-id').value;
    const inputUser = document.getElementById('unlock-user-input').value.trim();
    const inputPass = document.getElementById('unlock-pass-input').value;

    const proj = allProjects.find(p => p.id === projId);
    if (!proj) return;

    if (inputUser === proj.accessUser && inputPass === proj.accessPass) {
        closeModal('modal-user-auth');
        showProjectDetailModal(proj);
        showToast('Login Berhasil!', 'success');
    } else {
        showToast('Kesalahan Login! Hubungi Admin untuk mendapatkan Username & Password projek ini.', 'error');
    }
}

function openProjectDetailDirect(projectId) {
    const proj = allProjects.find(p => p.id === projectId);
    if (proj) showProjectDetailModal(proj);
}

function showProjectDetailModal(proj) {
    document.getElementById('detail-title').textContent = proj.title;
    document.getElementById('detail-desc').textContent = proj.description;
    document.getElementById('detail-date').textContent = formatDate(proj.createdAt);
    document.getElementById('detail-access-badge').textContent = isProjectProtected(proj)
        ? 'Akses Terbuka'
        : 'Repository Publik';

    const fileSec = document.getElementById('detail-file-section');
    if (proj.fileName && (proj.fileData || proj.fileDownloadUrl)) {
        fileSec.classList.remove('hidden');
        document.getElementById('detail-file-name').textContent = proj.fileName;
        const storageLabel = proj.fileDownloadUrl ? 'Tersimpan di Google Drive' : 'Tersimpan di IndexedDB';
        document.getElementById('detail-file-meta').textContent = `Ukuran: ${formatBytes(proj.fileSize)} • ${storageLabel}`;
        
        const dlBtn = document.getElementById('btn-download-file');
        dlBtn.onclick = () => triggerFileDownload(proj);
    } else {
        fileSec.classList.add('hidden');
    }

    const linkSec = document.getElementById('detail-link-section');
    const linksListEl = document.getElementById('detail-links-list');
    const linksList = getProjectLinks(proj);

    if (linksList.length > 0) {
        linkSec.classList.remove('hidden');
        linksListEl.innerHTML = linksList.map((item) => `
            <div class="p-3.5 rounded-xl bg-slate-950 border border-slate-800 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                <div class="min-w-0">
                    ${item.label ? `<p class="text-xs font-semibold text-white mb-0.5">${escapeHtml(item.label)}</p>` : ''}
                    <a href="${escapeHtml(item.url)}" target="_blank" rel="noopener noreferrer" class="text-xs sm:text-sm text-sky-400 hover:underline truncate block font-mono">
                        ${escapeHtml(item.url)}
                    </a>
                </div>
                <a href="${escapeHtml(item.url)}" target="_blank" rel="noopener noreferrer" class="px-3.5 py-1.5 rounded-lg bg-sky-500/10 hover:bg-sky-500/20 text-sky-300 border border-sky-500/20 text-xs font-medium shrink-0 transition flex items-center justify-center gap-1.5">
                    Buka Link <i class="fa-solid fa-arrow-up-right-from-square text-[10px]"></i>
                </a>
            </div>
        `).join('');
    } else {
        linkSec.classList.add('hidden');
        linksListEl.innerHTML = '';
    }

    const textSec = document.getElementById('detail-text-section');
    const textsListEl = document.getElementById('detail-texts-list');
    const textsList = getProjectTexts(proj);
    currentDetailSnippets = textsList;

    if (textsList.length > 0) {
        textSec.classList.remove('hidden');
        textsListEl.innerHTML = textsList.map((item, idx) => `
            <div class="rounded-xl bg-slate-950 border border-slate-800 overflow-hidden">
                <div class="px-4 py-2.5 bg-slate-900/80 border-b border-slate-800 flex items-center justify-between gap-2">
                    <span class="text-xs font-semibold text-slate-200 truncate">
                        <i class="fa-solid fa-code text-brand-400 mr-1.5"></i>${escapeHtml(item.title || `Teks / Code #${idx + 1}`)}
                    </span>
                    <button type="button" onclick="copyProjectText(${idx})" class="px-3 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs font-medium transition flex items-center gap-1.5 border border-slate-700 shrink-0">
                        <i class="fa-regular fa-copy"></i> Salin Teks
                    </button>
                </div>
                <pre class="p-4 text-xs font-mono text-slate-200 overflow-x-auto whitespace-pre-wrap leading-relaxed max-h-80">${escapeHtml(item.content)}</pre>
            </div>
        `).join('');
    } else {
        textSec.classList.add('hidden');
        textsListEl.innerHTML = '';
    }

    openModal('modal-project-detail');
}

function triggerFileDownload(proj) {
    if (proj.fileDownloadUrl) {
        const a = document.createElement('a');
        a.href = proj.fileDownloadUrl;
        a.target = '_blank';
        a.rel = 'noopener noreferrer';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        showToast(`Membuka unduhan "${proj.fileName}" dari Google Drive...`, 'success');
        return;
    }

    if (!proj.fileData) {
        showToast('File tidak ditemukan di dalam penyimpanan.', 'error');
        return;
    }

    const blobUrl = URL.createObjectURL(proj.fileData);
    const a = document.createElement('a');
    a.href = blobUrl;
    a.download = proj.fileName || 'download_file';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);

    setTimeout(() => URL.revokeObjectURL(blobUrl), 5000);
    showToast(`Mengunduh "${proj.fileName}"...`, 'success');
}

function copyProjectText(index = 0) {
    const snippet = currentDetailSnippets[index];
    if (!snippet) return;

    const tempInput = document.createElement('textarea');
    tempInput.value = snippet.content;
    document.body.appendChild(tempInput);
    tempInput.select();
    document.execCommand('copy');
    document.body.removeChild(tempInput);

    showToast(`"${snippet.title || 'Teks'}" berhasil disalin ke Clipboard!`, 'success');
}

function openStorageModal() {
    if (!isAdminLoggedIn) return;

    const tbody = document.getElementById('storage-inspector-tbody');
    const totalBadge = document.getElementById('storage-total-badge');

    let totalBytes = 0;
    const rows = [];

    allProjects.forEach(p => {
        if (p.fileName) {
            totalBytes += (p.fileSize || 0);
            const virtualPath = p.fileDownloadUrl
                ? `GoogleDrive://N2Repository_Files/${p.fileDriveId || p.id}`
                : `IndexedDB://ProjectVaultDB/projects/${p.id}`;
            rows.push(`
                <tr class="hover:bg-slate-800/40">
                    <td class="py-2 px-3 text-slate-400">${p.id}</td>
                    <td class="py-2 px-3 text-white font-sans font-medium truncate max-w-[140px]">${escapeHtml(p.title)}</td>
                    <td class="py-2 px-3 text-amber-300 truncate max-w-[160px]">${escapeHtml(p.fileName)}</td>
                    <td class="py-2 px-3 text-emerald-400">${formatBytes(p.fileSize)}</td>
                    <td class="py-2 px-3 text-right text-slate-400">${virtualPath}</td>
                </tr>
            `);
        }
    });

    totalBadge.textContent = `Total File: ${formatBytes(totalBytes)}`;

    if (rows.length === 0) {
        tbody.innerHTML = `
            <tr>
                <td colspan="5" class="py-6 text-center text-slate-500 font-sans">
                    Belum ada file yang di-upload ke dalam database.
                </td>
            </tr>
        `;
    } else {
        tbody.innerHTML = rows.join('');
    }

    openModal('modal-storage-info');
}

function fileToBase64(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => {
            const result = reader.result || '';
            const base64 = result.includes(',') ? result.split(',')[1] : result;
            resolve(base64);
        };
        reader.onerror = (err) => reject(err);
        reader.readAsDataURL(file);
    });
}

function updateGSheetUIStatus() {
    const badge = document.getElementById('gsheet-status-badge');
    const disconnectBtn = document.getElementById('btn-disconnect-gsheet');
    const adminSyncBtn = document.getElementById('btn-admin-sync');
    const tabDot = document.getElementById('tab-gsheet-dot');

    if (gasWebAppUrl) {
        if (badge) {
            badge.textContent = 'Terhubung ke Google Sheets & Drive';
            badge.className = 'self-start sm:self-center text-xs px-3 py-1 rounded-full bg-emerald-500/15 text-emerald-400 border border-emerald-500/30';
        }
        if (disconnectBtn) disconnectBtn.classList.remove('hidden');
        if (adminSyncBtn) adminSyncBtn.classList.remove('hidden');
        if (tabDot) tabDot.className = 'w-2 h-2 rounded-full bg-emerald-400 animate-pulse';
    } else {
        if (badge) {
            badge.textContent = 'Belum Terhubung (Mode Lokal)';
            badge.className = 'self-start sm:self-center text-xs px-3 py-1 rounded-full bg-slate-800 text-slate-400 border border-slate-700';
        }
        if (disconnectBtn) disconnectBtn.classList.add('hidden');
        if (adminSyncBtn) adminSyncBtn.classList.add('hidden');
        if (tabDot) tabDot.className = 'w-2 h-2 rounded-full bg-slate-600';
    }
}

function openGSheetModal() {
    switchView('admin');
    switchAdminTab('gsheet');
}

function copyAppsScriptCode() {
    const tempInput = document.createElement('textarea');
    tempInput.value = GAS_TEMPLATE_CODE;
    document.body.appendChild(tempInput);
    tempInput.select();
    document.execCommand('copy');
    document.body.removeChild(tempInput);
    showToast('Kode Google Apps Script berhasil disalin!', 'success');
}

async function saveGSheetConfig() {
    const urlInput = document.getElementById('gsheet-url-input').value.trim();
    const btn = document.getElementById('btn-save-gsheet');

    if (!urlInput || !urlInput.startsWith('https://script.google.com/')) {
        showToast('Masukkan URL Web App Google Apps Script yang valid (https://script.google.com/...).', 'error');
        return;
    }

    btn.disabled = true;
    btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Menghubungkan...`;

    try {
        const resp = await fetch(urlInput);
        const result = await resp.json();
        if (result.status !== 'success' || !Array.isArray(result.projects)) {
            throw new Error(result.message || 'Respon Apps Script tidak sesuai.');
        }

        gasWebAppUrl = urlInput;
        await saveSettingToDB('gasWebAppUrl', gasWebAppUrl);
        allProjects = result.projects;

        updateGSheetUIStatus();
        renderProjects();
        renderAdminTable();
        showToast(`Berhasil terhubung ke Google Sheets! (${allProjects.length} projek dimuat)`, 'success');
    } catch (err) {
        console.error(err);
        showToast('Gagal terhubung ke Google Sheets. Pastikan Deploy Web App diatur ke "Anyone".', 'error');
    } finally {
        btn.disabled = false;
        btn.innerHTML = `<i class="fa-solid fa-plug"></i> Simpan & Hubungkan`;
    }
}

async function disconnectGSheet() {
    gasWebAppUrl = '';
    await saveSettingToDB('gasWebAppUrl', '');
    updateGSheetUIStatus();
    allProjects = await getAllProjectsFromDB();
    renderProjects();
    renderAdminTable();
    document.getElementById('gsheet-url-input').value = '';
    showToast('Koneksi Google Sheets diputus. Kembali ke Mode Lokal (IndexedDB).', 'info');
}

async function syncFromGoogleSheets(showNotification = false) {
    if (!gasWebAppUrl) return false;
    try {
        const resp = await fetch(gasWebAppUrl);
        const result = await resp.json();
        if (result.status === 'success' && Array.isArray(result.projects)) {
            allProjects = result.projects;
            renderProjects();
            if (isAdminLoggedIn) renderAdminTable();
            if (showNotification) {
                showToast(`Sinkronisasi Google Sheets selesai (${allProjects.length} projek).`, 'success');
            }
            return true;
        }
    } catch (err) {
        console.error('Sync Google Sheets gagal:', err);
        if (showNotification) {
            showToast('Gagal menyinkronkan dengan Google Sheets.', 'error');
        }
    }
    return false;
}

function openModal(id) {
    if (id === 'modal-admin-login') {
        document.getElementById('admin-user-input').value = '';
        document.getElementById('admin-pass-input').value = '';
    }
    document.getElementById(id).classList.remove('hidden');
}

function closeModal(id) {
    document.getElementById(id).classList.add('hidden');
}

function escapeHtml(str) {
    if (!str) return '';
    return str.replace(/[&<>"']/g, function(m) {
        return ({
            '&': '&amp;',
            '<': '&lt;',
            '>': '&gt;',
            '"': '&quot;',
            "'": '&#039;'
        })[m];
    });
}

function showToast(message, type = 'info') {
    const container = document.getElementById('toast-container');
    const toast = document.createElement('div');
    
    let icon = 'fa-circle-info text-brand-400';
    let border = 'border-brand-500/40';
    if (type === 'success') {
        icon = 'fa-circle-check text-emerald-400';
        border = 'border-emerald-500/40';
    } else if (type === 'error') {
        icon = 'fa-circle-exclamation text-rose-400';
        border = 'border-rose-500/40';
    }

    toast.className = `pointer-events-auto flex items-center gap-3 p-3.5 rounded-xl bg-slate-900/95 backdrop-blur border ${border} text-xs text-white shadow-xl transition duration-300`;
    toast.innerHTML = `
        <i class="fa-solid ${icon} text-base shrink-0"></i>
        <span class="leading-snug">${escapeHtml(message)}</span>
    `;

    container.appendChild(toast);
    setTimeout(() => {
        toast.classList.add('opacity-0', 'translate-y-2');
        setTimeout(() => toast.remove(), 300);
    }, 3500);
}

window.onload = async function() {
    await initDB();
    const savedUrl = await getSettingFromDB('gasWebAppUrl');
    gasWebAppUrl = savedUrl || DEFAULT_GAS_URL;
    updateGSheetUIStatus();
    updateNavbarAuth();

    if (gasWebAppUrl) {
        const synced = await syncFromGoogleSheets(false);
        if (!synced) {
            await seedInitialProjectsIfEmpty();
        }
    } else {
        await seedInitialProjectsIfEmpty();
    }

    renderProjects();
    checkAdminUrlTrigger();
};