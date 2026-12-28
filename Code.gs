/**
 * =========================================================================
 * FAMILY HUB - GOOGLE APPS SCRIPT BACKEND (Code.gs)
 * =========================================================================
 * Sinkronisasi real-time untuk seluruh fitur Family Hub:
 *   1. Cashflow  -> Penulis | Tanggal | Pemasukan / Pengeluaran | Keterangan / Sumber | Debet | Kredit | Nominal
 *   2. Tasks     -> ID | Tugas | Status | Batas Waktu | Ditugaskan | Pengulangan | Dibuat Oleh | Diselesaikan Oleh | Diperbarui
 *   3. Ibadah    -> Tanggal | Anggota | Subuh | Dzuhur | Ashar | Maghrib | Isya | Diperbarui
 *   4. Targets   -> ID | Nama Target | Target Bintang | Bintang Saat Ini | Hadiah | Gambar Hadiah | Dibuat Oleh | Diperbarui
 *   5. Users     -> Nama | Peran | Terakhir Aktif
 *
 * Cara Deploy / Update:
 *   1. Buka Google Spreadsheet "Family Hub" > Extensions > Apps Script.
 *   2. Ganti seluruh isi Code.gs dengan file ini lalu Save (Ctrl+S).
 *   3. Klik Deploy > Manage deployments > ikon pensil (Edit) pada deployment aktif.
 *   4. Pada Version pilih "New version" > klik Deploy.
 *      (URL Web App .../exec TIDAK berubah sehingga langsung terhubung ke GitHub Pages!)
 *
 * Opsional (Keamanan Token):
 *   Token default sama dengan di index.html ('FiTaFamilyHub').
 *   Anda juga bisa mengaturnya di Project Settings > Script Properties
 *   dengan key: API_TOKEN (tanpa mengubah kode ini).
 * =========================================================================
 */

const DEFAULT_API_TOKEN = 'FiTaFamilyHub';
const TIMEZONE = 'Asia/Jakarta';
const TARGET_ADMINS = ['fiky', 'tata'];
const MAX_IMAGE_CHARS = 48000; // Batas aman di bawah limit 50.000 karakter per sel Google Sheets

const VERSION_KEY = 'fh_version';
const CACHE_TTL_SECONDS = 21600; // 6 jam

const SHEET_NAMES = {
  cashflow: 'Cashflow',
  tasks: 'Tasks',
  ibadah: 'Ibadah',
  targets: 'Targets',
  users: 'Users'
};

const SHEET_HEADERS = {
  Cashflow: ['Penulis', 'Tanggal', 'Pemasukan / Pengeluaran', 'Keterangan / Sumber', 'Debet', 'Kredit', 'Nominal'],
  Tasks: ['ID', 'Tugas', 'Status', 'Batas Waktu', 'Ditugaskan', 'Pengulangan', 'Dibuat Oleh', 'Diselesaikan Oleh', 'Diperbarui'],
  Ibadah: ['Tanggal', 'Anggota', 'Subuh', 'Dzuhur', 'Ashar', 'Maghrib', 'Isya', 'Diperbarui'],
  Targets: ['ID', 'Nama Target', 'Target Bintang', 'Bintang Saat Ini', 'Hadiah', 'Gambar Hadiah', 'Dibuat Oleh', 'Diperbarui'],
  Users: ['Nama', 'Peran', 'Terakhir Aktif']
};

const PRAYERS = ['subuh', 'dzuhur', 'ashar', 'maghrib', 'isya'];
const VALID_RECURRENCES = ['none', 'hourly', 'daily', 'weekdays', 'weekends', 'weekly', 'monthly', 'yearly'];
const CAPABILITIES = ['cashflow', 'tasks', 'ibadah', 'targets', 'users'];

// ======================== HTTP HANDLERS ========================

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (!verifyToken_(params.token)) {
      return jsonResponse_({ ok: false, error: 'Token keamanan tidak valid.' });
    }

    const action = String(params.action || 'list').trim();
    const version = getVersion_();
    const serverTime = nowIsoJakarta_();

    if (action === 'ping') {
      return jsonResponse_({ ok: true, version: version, serverTime: serverTime, capabilities: CAPABILITIES });
    }

    if (action === 'getAll' || action === 'syncAllData') {
      const since = String(params.since || '').trim();
      const force = String(params.force || '') === '1';
      if (since && !force && since === version) {
        return jsonResponse_({
          ok: true,
          unchanged: true,
          version: version,
          serverTime: serverTime,
          capabilities: CAPABILITIES
        });
      }

      const ss = SpreadsheetApp.getActiveSpreadsheet();
      return jsonResponse_({
        ok: true,
        unchanged: false,
        version: version,
        serverTime: serverTime,
        capabilities: CAPABILITIES,
        cashflow: readCashflow_(ss),
        tasks: readTasks_(ss),
        ibadah: readIbadah_(ss),
        targets: readTargets_(ss),
        users: readUsers_(ss)
      });
    }

    // Kompatibilitas mundur untuk endpoint lama: ?action=list (Cashflow)
    if (action === 'list') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      return jsonResponse_({
        ok: true,
        version: version,
        serverTime: serverTime,
        rows: readCashflow_(ss)
      });
    }

    return jsonResponse_({ ok: false, error: 'Action GET tidak dikenali: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let hasLock = false;

  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(rawBody);

    if (!verifyToken_(data.token)) {
      return jsonResponse_({ ok: false, error: 'Token keamanan tidak valid.' });
    }

    lock.waitLock(15000);
    hasLock = true;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = String(data.action || '').trim();

    switch (action) {
      // --- Cashflow (mendukung nama action lama & baru) ---
      case 'add':
      case 'cashflow.add':
        return jsonResponse_(handleCashflowAdd_(ss, data));
      case 'delete':
      case 'cashflow.delete':
        return jsonResponse_(handleCashflowDelete_(ss, data));
      case 'syncAll':
      case 'cashflow.syncAll':
        return jsonResponse_(handleCashflowSyncAll_(ss, data));

      // --- Tasks ---
      case 'task.add':
        return jsonResponse_(handleTaskAdd_(ss, data));
      case 'task.update':
        return jsonResponse_(handleTaskUpdate_(ss, data));
      case 'task.delete':
        return jsonResponse_(handleTaskDelete_(ss, data));
      case 'task.clearCompleted':
        return jsonResponse_(handleTaskClearCompleted_(ss));
      case 'task.syncAll':
        return jsonResponse_(handleTaskSyncAll_(ss, data));

      // --- Ibadah ---
      case 'ibadah.toggle':
        return jsonResponse_(handleIbadahToggle_(ss, data));
      case 'ibadah.syncAll':
        return jsonResponse_(handleIbadahSyncAll_(ss, data));

      // --- Targets ---
      case 'target.add':
        return jsonResponse_(handleTargetAdd_(ss, data));
      case 'target.update':
        return jsonResponse_(handleTargetUpdate_(ss, data));
      case 'target.delete':
        return jsonResponse_(handleTargetDelete_(ss, data));
      case 'target.syncAll':
        return jsonResponse_(handleTargetSyncAll_(ss, data));

      // --- Users ---
      case 'user.register':
        return jsonResponse_(handleUserRegister_(ss, data));
      case 'user.syncAll':
        return jsonResponse_(handleUserSyncAll_(ss, data));

      default:
        return jsonResponse_({ ok: false, error: 'Action POST tidak dikenali: ' + action });
    }
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (hasLock) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

/**
 * Trigger otomatis saat spreadsheet diedit langsung secara manual.
 * Menaikkan versi cache agar seluruh HP keluarga segera mendapat data terbaru.
 */
function onEdit() {
  bumpVersion_();
}

// ======================== CASHFLOW HANDLERS ========================

function readCashflow_(ss) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.cashflow);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  const rows = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const by = String(r[0] || '').trim();
    const rawDate = r[1];
    const rawType = String(r[2] || '').trim().toLowerCase();
    const desc = String(r[3] || '').trim();
    const debet = parseAmount_(r[4]);
    const kredit = parseAmount_(r[5]);
    const nominal = parseAmount_(r[6]);

    // Lewati baris kosong (mis. baris template di dalam Google Sheets Table)
    if (!by && !rawDate && !rawType && !desc && debet === 0 && kredit === 0 && nominal === 0) {
      continue;
    }

    let type = 'out';
    if (rawType.indexOf('pemasukan') !== -1 || rawType === 'in' || rawType.indexOf('masuk') !== -1 || (debet > 0 && kredit === 0)) {
      type = 'in';
    } else if (rawType.indexOf('pengeluaran') !== -1 || rawType === 'out' || rawType.indexOf('keluar') !== -1 || (kredit > 0 && debet === 0)) {
      type = 'out';
    }

    const amount = nominal > 0 ? nominal : (type === 'in' ? debet : kredit);
    rows.push({
      sheetRow: i + 2,
      by: by || 'Anonim',
      date: formatDateCell_(rawDate),
      type: type,
      desc: desc,
      amount: amount
    });
  }

  return rows;
}

function handleCashflowAdd_(ss, data) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.cashflow);
  const by = String(data.by || 'Anonim').trim() || 'Anonim';
  const date = normalizeDateString_(data.date) || todayJakarta_();
  const type = data.type === 'in' ? 'in' : 'out';
  const desc = String(data.desc || '').trim();
  const amount = Number(data.amount);

  if (!desc) throw new Error('Keterangan / Sumber wajib diisi.');
  if (!isFinite(amount) || amount <= 0) throw new Error('Nominal harus lebih dari 0.');

  const targetRow = findNextEmptyRow_(sheet, 7);
  writeCashflowRow_(sheet, targetRow, by, date, type, desc, amount);

  const version = bumpVersion_();
  return { ok: true, sheetRow: targetRow, version: version };
}

function handleCashflowDelete_(ss, data) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.cashflow);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: true, deleted: false, version: getVersion_() };

  const expectedRow = parseInt(data.sheetRow, 10);
  const target = {
    by: String(data.by || '').trim(),
    date: normalizeDateString_(data.date),
    type: data.type === 'in' ? 'in' : 'out',
    desc: String(data.desc || '').trim(),
    amount: Number(data.amount) || 0
  };

  let rowToDelete = -1;
  const rows = readCashflow_(ss);

  if (expectedRow >= 2) {
    const exact = rows.find(function (r) { return r.sheetRow === expectedRow; });
    if (exact && isCashflowMatch_(exact, target)) {
      rowToDelete = exact.sheetRow;
    }
  }

  // Fallback: jika posisi baris bergeser karena anggota lain menambah/menghapus bersamaan
  if (rowToDelete === -1) {
    for (let i = rows.length - 1; i >= 0; i--) {
      if (isCashflowMatch_(rows[i], target)) {
        rowToDelete = rows[i].sheetRow;
        break;
      }
    }
  }

  if (rowToDelete === -1) {
    throw new Error('Baris transaksi tidak ditemukan (mungkin sudah dihapus anggota lain).');
  }

  sheet.deleteRow(rowToDelete);
  const version = bumpVersion_();
  return { ok: true, deleted: true, deletedRow: rowToDelete, version: version };
}

function handleCashflowSyncAll_(ss, data) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.cashflow);
  const records = Array.isArray(data.records) ? data.records : [];
  if (records.length === 0) return { ok: true, added: 0, version: getVersion_() };

  const existing = readCashflow_(ss);
  const existingKeys = {};
  existing.forEach(function (r) {
    existingKeys[cashflowKey_(r)] = true;
  });

  let nextRow = findNextEmptyRow_(sheet, 7);
  let added = 0;

  records.forEach(function (rec) {
    const by = String(rec.by || 'Anonim').trim() || 'Anonim';
    const date = normalizeDateString_(rec.date) || todayJakarta_();
    const type = rec.type === 'in' ? 'in' : 'out';
    const desc = String(rec.desc || '').trim();
    const amount = Number(rec.amount);
    if (!desc || !isFinite(amount) || amount <= 0) return;

    const key = cashflowKey_({ by: by, date: date, type: type, desc: desc, amount: amount });
    if (existingKeys[key]) return;

    writeCashflowRow_(sheet, nextRow, by, date, type, desc, amount);
    existingKeys[key] = true;
    nextRow++;
    added++;
  });

  const version = added > 0 ? bumpVersion_() : getVersion_();
  return { ok: true, added: added, version: version };
}

function writeCashflowRow_(sheet, rowIdx, by, date, type, desc, amount) {
  const typeLabel = type === 'in' ? 'Pemasukan' : 'Pengeluaran';
  const debet = type === 'in' ? amount : '';
  const kredit = type === 'out' ? amount : '';
  const range = sheet.getRange(rowIdx, 1, 1, 7);
  range.setValues([[safeCellText_(by), "'" + date, typeLabel, safeCellText_(desc), debet, kredit, amount]]);
}

function isCashflowMatch_(a, b) {
  return a.date === b.date &&
    a.type === b.type &&
    String(a.desc || '').trim() === String(b.desc || '').trim() &&
    Math.abs((Number(a.amount) || 0) - (Number(b.amount) || 0)) < 0.01 &&
    (!b.by || String(a.by || '').trim().toLowerCase() === String(b.by || '').trim().toLowerCase());
}

function cashflowKey_(r) {
  return [
    normalizeDateString_(r.date),
    r.type === 'in' ? 'in' : 'out',
    String(r.desc || '').trim().toLowerCase(),
    Number(r.amount) || 0,
    String(r.by || '').trim().toLowerCase()
  ].join('|');
}

// ======================== TASKS HANDLERS ========================

function readTasks_(ss) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.tasks);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  const tasks = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const id = String(r[0] || '').trim();
    const text = String(r[1] || '').trim();
    if (!id && !text) continue;

    const statusRaw = String(r[2] || '').trim().toLowerCase();
    const completed = r[2] === true || statusRaw === 'selesai' || statusRaw === 'done' || statusRaw === 'true' || statusRaw === 'completed';
    const dueDate = formatDateTimeCell_(r[3]);
    const assignee = String(r[4] || '').trim() || null;
    const recRaw = String(r[5] || 'none').trim().toLowerCase();
    const recurrence = VALID_RECURRENCES.indexOf(recRaw) !== -1 ? recRaw : 'none';
    const createdBy = String(r[6] || '').trim() || null;
    const completedBy = String(r[7] || '').trim() || null;
    const updatedAt = formatTimestampCell_(r[8]);

    tasks.push({
      id: id || ('row-' + (i + 2)),
      text: text,
      completed: completed,
      dueDate: dueDate || null,
      assignee: assignee,
      recurrence: recurrence,
      createdBy: createdBy,
      completedBy: completedBy,
      updatedAt: updatedAt
    });
  }

  return tasks;
}

function handleTaskAdd_(ss, data) {
  const task = normalizeTaskInput_(data.task || data);
  if (!task.text) throw new Error('Deskripsi tugas wajib diisi.');

  const sheet = ensureSheet_(ss, SHEET_NAMES.tasks);
  const rowIdx = findRowById_(sheet, task.id, 9);
  const writeRow = rowIdx > 0 ? rowIdx : findNextEmptyRow_(sheet, 9);
  writeTaskRow_(sheet, writeRow, task);

  const version = bumpVersion_();
  return { ok: true, task: task, version: version };
}

function handleTaskUpdate_(ss, data) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.tasks);
  const incoming = data.task || data;
  const id = String(incoming.id || '').trim();
  if (!id) throw new Error('ID tugas tidak valid.');

  const rowIdx = findRowById_(sheet, id, 9);
  let task;

  if (rowIdx > 0) {
    const existingRow = sheet.getRange(rowIdx, 1, 1, 9).getValues()[0];
    const existingCompleted = isCompletedCell_(existingRow[2]);
    const merged = {
      id: id,
      text: incoming.text !== undefined ? String(incoming.text || '').trim() : String(existingRow[1] || '').trim(),
      completed: incoming.completed !== undefined ? Boolean(incoming.completed) : existingCompleted,
      dueDate: incoming.dueDate !== undefined ? (normalizeDateTimeString_(incoming.dueDate) || null) : (formatDateTimeCell_(existingRow[3]) || null),
      assignee: incoming.assignee !== undefined ? (String(incoming.assignee || '').trim() || null) : (String(existingRow[4] || '').trim() || null),
      recurrence: incoming.recurrence !== undefined ? normalizeRecurrence_(incoming.recurrence) : normalizeRecurrence_(existingRow[5]),
      createdBy: incoming.createdBy !== undefined ? (String(incoming.createdBy || '').trim() || null) : (String(existingRow[6] || '').trim() || null),
      completedBy: incoming.completedBy !== undefined ? (String(incoming.completedBy || '').trim() || null) : (String(existingRow[7] || '').trim() || null),
      updatedAt: nowIsoJakarta_()
    };
    if (!merged.completed) merged.completedBy = null;
    if (!merged.text) throw new Error('Deskripsi tugas wajib diisi.');
    writeTaskRow_(sheet, rowIdx, merged);
    task = merged;
  } else {
    // Jika belum ada di Sheet (mis. baru dibuat offline), tambahkan sekalian
    task = normalizeTaskInput_(incoming);
    if (!task.text) throw new Error('Deskripsi tugas wajib diisi.');
    const targetRow = findNextEmptyRow_(sheet, 9);
    writeTaskRow_(sheet, targetRow, task);
  }

  // Jika menyelesaikan tugas berulang, tambahkan tugas berikutnya secara atomik
  let savedNextTask = null;
  if (data.nextTask && typeof data.nextTask === 'object') {
    const nextTask = normalizeTaskInput_(data.nextTask);
    if (nextTask.text && findRowById_(sheet, nextTask.id, 9) === -1) {
      const nextRow = findNextEmptyRow_(sheet, 9);
      writeTaskRow_(sheet, nextRow, nextTask);
      savedNextTask = nextTask;
    }
  }

  const version = bumpVersion_();
  return { ok: true, task: task, nextTask: savedNextTask, version: version };
}

function handleTaskDelete_(ss, data) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.tasks);
  const id = String(data.id || '').trim();
  if (!id) throw new Error('ID tugas tidak valid.');

  const rowIdx = findRowById_(sheet, id, 9);
  if (rowIdx === -1) {
    return { ok: true, deleted: false, version: getVersion_() };
  }

  sheet.deleteRow(rowIdx);
  const version = bumpVersion_();
  return { ok: true, deleted: true, version: version };
}

function handleTaskClearCompleted_(ss) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.tasks);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: true, removed: 0, version: getVersion_() };

  const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  let removed = 0;

  for (let i = values.length - 1; i >= 0; i--) {
    const hasContent = String(values[i][0] || '').trim() || String(values[i][1] || '').trim();
    if (!hasContent) continue;
    if (isCompletedCell_(values[i][2])) {
      sheet.deleteRow(i + 2);
      removed++;
    }
  }

  const version = removed > 0 ? bumpVersion_() : getVersion_();
  return { ok: true, removed: removed, version: version };
}

function handleTaskSyncAll_(ss, data) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.tasks);
  const records = Array.isArray(data.records) ? data.records : [];
  if (records.length === 0) return { ok: true, added: 0, updated: 0, version: getVersion_() };

  const existingIds = getIdRowMap_(sheet, 9);
  let nextRow = findNextEmptyRow_(sheet, 9);
  let added = 0;
  let updated = 0;

  records.forEach(function (rec) {
    const task = normalizeTaskInput_(rec);
    if (!task.text) return;

    const existingRow = existingIds[task.id];
    if (existingRow) {
      writeTaskRow_(sheet, existingRow, task);
      updated++;
    } else {
      writeTaskRow_(sheet, nextRow, task);
      existingIds[task.id] = nextRow;
      nextRow++;
      added++;
    }
  });

  const version = (added > 0 || updated > 0) ? bumpVersion_() : getVersion_();
  return { ok: true, added: added, updated: updated, version: version };
}

function normalizeTaskInput_(raw) {
  const id = String(raw && raw.id ? raw.id : (Date.now() + '-' + Math.floor(Math.random() * 10000))).trim();
  const completed = Boolean(raw && raw.completed);
  return {
    id: id,
    text: String(raw && raw.text ? raw.text : '').trim(),
    completed: completed,
    dueDate: normalizeDateTimeString_(raw && raw.dueDate) || null,
    assignee: raw && raw.assignee ? (String(raw.assignee).trim() || null) : null,
    recurrence: normalizeRecurrence_(raw && raw.recurrence),
    createdBy: raw && raw.createdBy ? (String(raw.createdBy).trim() || null) : null,
    completedBy: completed && raw && raw.completedBy ? (String(raw.completedBy).trim() || null) : null,
    updatedAt: nowIsoJakarta_()
  };
}

function writeTaskRow_(sheet, rowIdx, task) {
  const statusLabel = task.completed ? 'Selesai' : 'Aktif';
  sheet.getRange(rowIdx, 1, 1, 9).setValues([[
    "'" + task.id,
    safeCellText_(task.text),
    statusLabel,
    task.dueDate ? ("'" + task.dueDate) : '',
    safeCellText_(task.assignee || ''),
    task.recurrence || 'none',
    safeCellText_(task.createdBy || ''),
    safeCellText_(task.completedBy || ''),
    "'" + (task.updatedAt || nowIsoJakarta_())
  ]]);
}

function isCompletedCell_(val) {
  const s = String(val || '').trim().toLowerCase();
  return val === true || s === 'selesai' || s === 'done' || s === 'true' || s === 'completed';
}

function normalizeRecurrence_(val) {
  const r = String(val || 'none').trim().toLowerCase();
  return VALID_RECURRENCES.indexOf(r) !== -1 ? r : 'none';
}

// ======================== IBADAH HANDLERS ========================

function readIbadah_(ss) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.ibadah);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  const map = {};

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const date = formatDateCell_(r[0]);
    const user = String(r[1] || '').trim();
    if (!date || !user) continue;

    if (!map[date]) {
      map[date] = { subuh: [], dzuhur: [], ashar: [], maghrib: [], isya: [] };
    }

    for (let p = 0; p < PRAYERS.length; p++) {
      if (isTruthyCell_(r[2 + p])) {
        const list = map[date][PRAYERS[p]];
        const exists = list.some(function (u) { return u.toLowerCase() === user.toLowerCase(); });
        if (!exists) list.push(user);
      }
    }
  }

  return map;
}

function handleIbadahToggle_(ss, data) {
  const date = normalizeDateString_(data.date) || todayJakarta_();
  const user = String(data.user || '').trim();
  const prayer = String(data.prayer || '').trim().toLowerCase();
  const prayerIdx = PRAYERS.indexOf(prayer);

  if (!user) throw new Error('Nama anggota wajib diisi.');
  if (prayerIdx === -1) throw new Error('Waktu shalat tidak valid.');

  const sheet = ensureSheet_(ss, SHEET_NAMES.ibadah);
  let rowIdx = findIbadahRow_(sheet, date, user);
  const updatedAt = nowIsoJakarta_();
  let newState;

  if (rowIdx === -1) {
    rowIdx = findNextEmptyRow_(sheet, 8);
    const rowVals = ["'" + date, safeCellText_(user), false, false, false, false, false, "'" + updatedAt];
    newState = data.checked !== undefined ? Boolean(data.checked) : true;
    rowVals[2 + prayerIdx] = newState;
    sheet.getRange(rowIdx, 1, 1, 8).setValues([rowVals]);
    sheet.getRange(rowIdx, 3, 1, 5).insertCheckboxes();
  } else {
    const cell = sheet.getRange(rowIdx, 3 + prayerIdx);
    newState = data.checked !== undefined ? Boolean(data.checked) : !isTruthyCell_(cell.getValue());
    cell.setValue(newState);
    sheet.getRange(rowIdx, 8).setValue("'" + updatedAt);
  }

  const version = bumpVersion_();
  return { ok: true, date: date, user: user, prayer: prayer, checked: newState, updatedAt: updatedAt, version: version };
}

function handleIbadahSyncAll_(ss, data) {
  const records = (data && data.records && typeof data.records === 'object') ? data.records : {};
  const sheet = ensureSheet_(ss, SHEET_NAMES.ibadah);
  const existingMap = getIbadahRowMap_(sheet);
  let nextRow = findNextEmptyRow_(sheet, 8);
  let updated = 0;

  Object.keys(records).forEach(function (rawDate) {
    const date = normalizeDateString_(rawDate);
    if (!date) return;
    const dayObj = records[rawDate];
    if (!dayObj || typeof dayObj !== 'object') return;

    // Kumpulkan seluruh user untuk tanggal tersebut
    const userState = {};
    PRAYERS.forEach(function (prayer) {
      const users = Array.isArray(dayObj[prayer]) ? dayObj[prayer] : [];
      users.forEach(function (u) {
        const cleanUser = String(u || '').trim();
        if (!cleanUser) return;
        const key = cleanUser.toLowerCase();
        if (!userState[key]) {
          userState[key] = { name: cleanUser, flags: [false, false, false, false, false] };
        }
        userState[key].flags[PRAYERS.indexOf(prayer)] = true;
      });
    });

    Object.keys(userState).forEach(function (userKey) {
      const entry = userState[userKey];
      const mapKey = date + '|' + userKey;
      const existingRow = existingMap[mapKey];
      const updatedAt = nowIsoJakarta_();

      if (existingRow) {
        const curr = sheet.getRange(existingRow, 3, 1, 5).getValues()[0];
        let changed = false;
        for (let p = 0; p < 5; p++) {
          if (entry.flags[p] && !isTruthyCell_(curr[p])) {
            curr[p] = true;
            changed = true;
          } else {
            curr[p] = isTruthyCell_(curr[p]);
          }
        }
        if (changed) {
          sheet.getRange(existingRow, 3, 1, 5).setValues([curr]);
          sheet.getRange(existingRow, 8).setValue("'" + updatedAt);
          updated++;
        }
      } else {
        sheet.getRange(nextRow, 1, 1, 8).setValues([[
          "'" + date,
          safeCellText_(entry.name),
          entry.flags[0],
          entry.flags[1],
          entry.flags[2],
          entry.flags[3],
          entry.flags[4],
          "'" + updatedAt
        ]]);
        sheet.getRange(nextRow, 3, 1, 5).insertCheckboxes();
        existingMap[mapKey] = nextRow;
        nextRow++;
        updated++;
      }
    });
  });

  const version = updated > 0 ? bumpVersion_() : getVersion_();
  return { ok: true, updated: updated, version: version };
}

function findIbadahRow_(sheet, date, user) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const targetUser = String(user || '').trim().toLowerCase();

  for (let i = 0; i < values.length; i++) {
    if (formatDateCell_(values[i][0]) === date && String(values[i][1] || '').trim().toLowerCase() === targetUser) {
      return i + 2;
    }
  }
  return -1;
}

function getIbadahRowMap_(sheet) {
  const map = {};
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;
  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (let i = 0; i < values.length; i++) {
    const d = formatDateCell_(values[i][0]);
    const u = String(values[i][1] || '').trim().toLowerCase();
    if (d && u) map[d + '|' + u] = i + 2;
  }
  return map;
}

// ======================== TARGETS HANDLERS ========================

function readTargets_(ss) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.targets);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  const targets = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const id = String(r[0] || '').trim();
    const text = String(r[1] || '').trim();
    if (!id && !text) continue;

    const targetCount = Math.max(1, parseInt(r[2], 10) || 8);
    const currentCount = Math.max(0, Math.min(targetCount, parseInt(r[3], 10) || 0));
    const rewardText = String(r[4] || '').trim();
    const rewardImage = String(r[5] || '').trim() || null;
    const createdBy = String(r[6] || '').trim() || null;
    const updatedAt = formatTimestampCell_(r[7]);

    targets.push({
      id: id || ('target-' + (i + 2)),
      text: text,
      targetCount: targetCount,
      currentCount: currentCount,
      rewardText: rewardText,
      rewardImage: rewardImage,
      createdBy: createdBy,
      updatedAt: updatedAt
    });
  }

  return targets;
}

function handleTargetAdd_(ss, data) {
  requireTargetAdmin_(data.actor || (data.target && data.target.createdBy));
  const normalized = normalizeTargetInput_(data.target || data);
  if (!normalized.target.text) throw new Error('Nama target wajib diisi.');

  const sheet = ensureSheet_(ss, SHEET_NAMES.targets);
  const rowIdx = findRowById_(sheet, normalized.target.id, 8);
  const writeRow = rowIdx > 0 ? rowIdx : findNextEmptyRow_(sheet, 8);
  writeTargetRow_(sheet, writeRow, normalized.target);

  const version = bumpVersion_();
  return { ok: true, target: normalized.target, imageSkipped: normalized.imageSkipped, version: version };
}

function handleTargetUpdate_(ss, data) {
  requireTargetAdmin_(data.actor);
  const incoming = data.target || data;
  const id = String(incoming.id || '').trim();
  if (!id) throw new Error('ID target tidak valid.');

  const sheet = ensureSheet_(ss, SHEET_NAMES.targets);
  const rowIdx = findRowById_(sheet, id, 8);

  if (rowIdx === -1) {
    const normalized = normalizeTargetInput_(incoming);
    if (!normalized.target.text) throw new Error('Target tidak ditemukan.');
    const targetRow = findNextEmptyRow_(sheet, 8);
    writeTargetRow_(sheet, targetRow, normalized.target);
    const version = bumpVersion_();
    return { ok: true, target: normalized.target, imageSkipped: normalized.imageSkipped, version: version };
  }

  const existing = sheet.getRange(rowIdx, 1, 1, 8).getValues()[0];
  const targetCount = incoming.targetCount !== undefined
    ? Math.max(1, parseInt(incoming.targetCount, 10) || 8)
    : Math.max(1, parseInt(existing[2], 10) || 8);
  const currentCount = incoming.currentCount !== undefined
    ? Math.max(0, Math.min(targetCount, parseInt(incoming.currentCount, 10) || 0))
    : Math.max(0, Math.min(targetCount, parseInt(existing[3], 10) || 0));

  let rewardImage = String(existing[5] || '').trim() || null;
  let imageSkipped = false;
  if (incoming.rewardImage !== undefined) {
    const checkedImg = sanitizeRewardImage_(incoming.rewardImage);
    rewardImage = checkedImg.value;
    imageSkipped = checkedImg.skipped;
  }

  const merged = {
    id: id,
    text: incoming.text !== undefined ? String(incoming.text || '').trim() : String(existing[1] || '').trim(),
    targetCount: targetCount,
    currentCount: currentCount,
    rewardText: incoming.rewardText !== undefined ? String(incoming.rewardText || '').trim() : String(existing[4] || '').trim(),
    rewardImage: rewardImage,
    createdBy: incoming.createdBy !== undefined ? (String(incoming.createdBy || '').trim() || null) : (String(existing[6] || '').trim() || null),
    updatedAt: nowIsoJakarta_()
  };

  writeTargetRow_(sheet, rowIdx, merged);
  const version = bumpVersion_();
  return { ok: true, target: merged, imageSkipped: imageSkipped, version: version };
}

function handleTargetDelete_(ss, data) {
  requireTargetAdmin_(data.actor);
  const sheet = ensureSheet_(ss, SHEET_NAMES.targets);
  const id = String(data.id || '').trim();
  if (!id) throw new Error('ID target tidak valid.');

  const rowIdx = findRowById_(sheet, id, 8);
  if (rowIdx === -1) return { ok: true, deleted: false, version: getVersion_() };

  sheet.deleteRow(rowIdx);
  const version = bumpVersion_();
  return { ok: true, deleted: true, version: version };
}

function handleTargetSyncAll_(ss, data) {
  requireTargetAdmin_(data.actor);
  const sheet = ensureSheet_(ss, SHEET_NAMES.targets);
  const records = Array.isArray(data.records) ? data.records : [];
  if (records.length === 0) return { ok: true, added: 0, imageSkipped: false, version: getVersion_() };

  const existingIds = getIdRowMap_(sheet, 8);
  let nextRow = findNextEmptyRow_(sheet, 8);
  let added = 0;
  let anySkipped = false;

  records.forEach(function (rec) {
    const normalized = normalizeTargetInput_(rec);
    if (!normalized.target.text) return;
    if (normalized.imageSkipped) anySkipped = true;

    const existingRow = existingIds[normalized.target.id];
    if (existingRow) {
      writeTargetRow_(sheet, existingRow, normalized.target);
    } else {
      writeTargetRow_(sheet, nextRow, normalized.target);
      existingIds[normalized.target.id] = nextRow;
      nextRow++;
      added++;
    }
  });

  const version = bumpVersion_();
  return { ok: true, added: added, imageSkipped: anySkipped, version: version };
}

function normalizeTargetInput_(raw) {
  const id = String(raw && raw.id ? raw.id : (Date.now() + '-' + Math.floor(Math.random() * 10000))).trim();
  const targetCount = Math.max(1, parseInt(raw && raw.targetCount, 10) || 16);
  const currentCount = Math.max(0, Math.min(targetCount, parseInt(raw && raw.currentCount, 10) || 0));
  const checkedImg = sanitizeRewardImage_(raw && raw.rewardImage);
  return {
    target: {
      id: id,
      text: String(raw && raw.text ? raw.text : '').trim(),
      targetCount: targetCount,
      currentCount: currentCount,
      rewardText: String(raw && raw.rewardText ? raw.rewardText : '').trim(),
      rewardImage: checkedImg.value,
      createdBy: raw && raw.createdBy ? (String(raw.createdBy).trim() || null) : null,
      updatedAt: nowIsoJakarta_()
    },
    imageSkipped: checkedImg.skipped
  };
}

function sanitizeRewardImage_(img) {
  const raw = String(img || '').trim();
  if (!raw) return { value: null, skipped: false };
  const isSafeSource = raw.indexOf('data:image/') === 0 || raw.indexOf('https://') === 0 || raw.indexOf('http://') === 0;
  if (!isSafeSource) return { value: null, skipped: true };
  if (raw.length > MAX_IMAGE_CHARS) return { value: null, skipped: true };
  return { value: raw, skipped: false };
}

function writeTargetRow_(sheet, rowIdx, target) {
  sheet.getRange(rowIdx, 1, 1, 8).setValues([[
    "'" + target.id,
    safeCellText_(target.text),
    target.targetCount,
    target.currentCount,
    safeCellText_(target.rewardText),
    target.rewardImage ? ("'" + target.rewardImage) : '',
    safeCellText_(target.createdBy || ''),
    "'" + (target.updatedAt || nowIsoJakarta_())
  ]]);
}

function requireTargetAdmin_(actor) {
  const name = String(actor || '').trim().toLowerCase();
  if (TARGET_ADMINS.indexOf(name) === -1) {
    throw new Error('Hanya admin (Fiky / Tata) yang dapat mengubah target.');
  }
}

// ======================== USERS HANDLERS ========================

function readUsers_(ss) {
  const sheet = ensureSheet_(ss, SHEET_NAMES.users);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  const seen = {};
  const users = [];

  for (let i = 0; i < values.length; i++) {
    const name = String(values[i][0] || '').trim();
    if (!name) continue;
    const key = name.toLowerCase();
    if (seen[key]) continue;
    seen[key] = true;
    users.push(name);
  }

  return users;
}

function handleUserRegister_(ss, data) {
  const name = String(data.username || data.name || '').trim();
  if (!name) throw new Error('Nama pengguna wajib diisi.');

  const sheet = ensureSheet_(ss, SHEET_NAMES.users);
  const lastRow = sheet.getLastRow();
  const role = TARGET_ADMINS.indexOf(name.toLowerCase()) !== -1 ? 'Admin' : 'Anggota';
  const now = nowIsoJakarta_();

  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < values.length; i++) {
      const existingName = String(values[i][0] || '').trim();
      if (existingName.toLowerCase() === name.toLowerCase()) {
        sheet.getRange(i + 2, 3).setValue("'" + now);
        return { ok: true, user: existingName, added: false, version: getVersion_() };
      }
    }
  }

  const nextRow = findNextEmptyRow_(sheet, 3);
  sheet.getRange(nextRow, 1, 1, 3).setValues([[safeCellText_(name), role, "'" + now]]);
  const version = bumpVersion_();
  return { ok: true, user: name, added: true, version: version };
}

function handleUserSyncAll_(ss, data) {
  const list = Array.isArray(data.users) ? data.users : [];
  let added = 0;
  list.forEach(function (u) {
    const clean = String(u || '').trim();
    if (!clean) return;
    const res = handleUserRegister_(ss, { username: clean });
    if (res.added) added++;
  });
  return { ok: true, added: added, version: getVersion_() };
}

// ======================== SHARED HELPERS ========================

function ensureSheet_(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    const headers = SHEET_HEADERS[name];
    if (headers && headers.length > 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

function findNextEmptyRow_(sheet, colCount) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;
  const values = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    const hasData = values[i].some(function (cell) {
      return cell !== '' && cell !== null && cell !== undefined;
    });
    if (hasData) return i + 3;
  }
  return 2;
}

function findRowById_(sheet, id, colCount) {
  const target = String(id || '').trim();
  if (!target) return -1;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0] || '').trim() === target) {
      return i + 2;
    }
  }
  return -1;
}

function getIdRowMap_(sheet, colCount) {
  const map = {};
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    const id = String(values[i][0] || '').trim();
    if (id) map[id] = i + 2;
  }
  return map;
}

function verifyToken_(provided) {
  const propToken = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  const expected = propToken !== null && propToken !== '' ? propToken : DEFAULT_API_TOKEN;
  if (!expected) return true;
  return String(provided || '') === expected;
}

function getVersion_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(VERSION_KEY);
  if (cached) return cached;

  const props = PropertiesService.getScriptProperties();
  let version = props.getProperty(VERSION_KEY);
  if (!version) {
    version = '1';
    props.setProperty(VERSION_KEY, version);
  }
  cache.put(VERSION_KEY, version, CACHE_TTL_SECONDS);
  return version;
}

function bumpVersion_() {
  const next = String(Date.now());
  PropertiesService.getScriptProperties().setProperty(VERSION_KEY, next);
  CacheService.getScriptCache().put(VERSION_KEY, next, CACHE_TTL_SECONDS);
  return next;
}

function todayJakarta_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
}

function nowIsoJakarta_() {
  return Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd'T'HH:mm:ss+07:00");
}

function normalizeDateString_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  const match = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return match ? match[1] : s;
}

function normalizeDateTimeString_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, "yyyy-MM-dd'T'HH:mm");
  }
  return String(val).trim();
}

function formatDateCell_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  const isoMatch = s.match(/^(\d{4}-\d{2}-\d{2})/);
  if (isoMatch) return isoMatch[1];
  const d = new Date(s);
  if (!isNaN(d.getTime())) return Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd');
  return s;
}

function formatDateTimeCell_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, "yyyy-MM-dd'T'HH:mm");
  }
  return String(val).trim();
}

function formatTimestampCell_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, "yyyy-MM-dd'T'HH:mm:ss+07:00");
  }
  return String(val).trim();
}

function parseAmount_(val) {
  if (typeof val === 'number' && isFinite(val)) return val;
  let s = String(val || '').trim();
  if (!s) return 0;
  s = s.replace(/Rp\.?\s*/gi, '').replace(/\s+/g, '');
  // Deteksi format angka Indonesia (mis. 50.000,50) vs US (50,000.50)
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) {
    s = s.replace(/,/g, '');
  } else if (s.indexOf(',') !== -1 && s.indexOf('.') === -1) {
    s = s.replace(',', '.');
  }
  const num = Number(s);
  return isFinite(num) ? num : 0;
}

function isTruthyCell_(val) {
  if (val === true || val === 1) return true;
  const s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === '✓' || s === 'ya' || s === 'yes' || s === '1' || s === 'selesai';
}

function safeCellText_(val) {
  const s = String(val === null || val === undefined ? '' : val);
  if (s && /^[=+\-@\t\r]/.test(s)) {
    return "'" + s;
  }
  return s;
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
