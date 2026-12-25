/**
 * ============================================================================
 * RAPORT CEMERLANG — BACKEND GOOGLE APPS SCRIPT (Code.gs)
 * Sinkron 100% dengan Index.html (Auth, Dashboard, Penilaian, Raport,
 * Administrasi, Leger Kelas, Perwalian, Kokurikuler, & Ekstrakurikuler)
 * ============================================================================
 */

const SHEETS_SCHEMA = {
  Users: ['id_user', 'username', 'password_hash', 'salt', 'nama_lengkap', 'nip', 'role', 'created_at'],
  Sessions: ['token', 'id_user', 'created_at', 'expires_at'],
  Sekolah: ['key', 'value'],
  Kelas: ['id_kelas', 'nama_kelas', 'tingkat', 'fase', 'wali_kelas', 'nip_wali_kelas'],
  Siswa: ['nisn', 'nis', 'nama_siswa', 'id_kelas', 'jenis_kelamin', 'password_siswa', 'ttl', 'biodata_json'],
  Mapel: [
    'id_mapel', 'nama_mapel', 'kelompok', 'id_kelas', 'id_guru', 'jumlah_jp',
    'bobot_sumatif', 'bobot_sas', 'lm1_title', 'lm2_title', 'lm3_title', 'lm4_title',
    'status_kirim', 'tgl_kirim', 'urutan'
  ],
  Nilai: [
    'id_nilai', 'id_mapel', 'nisn', 'lm1', 'lm2', 'lm3', 'lm4',
    'rata_sumatif', 'nilai_sas', 'nilai_akhir', 'capaian_kompetensi', 'updated_at'
  ],
  RaportHal2: [
    'nisn', 'id_kelas', 'kokurikuler', 'ekskul_json', 'prestasi_json',
    't2q_pba_json', 'sakit', 'izin', 'alpa', 'catatan_wali', 'updated_at'
  ],
  Kokurikuler: [
    'id_kokurikuler', 'id_kelas', 'dpl_panca_cinta', 'deskripsi',
    'koordinator', 'nilai_json', 'status_kirim', 'tgl_kirim', 'updated_at'
  ],
  Ekstrakurikuler: [
    'id_ekskul', 'nama_ekskul', 'id_pembina', 'nama_pembina',
    'keterangan_default', 'nilai_json', 'status_kirim', 'tgl_kirim', 'updated_at'
  ]
};

/**
 * Entry point Web App: menyajikan file Index.html
 */
function doGet() {
  var tpl;
  try {
    tpl = HtmlService.createHtmlOutputFromFile('Index');
  } catch (e) {
    tpl = HtmlService.createHtmlOutputFromFile('Index.html');
  }
  return tpl
    .setTitle('RAPORT CEMERLANG')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ==================== HELPER SPREADSHEET & SCHEMA ==================== */

function getDb_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Active Spreadsheet tidak ditemukan. Pastikan Apps Script terikat pada Google Sheets.');
  }
  return ss;
}

/**
 * Memastikan sheet ada dan seluruh kolom header yang diperlukan tersedia
 * tanpa menghapus data lama (aman untuk migrasi versi).
 */
function ensureSheet_(sheetName) {
  var ss = getDb_();
  var requiredHeaders = SHEETS_SCHEMA[sheetName];
  var sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
    sh.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    sh.getRange(1, 1, 1, requiredHeaders.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    return sh;
  }

  var lastCol = sh.getLastColumn();
  if (lastCol === 0) {
    sh.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    sh.getRange(1, 1, 1, requiredHeaders.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    return sh;
  }

  var existingHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || '').trim();
  });
  var missing = [];
  requiredHeaders.forEach(function (h) {
    if (existingHeaders.indexOf(h) === -1) missing.push(h);
  });

  if (missing.length > 0) {
    sh.getRange(1, lastCol + 1, 1, missing.length).setValues([missing]);
    sh.getRange(1, lastCol + 1, 1, missing.length).setFontWeight('bold');
  }
  return sh;
}

function ensureAllSheets_() {
  Object.keys(SHEETS_SCHEMA).forEach(function (name) {
    ensureSheet_(name);
  });
}

function readSheetObjects_(sheetName) {
  var sh = ensureSheet_(sheetName);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol === 0) return [];

  var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var headers = values[0].map(function (h) { return String(h || '').trim(); });
  var list = [];

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var hasValue = false;
    var obj = { _row: r + 1 };
    for (var c = 0; c < headers.length; c++) {
      var key = headers[c];
      if (!key) continue;
      var val = row[c];
      if (val !== '' && val !== null && val !== undefined) hasValue = true;
      // Konversi objek Date ke string agar tidak gagal serialisasi di google.script.run
      if (val instanceof Date) {
        val = val.toISOString();
      }
      obj[key] = val === null || val === undefined ? '' : val;
    }
    if (hasValue) list.push(obj);
  }
  return list;
}

/**
 * Mengambil nilai kolom secara fleksibel (mendukung perbedaan huruf besar/kecil
 * atau alias nama kolom dari versi spreadsheet sebelumnya).
 */
function getField_(obj, candidates) {
  if (!obj || !candidates) return '';
  for (var i = 0; i < candidates.length; i++) {
    var key = candidates[i];
    if (key in obj && obj[key] !== '' && obj[key] !== null && obj[key] !== undefined) {
      return obj[key];
    }
  }
  var keys = Object.keys(obj);
  for (var j = 0; j < candidates.length; j++) {
    var target = normStr_(candidates[j]).replace(/[_\s-]+/g, '');
    for (var k = 0; k < keys.length; k++) {
      var kNorm = normStr_(keys[k]).replace(/[_\s-]+/g, '');
      if (kNorm === target && obj[keys[k]] !== '' && obj[keys[k]] !== null && obj[keys[k]] !== undefined) {
        return obj[keys[k]];
      }
    }
  }
  return '';
}

function getSheetHeaders_(sh) {
  var lastCol = sh.getLastColumn();
  if (lastCol === 0) return [];
  return sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || '').trim();
  });
}

function writeRowByHeaders_(sh, rowIndex, dataObj, textCols) {
  var headers = getSheetHeaders_(sh);
  var rowVals = headers.map(function (h) {
    return (h in dataObj) && dataObj[h] !== undefined && dataObj[h] !== null ? dataObj[h] : '';
  });
  var range = sh.getRange(rowIndex, 1, 1, headers.length);
  if (textCols && textCols.length) {
    textCols.forEach(function (colName) {
      var idx = headers.indexOf(colName);
      if (idx !== -1) {
        sh.getRange(rowIndex, idx + 1).setNumberFormat('@');
      }
    });
  }
  range.setValues([rowVals]);
}

function appendRowByHeaders_(sh, dataObj, textCols) {
  var nextRow = sh.getLastRow() + 1;
  writeRowByHeaders_(sh, nextRow, dataObj, textCols);
  return nextRow;
}

function normStr_(v) {
  return String(v === null || v === undefined ? '' : v).trim().replace(/\s+/g, ' ').toLowerCase();
}

function strVal_(v) {
  return String(v === null || v === undefined ? '' : v).trim();
}

function safeJsonParse_(raw, fallback) {
  if (raw === null || raw === undefined || raw === '') return fallback;
  if (typeof raw === 'object') return raw;
  try {
    return JSON.parse(String(raw));
  } catch (e) {
    return fallback;
  }
}

function mapT2qPbaPredikatToDesc_(predikat) {
  var p = strVal_(predikat).toUpperCase();
  if (p === 'A') return 'Sangat Baik';
  if (p === 'B') return 'Baik';
  if (p === 'C') return 'Cukup';
  return '';
}

function normalizeT2qPbaList_(rawJson) {
  var parsed = safeJsonParse_(rawJson, []);
  var defaults = [
    { mapel: 'T2Q', predikat: '', deskripsi: '' },
    { mapel: 'PBA', predikat: '', deskripsi: '' }
  ];
  if (!Array.isArray(parsed) || !parsed.length) return defaults;

  var byName = {};
  parsed.forEach(function (item) {
    if (!item || !item.mapel) return;
    var key = strVal_(item.mapel).toUpperCase();
    var pred = strVal_(item.predikat).toUpperCase();
    var desc = strVal_(item.deskripsi) || mapT2qPbaPredikatToDesc_(pred);
    byName[key] = {
      mapel: strVal_(item.mapel),
      predikat: pred,
      deskripsi: desc
    };
  });

  var result = [
    byName['T2Q'] || defaults[0],
    byName['PBA'] || defaults[1]
  ];
  parsed.forEach(function (item) {
    if (!item || !item.mapel) return;
    var key = strVal_(item.mapel).toUpperCase();
    if (key !== 'T2Q' && key !== 'PBA') {
      var pred = strVal_(item.predikat).toUpperCase();
      result.push({
        mapel: strVal_(item.mapel),
        predikat: pred,
        deskripsi: strVal_(item.deskripsi) || mapT2qPbaPredikatToDesc_(pred)
      });
    }
  });
  return result;
}

/**
 * Menormalkan data biodata lengkap peserta didik (17 poin Identitas Peserta Didik).
 */
function normalizeBiodataSiswa_(rawJson) {
  var parsed = safeJsonParse_(rawJson, {});
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) parsed = {};
  return {
    agama: strVal_(parsed.agama || 'Islam'),
    status_keluarga: strVal_(parsed.status_keluarga || 'Anak Kandung'),
    anak_ke: strVal_(parsed.anak_ke),
    alamat_siswa: strVal_(parsed.alamat_siswa),
    telp_rumah: strVal_(parsed.telp_rumah),
    sekolah_asal: strVal_(parsed.sekolah_asal),
    diterima_kelas: strVal_(parsed.diterima_kelas),
    diterima_tanggal: strVal_(parsed.diterima_tanggal),
    nama_ayah: strVal_(parsed.nama_ayah),
    nama_ibu: strVal_(parsed.nama_ibu),
    alamat_ortu: strVal_(parsed.alamat_ortu),
    telp_ortu: strVal_(parsed.telp_ortu),
    pekerjaan_ayah: strVal_(parsed.pekerjaan_ayah),
    pekerjaan_ibu: strVal_(parsed.pekerjaan_ibu),
    nama_wali: strVal_(parsed.nama_wali),
    alamat_wali: strVal_(parsed.alamat_wali),
    telp_wali: strVal_(parsed.telp_wali),
    pekerjaan_wali: strVal_(parsed.pekerjaan_wali)
  };
}

function generateId_(prefix) {
  return prefix + '-' + Utilities.getUuid().slice(0, 8).toUpperCase();
}

function generateStudentPassCode_(seed) {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var raw = String(seed || Utilities.getUuid());
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  var out = '';
  for (var i = 0; i < 6; i++) {
    var b = digest[i] < 0 ? digest[i] + 256 : digest[i];
    out += chars.charAt(b % chars.length);
  }
  return out;
}

function formatTanggalIndo_(dateObj) {
  var bulan = [
    'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
  ];
  var d = dateObj || new Date();
  return d.getDate() + ' ' + bulan[d.getMonth()] + ' ' + d.getFullYear();
}

function sortMapelsForRaport_(mapels) {
  return (mapels || []).slice().sort(function (a, b) {
    var ua = a.urutan !== '' && a.urutan !== null && a.urutan !== undefined && !isNaN(Number(a.urutan)) ? Number(a.urutan) : 9999;
    var ub = b.urutan !== '' && b.urutan !== null && b.urutan !== undefined && !isNaN(Number(b.urutan)) ? Number(b.urutan) : 9999;
    if (ua !== ub) return ua - ub;
    return strVal_(a.nama_mapel).localeCompare(strVal_(b.nama_mapel));
  });
}

/* ==================== KEAMANAN PASSWORD & SESI ==================== */

function computeDigestHex_(algorithm, rawText) {
  var digest = Utilities.computeDigest(algorithm, String(rawText), Utilities.Charset.UTF_8);
  return digest.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function computeDigestB64_(algorithm, rawText) {
  var digest = Utilities.computeDigest(algorithm, String(rawText), Utilities.Charset.UTF_8);
  return Utilities.base64Encode(digest);
}

function hashPassword_(password, salt) {
  var raw = String(salt || '') + '::' + String(password || '');
  return computeDigestHex_(Utilities.DigestAlgorithm.SHA_256, raw);
}

/**
 * Memverifikasi password terhadap format hash saat ini, format hash lama,
 * serta plaintext yang diinput manual di sheet.
 */
function verifyPasswordDetailed_(userRow, plainPassword) {
  var plain = String(plainPassword === null || plainPassword === undefined ? '' : plainPassword);
  if (!plain) return { matched: false, needsUpgrade: false };

  var storedPrimary = strVal_(getField_(userRow, ['password_hash', 'pass_hash', 'hash_password']));
  var storedLegacy = strVal_(getField_(userRow, ['password', 'pwd', 'sandi']));
  var salt = strVal_(getField_(userRow, ['salt', 'password_salt']));

  var storedCandidates = [];
  if (storedPrimary) storedCandidates.push(storedPrimary);
  if (storedLegacy && storedCandidates.indexOf(storedLegacy) === -1) storedCandidates.push(storedLegacy);
  if (!storedCandidates.length) return { matched: false, needsUpgrade: false };

  // 1. Cek format standar terbaru: SHA256(salt + '::' + password)
  if (salt && storedPrimary) {
    var currentHash = hashPassword_(plain, salt);
    if (storedPrimary.toLowerCase() === currentHash.toLowerCase()) {
      return { matched: true, needsUpgrade: false };
    }
  }

  // 2. Cek kecocokan plaintext
  for (var pIdx = 0; pIdx < storedCandidates.length; pIdx++) {
    if (storedCandidates[pIdx] === plain) {
      return { matched: true, needsUpgrade: true };
    }
  }

  // 3. Cek format hash lama (dengan/tanpa salt & ScriptProperties secret)
  var rawVariants = [plain, '::' + plain, ':' + plain];

  if (salt) {
    rawVariants.push(
      salt + '::' + plain,
      salt + ':' + plain,
      plain + ':' + salt,
      plain + '::' + salt,
      salt + plain,
      plain + salt,
      salt + '|' + plain,
      plain + '|' + salt,
      salt + '_' + plain,
      plain + '_' + salt
    );
  }

  var peppers = ['RAPORT_CEMERLANG', 'RAPORT-CEMERLANG', 'RC_SECRET'];
  try {
    var props = PropertiesService.getScriptProperties().getProperties() || {};
    Object.keys(props).forEach(function (pk) {
      var pv = strVal_(props[pk]);
      if (pv && pv.length <= 128 && peppers.indexOf(pv) === -1) {
        peppers.push(pv);
      }
    });
  } catch (e) {}

  peppers.forEach(function (pep) {
    rawVariants.push(
      pep + plain,
      plain + pep,
      pep + ':' + plain,
      plain + ':' + pep,
      pep + '::' + plain,
      plain + '::' + pep
    );
    if (salt) {
      rawVariants.push(
        salt + ':' + plain + ':' + pep,
        pep + ':' + salt + ':' + plain,
        salt + '::' + plain + '::' + pep,
        pep + '::' + salt + '::' + plain,
        salt + plain + pep,
        pep + salt + plain
      );
    }
  });

  var algos = [
    Utilities.DigestAlgorithm.SHA_256,
    Utilities.DigestAlgorithm.SHA_512,
    Utilities.DigestAlgorithm.MD5
  ];

  for (var cIdx = 0; cIdx < storedCandidates.length; cIdx++) {
    var stored = storedCandidates[cIdx];
    var storedLower = stored.toLowerCase();
    for (var aIdx = 0; aIdx < algos.length; aIdx++) {
      var algo = algos[aIdx];
      for (var vIdx = 0; vIdx < rawVariants.length; vIdx++) {
        var variant = rawVariants[vIdx];
        if (computeDigestHex_(algo, variant) === storedLower || computeDigestB64_(algo, variant) === stored) {
          return { matched: true, needsUpgrade: true };
        }
      }
    }
  }

  return { matched: false, needsUpgrade: false };
}

function verifyPassword_(userRow, plainPassword) {
  return verifyPasswordDetailed_(userRow, plainPassword).matched;
}

function createSession_(idUser) {
  var uid = strVal_(idUser);
  if (!uid) {
    throw new Error('ID pengguna tidak valid saat membuat sesi login.');
  }
  var token = Utilities.getUuid() + '-' + new Date().getTime();
  var now = new Date();
  var expires = new Date(now.getTime() + 1000 * 60 * 60 * 12); // 12 jam

  var sh = ensureSheet_('Sessions');
  appendRowByHeaders_(sh, {
    token: token,
    id_user: uid,
    created_at: now.toISOString(),
    expires_at: expires.toISOString()
  }, ['token', 'id_user', 'created_at', 'expires_at']);

  try {
    CacheService.getScriptCache().put('SESS_' + token, uid, 21600);
  } catch (e) {}

  return token;
}

function getUserByToken_(token) {
  var tk = strVal_(token);
  if (!tk) return null;

  var idUser = '';
  try {
    idUser = CacheService.getScriptCache().get('SESS_' + tk) || '';
  } catch (e) {}

  if (!idUser) {
    var sessions = readSheetObjects_('Sessions');
    var nowMs = new Date().getTime();
    for (var i = sessions.length - 1; i >= 0; i--) {
      if (strVal_(sessions[i].token) === tk) {
        var expVal = sessions[i].expires_at;
        var expMs = expVal instanceof Date ? expVal.getTime() : Date.parse(String(expVal || ''));
        if (!isNaN(expMs) && expMs < nowMs) return null;
        idUser = strVal_(sessions[i].id_user);
        try {
          CacheService.getScriptCache().put('SESS_' + tk, idUser, 21600);
        } catch (e) {}
        break;
      }
    }
  }

  if (!idUser) return null;
  var users = readSheetObjects_('Users');
  for (var j = 0; j < users.length; j++) {
    var uid = strVal_(getField_(users[j], ['id_user', 'user_id', 'id']));
    if (uid === idUser) {
      return sanitizeUser_(users[j]);
    }
  }
  return null;
}

function sanitizeUser_(u) {
  return {
    id_user: strVal_(getField_(u, ['id_user', 'user_id', 'id'])),
    username: strVal_(getField_(u, ['username', 'user', 'nama_pengguna'])),
    nama_lengkap: strVal_(getField_(u, ['nama_lengkap', 'nama', 'nama_guru', 'full_name'])),
    nip: strVal_(getField_(u, ['nip'])),
    role: strVal_(getField_(u, ['role', 'peran', 'level']) || 'GURU').toUpperCase()
  };
}

function requireAuth_(token, requireAdmin) {
  var user = getUserByToken_(token);
  if (!user) throw new Error('Sesi login telah berakhir. Silakan masuk kembali.');
  if (requireAdmin && user.role !== 'ADMIN') {
    throw new Error('Akses ditolak. Fitur ini khusus Administrator.');
  }
  return user;
}

/* ==================== IDENTITAS SEKOLAH ==================== */

function getSekolahObj_() {
  var rows = readSheetObjects_('Sekolah');
  var obj = {
    instansi: 'KEMENTERIAN AGAMA REPUBLIK INDONESIA',
    label_satuan: 'Madrasah',
    jenjang: 'MADRASAH IBTIDAIYAH (MI)',
    logo_sampul_mode: 'KEMENAG',
    nama_sekolah: '',
    nsm: '',
    npsn: '',
    alamat: '',
    kode_pos: '',
    kelurahan: '',
    kecamatan: '',
    kab_kota: '',
    provinsi: '',
    website: '',
    email: '',
    kecamatan_provinsi: '',
    tahun_ajaran: '2026/2027',
    semester: 'Ganjil',
    kota: '',
    tanggal_raport: '',
    kepala_sekolah: '',
    nip_kepala_sekolah: '',
    logo_sekolah: ''
  };
  rows.forEach(function (r) {
    var k = strVal_(r.key);
    if (k) obj[k] = r.value === null || r.value === undefined ? '' : String(r.value);
  });
  if (!obj.nip_kepala_sekolah && obj.nbm_kepala_sekolah) {
    obj.nip_kepala_sekolah = obj.nbm_kepala_sekolah;
  }
  return obj;
}

function saveSekolahObj_(payload) {
  var sh = ensureSheet_('Sekolah');
  var rows = readSheetObjects_('Sekolah');
  var rowMap = {};
  rows.forEach(function (r) {
    rowMap[strVal_(r.key)] = r._row;
  });

  Object.keys(payload).forEach(function (key) {
    var val = payload[key] === null || payload[key] === undefined ? '' : String(payload[key]);
    if (rowMap[key]) {
      writeRowByHeaders_(sh, rowMap[key], { key: key, value: val }, ['key', 'value']);
    } else {
      appendRowByHeaders_(sh, { key: key, value: val }, ['key', 'value']);
    }
  });
}

/* ==================== API AUTH & SYSTEM STATUS ==================== */

function apiGetSystemStatus(token) {
  try {
    ensureAllSheets_();
    var users = readSheetObjects_('Users').filter(function (u) {
      return strVal_(getField_(u, ['username', 'user', 'nama_pengguna'])) !== '';
    });
    var sekolah = getSekolahObj_();
    var initialized = users.length > 0;
    var user = initialized ? getUserByToken_(token) : null;

    return {
      success: true,
      initialized: initialized,
      loggedIn: !!user,
      user: user,
      sekolah: sekolah
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiCompleteInitialSetup(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    ensureAllSheets_();
    var users = readSheetObjects_('Users');
    if (users.length > 0) {
      throw new Error('Aplikasi sudah pernah diaktivasi sebelumnya. Silakan login menggunakan akun Administrator.');
    }

    var username = strVal_(payload.username);
    var password = String(payload.password || '');
    var namaLengkap = strVal_(payload.nama_lengkap);
    if (!username || /\s/.test(username)) throw new Error('Username wajib diisi dan tanpa spasi.');
    if (password.length < 6) throw new Error('Password minimal 6 karakter.');
    if (!namaLengkap) throw new Error('Nama lengkap administrator wajib diisi.');

    saveSekolahObj_({
      nama_sekolah: strVal_(payload.nama_sekolah),
      tahun_ajaran: strVal_(payload.tahun_ajaran || '2026/2027'),
      semester: strVal_(payload.semester || 'Ganjil')
    });

    var idUser = generateId_('USR');
    var salt = Utilities.getUuid().slice(0, 12);
    var shUsers = ensureSheet_('Users');
    appendRowByHeaders_(shUsers, {
      id_user: idUser,
      username: username,
      password_hash: hashPassword_(password, salt),
      salt: salt,
      nama_lengkap: namaLengkap,
      nip: strVal_(payload.nip),
      role: 'ADMIN',
      created_at: new Date().toISOString()
    }, ['id_user', 'username', 'nip']);

    var token = createSession_(idUser);
    return {
      success: true,
      token: token,
      user: {
        id_user: idUser,
        username: username,
        nama_lengkap: namaLengkap,
        nip: strVal_(payload.nip),
        role: 'ADMIN'
      },
      message: 'Aktivasi RAPORT CEMERLANG berhasil! Selamat datang, ' + namaLengkap + '.'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiLogin(username, password) {
  try {
    ensureAllSheets_();
    var uname = normStr_(username);
    var plainPass = String(password === null || password === undefined ? '' : password);

    if (!uname || !plainPass) {
      return { success: false, message: 'Username dan password wajib diisi.' };
    }

    var users = readSheetObjects_('Users').filter(function (u) {
      return strVal_(getField_(u, ['username', 'user', 'nama_pengguna'])) !== '';
    });

    if (!users.length) {
      return { success: false, message: 'Belum ada akun terdaftar. Muat ulang halaman untuk melakukan aktivasi awal.' };
    }

    var matchingRows = users.filter(function (u) {
      return normStr_(getField_(u, ['username', 'user', 'nama_pengguna'])) === uname;
    });

    if (!matchingRows.length) {
      return {
        success: false,
        message: 'Username "' + strVal_(username) + '" tidak ditemukan. Periksa kembali penulisan username Anda.'
      };
    }

    var found = null;
    var verifyResult = null;
    for (var i = 0; i < matchingRows.length; i++) {
      var res = verifyPasswordDetailed_(matchingRows[i], plainPass);
      if (res.matched) {
        found = matchingRows[i];
        verifyResult = res;
        break;
      }
    }

    if (!found) {
      return {
        success: false,
        message: 'Password salah untuk username "' + strVal_(username) + '". Pastikan Caps Lock tidak aktif, atau jalankan fungsi resetPasswordAdmin() di Apps Script jika lupa password.'
      };
    }

    var currentId = strVal_(getField_(found, ['id_user', 'user_id', 'id']));
    var needsRowSave = false;

    if (!currentId) {
      currentId = generateId_('USR');
      found.id_user = currentId;
      needsRowSave = true;
    } else if (!strVal_(found.id_user)) {
      found.id_user = currentId;
      needsRowSave = true;
    }

    if (!strVal_(found.role)) {
      found.role = users.length === 1 ? 'ADMIN' : 'GURU';
      needsRowSave = true;
    }

    if (verifyResult && verifyResult.needsUpgrade) {
      var freshSalt = Utilities.getUuid().slice(0, 12);
      found.salt = freshSalt;
      found.password_hash = hashPassword_(plainPass, freshSalt);
      if ('password' in found) found.password = '';
      needsRowSave = true;
    }

    if (needsRowSave && found._row) {
      try {
        var shUsers = ensureSheet_('Users');
        writeRowByHeaders_(shUsers, found._row, found, ['id_user', 'username', 'nip']);
      } catch (migErr) {}
    }

    var user = sanitizeUser_(found);
    var token = createSession_(user.id_user);
    return { success: true, token: token, user: user };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiLogout(token) {
  try {
    var tk = strVal_(token);
    if (tk) {
      try { CacheService.getScriptCache().remove('SESS_' + tk); } catch (e) {}
      var sh = ensureSheet_('Sessions');
      var rows = readSheetObjects_('Sessions');
      for (var i = rows.length - 1; i >= 0; i--) {
        if (strVal_(rows[i].token) === tk) {
          sh.deleteRow(rows[i]._row);
        }
      }
    }
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiChangeMyPassword(token, oldPass, newPass) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    if (String(newPass || '').length < 6) {
      throw new Error('Password baru minimal 6 karakter.');
    }

    var sh = ensureSheet_('Users');
    var users = readSheetObjects_('Users');
    var target = null;
    for (var i = 0; i < users.length; i++) {
      if (strVal_(getField_(users[i], ['id_user', 'user_id', 'id'])) === user.id_user) {
        target = users[i];
        break;
      }
    }
    if (!target) throw new Error('Akun pengguna tidak ditemukan.');
    if (!verifyPassword_(target, String(oldPass || ''))) {
      throw new Error('Password lama tidak sesuai.');
    }

    var newSalt = Utilities.getUuid().slice(0, 12);
    target.salt = newSalt;
    target.password_hash = hashPassword_(String(newPass), newSalt);
    writeRowByHeaders_(sh, target._row, target, ['id_user', 'username', 'nip']);

    return { success: true, message: 'Password berhasil diperbarui.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/* ==================== KALKULASI NILAI & CAPAIAN KOMPETENSI ==================== */

var KKTP_BATAS_KETERCAPAIAN = 80;

function parseScoreOrEmpty_(val) {
  if (val === '' || val === null || val === undefined) return '';
  if (typeof val === 'string') {
    val = val.trim().replace(',', '.');
    if (val === '') return '';
  }
  var n = Number(val);
  if (!isFinite(n)) return '';
  return Math.round(n * 100) / 100;
}

/**
 * Interval Predikat Raport (Nilai Batas Ketercapaian = 80):
 * - 0  - 79 : Belum Tercapai
 * - 80 - 86 : Cukup
 * - 86 - 93 : Baik
 * - 94 - 100: Sangat Baik
 */
function getPredikatCapaian_(score) {
  if (score === '' || score === null || score === undefined || isNaN(Number(score))) {
    return '';
  }
  var n = Number(score);
  if (n >= 94) return 'Sangat Baik';
  if (n > 86) return 'Baik';
  if (n >= KKTP_BATAS_KETERCAPAIAN) return 'Cukup';
  return 'Belum Tercapai';
}

function buildCapaianKompetensi_(lmVals, lmTitles, nilaiAkhir) {
  var entries = [];
  for (var i = 0; i < 4; i++) {
    if (lmVals[i] !== '' && !isNaN(Number(lmVals[i]))) {
      entries.push({
        score: Number(lmVals[i]),
        title: strVal_(lmTitles[i]) || ('Lingkup Materi ' + (i + 1))
      });
    }
  }
  if (!entries.length) {
    if (nilaiAkhir === '' || isNaN(Number(nilaiAkhir))) return '';
    var predNa = getPredikatCapaian_(nilaiAkhir);
    if (predNa === 'Belum Tercapai') {
      return 'Belum mencapai batas ketercapaian (' + KKTP_BATAS_KETERCAPAIAN + ') dan perlu bimbingan lebih lanjut dalam penguasaan materi pembelajaran.';
    }
    return 'Menunjukkan penguasaan kompetensi yang ' + predNa.toLowerCase() + ' secara keseluruhan.';
  }

  entries.sort(function (a, b) { return b.score - a.score; });
  var best = entries[0];
  var lowest = entries[entries.length - 1];
  var bestTitleClean = best.title.replace(/\.+$/, '');
  var lowestTitleClean = lowest.title.replace(/\.+$/, '');
  var predBest = getPredikatCapaian_(best.score);

  if (predBest === 'Belum Tercapai') {
    return 'Belum mencapai batas ketercapaian (' + KKTP_BATAS_KETERCAPAIAN + ') dan perlu bimbingan dalam ' + bestTitleClean + '.';
  }

  var text = 'Menunjukkan penguasaan yang ' + predBest.toLowerCase() + ' dalam ' + bestTitleClean + '.';
  if (lowest.score < KKTP_BATAS_KETERCAPAIAN && normStr_(lowestTitleClean) !== normStr_(bestTitleClean)) {
    text += ' Belum mencapai batas ketercapaian (' + KKTP_BATAS_KETERCAPAIAN + ') dan perlu bimbingan dalam ' + lowestTitleClean + '.';
  }
  return text;
}

function computeNilaiMetrics_(lm1, lm2, lm3, lm4, nilaiSas, bobotSumatif, bobotSas, lmTitles) {
  var v1 = parseScoreOrEmpty_(lm1);
  var v2 = parseScoreOrEmpty_(lm2);
  var v3 = parseScoreOrEmpty_(lm3);
  var v4 = parseScoreOrEmpty_(lm4);
  var vsas = parseScoreOrEmpty_(nilaiSas);

  var nums = [v1, v2, v3, v4].filter(function (v) { return v !== ''; });
  var rataSumatif = nums.length
    ? Math.round((nums.reduce(function (a, b) { return a + b; }, 0) / nums.length) * 100) / 100
    : '';

  var bSum = Number(bobotSumatif);
  var bSas = Number(bobotSas);
  if (isNaN(bSum) || isNaN(bSas) || (bSum + bSas !== 100)) {
    bSum = 60;
    bSas = 40;
  }

  var nilaiAkhir = '';
  if (rataSumatif !== '' && vsas !== '') {
    nilaiAkhir = Math.round(((rataSumatif * bSum) + (vsas * bSas)) / 100);
  } else if (rataSumatif !== '' && bSas === 0) {
    nilaiAkhir = Math.round(rataSumatif);
  } else if (vsas !== '' && bSum === 0) {
    nilaiAkhir = Math.round(vsas);
  }

  var predikat = getPredikatCapaian_(nilaiAkhir);
  var capaian = buildCapaianKompetensi_([v1, v2, v3, v4], lmTitles, nilaiAkhir);
  return {
    lm1: v1,
    lm2: v2,
    lm3: v3,
    lm4: v4,
    rata_sumatif: rataSumatif,
    nilai_sas: vsas,
    nilai_akhir: nilaiAkhir,
    predikat: predikat,
    capaian_kompetensi: capaian
  };
}

function getMapelAuthorized_(user, idMapel) {
  var targetId = strVal_(idMapel);
  if (!targetId) throw new Error('ID mata pelajaran tidak valid.');
  var mapels = readSheetObjects_('Mapel');
  var found = mapels.filter(function (m) {
    return strVal_(m.id_mapel) === targetId;
  })[0];
  if (!found) throw new Error('Data mata pelajaran tidak ditemukan.');
  if (user.role !== 'ADMIN' && strVal_(found.id_guru) !== user.id_user) {
    throw new Error('Anda tidak memiliki hak akses untuk mata pelajaran ini.');
  }
  return found;
}

/* ==================== HELPER PERWALIAN ==================== */

function stripGelar_(name) {
  var s = normStr_(name);
  if (!s) return '';
  s = s.replace(/^(prof|drs|dra|dr|ir|kh|ustadzah|ustadz|ustz|ust|hj|h)\.?\s+/gi, '');
  s = s.replace(/,.*$/, '');
  return s.trim();
}

function getPerwalianClassesForUser_(user) {
  var kelasList = readSheetObjects_('Kelas');
  var uNorm = normStr_(user.nama_lengkap);
  var uClean = stripGelar_(user.nama_lengkap);
  var uNip = strVal_(user.nip);

  var matched = kelasList.filter(function (k) {
    if (user.role === 'ADMIN') return true;
    var wNorm = normStr_(k.wali_kelas);
    var wClean = stripGelar_(k.wali_kelas);
    var wNip = strVal_(k.nip_wali_kelas);
    if (uNip && wNip && uNip === wNip) return true;
    if (uNorm && wNorm && uNorm === wNorm) return true;
    if (uClean && wClean && uClean === wClean) return true;
    return false;
  });

  matched.sort(function (a, b) {
    return strVal_(a.nama_kelas).localeCompare(strVal_(b.nama_kelas));
  });

  return matched.map(function (k) {
    return {
      id_kelas: strVal_(k.id_kelas),
      nama_kelas: strVal_(k.nama_kelas),
      tingkat: strVal_(k.tingkat),
      fase: strVal_(k.fase),
      wali_kelas: strVal_(k.wali_kelas),
      nip_wali_kelas: strVal_(k.nip_wali_kelas)
    };
  });
}

function requirePerwalianAccess_(user, idKelas) {
  var classes = getPerwalianClassesForUser_(user);
  if (!classes.length) {
    throw new Error('Akun Anda tidak terdaftar sebagai Wali Kelas pada kelas mana pun.');
  }
  var targetId = strVal_(idKelas);
  var chosen = targetId
    ? classes.filter(function (c) { return c.id_kelas === targetId; })[0]
    : classes[0];

  if (!chosen) {
    throw new Error('Anda tidak memiliki hak akses perwalian untuk kelas ini.');
  }
  return { kelas: chosen, allClasses: classes };
}

/* ==================== API DASHBOARD & WORKSPACE PENILAIAN ==================== */

function apiGetDashboardData(token) {
  try {
    var user = requireAuth_(token, false);
    var sekolah = getSekolahObj_();
    var kelasList = readSheetObjects_('Kelas');
    var usersList = readSheetObjects_('Users');
    var siswaList = readSheetObjects_('Siswa');
    var nilaiList = readSheetObjects_('Nilai');
    var mapelList = readSheetObjects_('Mapel');

    var kelasMap = {};
    kelasList.forEach(function (k) { kelasMap[strVal_(k.id_kelas)] = strVal_(k.nama_kelas); });

    var guruMap = {};
    usersList.forEach(function (u) {
      var su = sanitizeUser_(u);
      guruMap[su.id_user] = su.nama_lengkap;
    });

    var siswaCountByKelas = {};
    var siswaByKelasSet = {};
    siswaList.forEach(function (s) {
      var idk = strVal_(s.id_kelas);
      var nisn = strVal_(s.nisn);
      if (!idk || !nisn) return;
      siswaCountByKelas[idk] = (siswaCountByKelas[idk] || 0) + 1;
      if (!siswaByKelasSet[idk]) siswaByKelasSet[idk] = {};
      siswaByKelasSet[idk][nisn] = true;
    });

    var nilaiLengkapByMapel = {};
    nilaiList.forEach(function (n) {
      var idm = strVal_(n.id_mapel);
      var nisn = strVal_(n.nisn);
      if (!idm || !nisn) return;
      if (n.nilai_akhir !== '' && n.nilai_akhir !== null && n.nilai_akhir !== undefined) {
        if (!nilaiLengkapByMapel[idm]) nilaiLengkapByMapel[idm] = {};
        nilaiLengkapByMapel[idm][nisn] = true;
      }
    });

    var filteredMapels = mapelList.filter(function (m) {
      if (user.role === 'ADMIN') return true;
      return strVal_(m.id_guru) === user.id_user;
    });

    filteredMapels.sort(function (a, b) {
      var ka = kelasMap[strVal_(a.id_kelas)] || strVal_(a.id_kelas);
      var kb = kelasMap[strVal_(b.id_kelas)] || strVal_(b.id_kelas);
      var kc = ka.localeCompare(kb);
      if (kc !== 0) return kc;
      var ua = a.urutan !== '' && !isNaN(Number(a.urutan)) ? Number(a.urutan) : 9999;
      var ub = b.urutan !== '' && !isNaN(Number(b.urutan)) ? Number(b.urutan) : 9999;
      if (ua !== ub) return ua - ub;
      return strVal_(a.nama_mapel).localeCompare(strVal_(b.nama_mapel));
    });

    var mapels = filteredMapels.map(function (m) {
      var idm = strVal_(m.id_mapel);
      var idk = strVal_(m.id_kelas);
      var validNisnMap = siswaByKelasSet[idk] || {};
      var filledMap = nilaiLengkapByMapel[idm] || {};
      var lengkapCount = 0;
      Object.keys(filledMap).forEach(function (nisn) {
        if (validNisnMap[nisn]) lengkapCount++;
      });

      return {
        id_mapel: idm,
        nama_mapel: strVal_(m.nama_mapel),
        kelompok: strVal_(m.kelompok),
        id_kelas: idk,
        nama_kelas: kelasMap[idk] || idk,
        id_guru: strVal_(m.id_guru),
        nama_guru: guruMap[strVal_(m.id_guru)] || '-',
        jumlah_jp: Number(m.jumlah_jp) || 2,
        bobot_sumatif: m.bobot_sumatif !== '' ? Number(m.bobot_sumatif) : 60,
        bobot_sas: m.bobot_sas !== '' ? Number(m.bobot_sas) : 40,
        status_kirim: strVal_(m.status_kirim || 'BELUM'),
        tgl_kirim: strVal_(m.tgl_kirim),
        urutan: m.urutan !== '' ? Number(m.urutan) : '',
        total_siswa: siswaCountByKelas[idk] || 0,
        siswa_lengkap: lengkapCount
      };
    });

    return {
      success: true,
      mapels: mapels,
      sekolah: sekolah,
      perwalian_kelas: getPerwalianClassesForUser_(user),
      ekskul_list: getEkskulListForUser_(user)
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiGetMapelDetail(token, idMapel) {
  try {
    var user = requireAuth_(token, false);
    var m = getMapelAuthorized_(user, idMapel);
    var idm = strVal_(m.id_mapel);
    var idk = strVal_(m.id_kelas);

    var kelasObj = readSheetObjects_('Kelas').filter(function (k) {
      return strVal_(k.id_kelas) === idk;
    })[0] || {};
    var guruObj = readSheetObjects_('Users').filter(function (u) {
      return strVal_(getField_(u, ['id_user', 'user_id', 'id'])) === strVal_(m.id_guru);
    })[0] || {};

    var bSum = m.bobot_sumatif !== '' ? Number(m.bobot_sumatif) : 60;
    var bSas = m.bobot_sas !== '' ? Number(m.bobot_sas) : 40;
    var lmTitles = [
      strVal_(m.lm1_title) || 'Lingkup Materi 1',
      strVal_(m.lm2_title) || 'Lingkup Materi 2',
      strVal_(m.lm3_title) || 'Lingkup Materi 3',
      strVal_(m.lm4_title) || 'Lingkup Materi 4'
    ];

    var nilaiByNisn = {};
    readSheetObjects_('Nilai').forEach(function (n) {
      if (strVal_(n.id_mapel) === idm) {
        nilaiByNisn[strVal_(n.nisn)] = n;
      }
    });

    var siswaKelas = readSheetObjects_('Siswa')
      .filter(function (s) { return strVal_(s.id_kelas) === idk; })
      .sort(function (a, b) { return strVal_(a.nama_siswa).localeCompare(strVal_(b.nama_siswa)); });

    var students = siswaKelas.map(function (s) {
      var nisn = strVal_(s.nisn);
      var n = nilaiByNisn[nisn] || {};
      var calc = computeNilaiMetrics_(n.lm1, n.lm2, n.lm3, n.lm4, n.nilai_sas, bSum, bSas, lmTitles);
      return {
        nisn: nisn,
        nis: strVal_(s.nis),
        nama_siswa: strVal_(s.nama_siswa),
        jenis_kelamin: strVal_(s.jenis_kelamin || 'L'),
        lm1: calc.lm1,
        lm2: calc.lm2,
        lm3: calc.lm3,
        lm4: calc.lm4,
        rata_sumatif: calc.rata_sumatif,
        nilai_sas: calc.nilai_sas,
        nilai_akhir: calc.nilai_akhir,
        predikat: calc.predikat,
        capaian_kompetensi: calc.capaian_kompetensi
      };
    });

    return {
      success: true,
      mapel: {
        id_mapel: idm,
        nama_mapel: strVal_(m.nama_mapel),
        kelompok: strVal_(m.kelompok),
        id_kelas: idk,
        nama_kelas: strVal_(kelasObj.nama_kelas || idk),
        id_guru: strVal_(m.id_guru),
        nama_guru: strVal_(getField_(guruObj, ['nama_lengkap', 'nama', 'nama_guru']) || '-'),
        jumlah_jp: Number(m.jumlah_jp) || 2,
        bobot_sumatif: bSum,
        bobot_sas: bSas,
        status_kirim: strVal_(m.status_kirim || 'BELUM'),
        tgl_kirim: strVal_(m.tgl_kirim)
      },
      lmTitles: lmTitles,
      students: students
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiSaveBobotDanLM(token, idMapel, jp, bobotSumatif, bobotSas, lmTitles) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var user = requireAuth_(token, false);
    var m = getMapelAuthorized_(user, idMapel);

    var nJp = Number(jp);
    var bSum = Number(bobotSumatif);
    var bSas = Number(bobotSas);
    if (isNaN(nJp) || nJp < 1 || nJp > 20) throw new Error('Jumlah JP harus antara 1 sampai 20.');
    if (isNaN(bSum) || isNaN(bSas) || bSum < 0 || bSas < 0 || (bSum + bSas !== 100)) {
      throw new Error('Total bobot Sumatif dan SAS wajib 100%.');
    }

    var titles = Array.isArray(lmTitles) ? lmTitles : [];
    var cleanTitles = [
      strVal_(titles[0]) || 'Lingkup Materi 1',
      strVal_(titles[1]) || 'Lingkup Materi 2',
      strVal_(titles[2]) || 'Lingkup Materi 3',
      strVal_(titles[3]) || 'Lingkup Materi 4'
    ];

    m.jumlah_jp = nJp;
    m.bobot_sumatif = bSum;
    m.bobot_sas = bSas;
    m.lm1_title = cleanTitles[0];
    m.lm2_title = cleanTitles[1];
    m.lm3_title = cleanTitles[2];
    m.lm4_title = cleanTitles[3];

    var shMapel = ensureSheet_('Mapel');
    writeRowByHeaders_(shMapel, m._row, m, ['id_mapel', 'id_kelas', 'id_guru']);

    // Hitung ulang seluruh nilai tersimpan untuk mapel ini
    var idm = strVal_(m.id_mapel);
    var shNilai = ensureSheet_('Nilai');
    var nilaiRows = readSheetObjects_('Nilai');
    var nowIso = new Date().toISOString();

    nilaiRows.forEach(function (n) {
      if (strVal_(n.id_mapel) !== idm) return;
      var calc = computeNilaiMetrics_(n.lm1, n.lm2, n.lm3, n.lm4, n.nilai_sas, bSum, bSas, cleanTitles);
      n.rata_sumatif = calc.rata_sumatif;
      n.nilai_akhir = calc.nilai_akhir;
      n.capaian_kompetensi = calc.capaian_kompetensi;
      n.updated_at = nowIso;
      writeRowByHeaders_(shNilai, n._row, n, ['id_nilai', 'id_mapel', 'nisn']);
    });

    return { success: true, message: 'Pengaturan bobot, JP, dan deskripsi Lingkup Materi berhasil disimpan.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveNilai(token, idMapel, mode, rows) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var user = requireAuth_(token, false);
    var m = getMapelAuthorized_(user, idMapel);
    var idm = strVal_(m.id_mapel);

    if (!Array.isArray(rows) || !rows.length) {
      throw new Error('Tidak ada data nilai siswa untuk disimpan.');
    }

    var saveMode = strVal_(mode).toUpperCase();
    if (saveMode !== 'SUMATIF' && saveMode !== 'SAS') {
      throw new Error('Mode penyimpanan nilai tidak valid.');
    }

    var bSum = m.bobot_sumatif !== '' ? Number(m.bobot_sumatif) : 60;
    var bSas = m.bobot_sas !== '' ? Number(m.bobot_sas) : 40;
    var lmTitles = [
      strVal_(m.lm1_title) || 'Lingkup Materi 1',
      strVal_(m.lm2_title) || 'Lingkup Materi 2',
      strVal_(m.lm3_title) || 'Lingkup Materi 3',
      strVal_(m.lm4_title) || 'Lingkup Materi 4'
    ];

    var shNilai = ensureSheet_('Nilai');
    var existingRows = readSheetObjects_('Nilai');
    var byNisn = {};
    existingRows.forEach(function (n) {
      if (strVal_(n.id_mapel) === idm) {
        byNisn[strVal_(n.nisn)] = n;
      }
    });

    var validateScore = function (val, label) {
      if (val === '' || val === null || val === undefined) return '';
      var num = Number(val);
      if (isNaN(num) || num < 0 || num > 100) {
        throw new Error(label + ' harus berupa angka 0–100.');
      }
      return Math.round(num * 100) / 100;
    };

    var nowIso = new Date().toISOString();
    var savedCount = 0;

    rows.forEach(function (r) {
      var nisn = strVal_(r.nisn);
      if (!nisn) return;

      var cur = byNisn[nisn];
      var lm1 = cur ? cur.lm1 : '';
      var lm2 = cur ? cur.lm2 : '';
      var lm3 = cur ? cur.lm3 : '';
      var lm4 = cur ? cur.lm4 : '';
      var nilaiSas = cur ? cur.nilai_sas : '';

      if (saveMode === 'SUMATIF') {
        lm1 = validateScore(r.lm1, 'Nilai LM 1 (' + nisn + ')');
        lm2 = validateScore(r.lm2, 'Nilai LM 2 (' + nisn + ')');
        lm3 = validateScore(r.lm3, 'Nilai LM 3 (' + nisn + ')');
        lm4 = validateScore(r.lm4, 'Nilai LM 4 (' + nisn + ')');
      } else {
        nilaiSas = validateScore(r.nilai_sas, 'Nilai SAS (' + nisn + ')');
      }

      var calc = computeNilaiMetrics_(lm1, lm2, lm3, lm4, nilaiSas, bSum, bSas, lmTitles);

      if (cur) {
        cur.lm1 = calc.lm1;
        cur.lm2 = calc.lm2;
        cur.lm3 = calc.lm3;
        cur.lm4 = calc.lm4;
        cur.rata_sumatif = calc.rata_sumatif;
        cur.nilai_sas = calc.nilai_sas;
        cur.nilai_akhir = calc.nilai_akhir;
        cur.capaian_kompetensi = calc.capaian_kompetensi;
        cur.updated_at = nowIso;
        writeRowByHeaders_(shNilai, cur._row, cur, ['id_nilai', 'id_mapel', 'nisn']);
      } else {
        var newRec = {
          id_nilai: generateId_('NIL'),
          id_mapel: idm,
          nisn: nisn,
          lm1: calc.lm1,
          lm2: calc.lm2,
          lm3: calc.lm3,
          lm4: calc.lm4,
          rata_sumatif: calc.rata_sumatif,
          nilai_sas: calc.nilai_sas,
          nilai_akhir: calc.nilai_akhir,
          capaian_kompetensi: calc.capaian_kompetensi,
          updated_at: nowIso
        };
        newRec._row = appendRowByHeaders_(shNilai, newRec, ['id_nilai', 'id_mapel', 'nisn']);
        byNisn[nisn] = newRec;
      }
      savedCount++;
    });

    if (strVal_(m.status_kirim) !== 'TERKIRIM') {
      m.status_kirim = 'DRAFT';
      writeRowByHeaders_(ensureSheet_('Mapel'), m._row, m, ['id_mapel', 'id_kelas', 'id_guru']);
    }

    return {
      success: true,
      message: 'Berhasil menyimpan nilai ' + saveMode + ' untuk ' + savedCount + ' siswa.'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiKirimNilai(token, idMapel) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    var m = getMapelAuthorized_(user, idMapel);
    var idm = strVal_(m.id_mapel);
    var idk = strVal_(m.id_kelas);

    var siswaKelas = readSheetObjects_('Siswa').filter(function (s) {
      return strVal_(s.id_kelas) === idk;
    });
    if (!siswaKelas.length) {
      throw new Error('Belum ada siswa terdaftar di kelas ini.');
    }

    var nilaiByNisn = {};
    readSheetObjects_('Nilai').forEach(function (n) {
      if (strVal_(n.id_mapel) === idm) {
        nilaiByNisn[strVal_(n.nisn)] = n;
      }
    });

    var belumLengkap = [];
    siswaKelas.forEach(function (s) {
      var n = nilaiByNisn[strVal_(s.nisn)];
      if (!n || n.nilai_akhir === '' || n.nilai_akhir === null || n.nilai_akhir === undefined) {
        belumLengkap.push(strVal_(s.nama_siswa));
      }
    });

    if (belumLengkap.length > 0) {
      var contoh = belumLengkap.slice(0, 3).join(', ');
      throw new Error(
        'Masih ada ' + belumLengkap.length + ' siswa yang belum memiliki Nilai Akhir lengkap (' +
        contoh + (belumLengkap.length > 3 ? ', dll.' : '') + '). Pastikan nilai Sumatif dan SAS sudah disimpan.'
      );
    }

    m.status_kirim = 'TERKIRIM';
    m.tgl_kirim = formatTanggalIndo_(new Date());
    writeRowByHeaders_(ensureSheet_('Mapel'), m._row, m, ['id_mapel', 'id_kelas', 'id_guru']);

    return {
      success: true,
      message: 'Hasil penilaian ' + strVal_(m.nama_mapel) + ' berhasil dikirim (' + siswaKelas.length + ' siswa).'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiBatalKirimNilai(token, idMapel) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    requireAuth_(token, true);
    var targetId = strVal_(idMapel);
    if (!targetId) throw new Error('ID mata pelajaran tidak valid.');

    var sh = ensureSheet_('Mapel');
    var mapels = readSheetObjects_('Mapel');
    var found = mapels.filter(function (m) { return strVal_(m.id_mapel) === targetId; })[0];
    if (!found) throw new Error('Data mata pelajaran tidak ditemukan.');

    found.status_kirim = 'DRAFT';
    found.tgl_kirim = '';
    writeRowByHeaders_(sh, found._row, found, ['id_mapel', 'id_kelas', 'id_guru']);

    return {
      success: true,
      message: 'Status kirim nilai "' + strVal_(found.nama_mapel) + '" berhasil dibatalkan (kembali ke DRAFT).'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/* ==================== API RAPORT 2 HALAMAN ==================== */

function buildRaportDataByKelas_(idKelas) {
  var targetKelasId = strVal_(idKelas);
  var sekolah = getSekolahObj_();
  var kelasObj = readSheetObjects_('Kelas').filter(function (k) {
    return strVal_(k.id_kelas) === targetKelasId;
  })[0];
  if (!kelasObj) throw new Error('Data kelas tidak ditemukan.');

  var mapelKelas = sortMapelsForRaport_(
    readSheetObjects_('Mapel').filter(function (m) {
      return strVal_(m.id_kelas) === targetKelasId;
    })
  );

  var nilaiIndex = {};
  readSheetObjects_('Nilai').forEach(function (n) {
    nilaiIndex[strVal_(n.id_mapel) + '__' + strVal_(n.nisn)] = n;
  });

  var hal2ByNisn = {};
  readSheetObjects_('RaportHal2').forEach(function (h) {
    hal2ByNisn[strVal_(h.nisn)] = h;
  });

  var siswaKelas = readSheetObjects_('Siswa')
    .filter(function (s) { return strVal_(s.id_kelas) === targetKelasId; })
    .sort(function (a, b) { return strVal_(a.nama_siswa).localeCompare(strVal_(b.nama_siswa)); });

  var students = siswaKelas.map(function (s) {
    var nisn = strVal_(s.nisn);
    var total = 0;
    var hasAnyScore = false;

    var scores = mapelKelas.map(function (m) {
      var n = nilaiIndex[strVal_(m.id_mapel) + '__' + nisn] || {};
      var bSum = m.bobot_sumatif !== '' ? Number(m.bobot_sumatif) : 60;
      var bSas = m.bobot_sas !== '' ? Number(m.bobot_sas) : 40;
      var lmTitles = [
        strVal_(m.lm1_title) || 'Lingkup Materi 1',
        strVal_(m.lm2_title) || 'Lingkup Materi 2',
        strVal_(m.lm3_title) || 'Lingkup Materi 3',
        strVal_(m.lm4_title) || 'Lingkup Materi 4'
      ];
      var calc = computeNilaiMetrics_(n.lm1, n.lm2, n.lm3, n.lm4, n.nilai_sas, bSum, bSas, lmTitles);
      var na = calc.nilai_akhir !== ''
        ? calc.nilai_akhir
        : (n.nilai_akhir !== undefined && n.nilai_akhir !== '' ? Number(n.nilai_akhir) : '');
      if (na !== '' && !isNaN(na)) {
        total += na;
        hasAnyScore = true;
      }
      return {
        id_mapel: strVal_(m.id_mapel),
        nama_mapel: strVal_(m.nama_mapel),
        kelompok: strVal_(m.kelompok),
        urutan: m.urutan !== '' ? Number(m.urutan) : '',
        nilai_akhir: na,
        predikat: getPredikatCapaian_(na),
        capaian_kompetensi: calc.capaian_kompetensi || strVal_(n.capaian_kompetensi)
      };
    });

    var h2 = hal2ByNisn[nisn] || {};
    var ekskul = safeJsonParse_(h2.ekskul_json, []);
    var prestasi = safeJsonParse_(h2.prestasi_json, []);
    var t2qPba = normalizeT2qPbaList_(h2.t2q_pba_json);

    return {
      nisn: nisn,
      nis: strVal_(s.nis),
      nama_siswa: strVal_(s.nama_siswa),
      jenis_kelamin: strVal_(s.jenis_kelamin || 'L'),
      ttl: strVal_(s.ttl),
      biodata: normalizeBiodataSiswa_(s.biodata_json),
      scores: scores,
      jumlah_nilai: hasAnyScore ? Math.round(total) : '',
      raport: {
        t2q_pba: t2qPba,
        kokurikuler: strVal_(h2.kokurikuler),
        ekskul: Array.isArray(ekskul) ? ekskul : [],
        prestasi: Array.isArray(prestasi) ? prestasi : [],
        sakit: Number(h2.sakit || 0) || 0,
        izin: Number(h2.izin || 0) || 0,
        alpa: Number(h2.alpa || 0) || 0,
        catatan_wali: strVal_(h2.catatan_wali)
      }
    };
  });

  return {
    success: true,
    sekolah: sekolah,
    kelas: {
      id_kelas: strVal_(kelasObj.id_kelas),
      nama_kelas: strVal_(kelasObj.nama_kelas),
      tingkat: strVal_(kelasObj.tingkat),
      fase: strVal_(kelasObj.fase),
      wali_kelas: strVal_(kelasObj.wali_kelas),
      nip_wali_kelas: strVal_(kelasObj.nip_wali_kelas)
    },
    students: students
  };
}

function apiGetRaportKelas(token, idMapel) {
  try {
    var user = requireAuth_(token, false);
    var m = getMapelAuthorized_(user, idMapel);
    return buildRaportDataByKelas_(strVal_(m.id_kelas));
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiGetRaportByKelas(token, idKelas) {
  try {
    var user = requireAuth_(token, false);
    var targetKelasId = strVal_(idKelas);
    if (user.role !== 'ADMIN') {
      requirePerwalianAccess_(user, targetKelasId);
    }
    return buildRaportDataByKelas_(targetKelasId);
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiSaveDataRaport(token, idMapel, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    var m = getMapelAuthorized_(user, idMapel);
    var p = payload || {};
    var nisn = strVal_(p.nisn);
    if (!nisn) throw new Error('NISN siswa tidak valid.');

    var sh = ensureSheet_('RaportHal2');
    var existing = readSheetObjects_('RaportHal2').filter(function (r) {
      return strVal_(r.nisn) === nisn;
    })[0];

    var t2qPbaJson = Array.isArray(p.t2q_pba)
      ? JSON.stringify(normalizeT2qPbaList_(p.t2q_pba))
      : (existing && existing.t2q_pba_json ? String(existing.t2q_pba_json) : JSON.stringify(normalizeT2qPbaList_([])));

    var recData = {
      nisn: nisn,
      id_kelas: strVal_(m.id_kelas),
      kokurikuler: strVal_(p.kokurikuler),
      ekskul_json: JSON.stringify(Array.isArray(p.ekskul) ? p.ekskul : []),
      prestasi_json: JSON.stringify(Array.isArray(p.prestasi) ? p.prestasi : []),
      t2q_pba_json: t2qPbaJson,
      sakit: Math.max(0, Number(p.sakit || 0) || 0),
      izin: Math.max(0, Number(p.izin || 0) || 0),
      alpa: Math.max(0, Number(p.alpa || 0) || 0),
      catatan_wali: strVal_(p.catatan_wali),
      updated_at: new Date().toISOString()
    };

    if (existing) {
      writeRowByHeaders_(sh, existing._row, recData, ['nisn', 'id_kelas']);
    } else {
      appendRowByHeaders_(sh, recData, ['nisn', 'id_kelas']);
    }

    return { success: true, message: 'Data Raport Halaman 2 berhasil disimpan.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/* ==================== API ADMINISTRASI & LEGER KELAS ==================== */

function apiGetAdminData(token) {
  try {
    requireAuth_(token, true);
    var ss = getDb_();
    var users = readSheetObjects_('Users').map(function (u) {
      var su = sanitizeUser_(u);
      su._row = u._row;
      return su;
    });
    var kelas = readSheetObjects_('Kelas');
    var siswa = readSheetObjects_('Siswa');
    var mapel = readSheetObjects_('Mapel');
    var sekolah = getSekolahObj_();

    return {
      success: true,
      spreadsheet_name: ss.getName(),
      spreadsheet_url: ss.getUrl(),
      users: users,
      kelas: kelas,
      siswa: siswa,
      mapel: mapel,
      sekolah: sekolah
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiSaveAdminItem(token, type, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    requireAuth_(token, true);
    var t = normStr_(type);
    var p = payload || {};

    if (t === 'user') {
      var idUser = strVal_(p.id_user);
      var username = strVal_(p.username);
      var password = String(p.password || '');
      var namaLengkap = strVal_(p.nama_lengkap);
      var nip = strVal_(p.nip);
      var role = strVal_(p.role || 'GURU').toUpperCase() === 'ADMIN' ? 'ADMIN' : 'GURU';

      if (!username || /\s/.test(username)) throw new Error('Username wajib diisi dan tanpa spasi.');
      if (!namaLengkap) throw new Error('Nama lengkap wajib diisi.');

      var shU = ensureSheet_('Users');
      var users = readSheetObjects_('Users');
      for (var i = 0; i < users.length; i++) {
        var uid = strVal_(getField_(users[i], ['id_user', 'user_id', 'id']));
        var uname = strVal_(getField_(users[i], ['username', 'user', 'nama_pengguna']));
        if (uid !== idUser && normStr_(uname) === normStr_(username)) {
          throw new Error('Username "' + username + '" sudah digunakan.');
        }
      }

      if (idUser) {
        var targetU = users.filter(function (u) {
          return strVal_(getField_(u, ['id_user', 'user_id', 'id'])) === idUser;
        })[0];
        if (!targetU) throw new Error('Akun pengguna tidak ditemukan.');

        targetU.id_user = idUser;
        targetU.username = username;
        targetU.nama_lengkap = namaLengkap;
        targetU.nip = nip;
        targetU.role = role;
        if (password) {
          if (password.length < 6) throw new Error('Password baru minimal 6 karakter.');
          var newSalt = Utilities.getUuid().slice(0, 12);
          targetU.salt = newSalt;
          targetU.password_hash = hashPassword_(password, newSalt);
        }
        writeRowByHeaders_(shU, targetU._row, targetU, ['id_user', 'username', 'nip']);
        return { success: true, message: 'Akun "' + username + '" berhasil diperbarui.' };
      } else {
        if (password.length < 6) throw new Error('Password minimal 6 karakter.');
        var newIdU = generateId_('USR');
        var salt = Utilities.getUuid().slice(0, 12);
        appendRowByHeaders_(shU, {
          id_user: newIdU,
          username: username,
          password_hash: hashPassword_(password, salt),
          salt: salt,
          nama_lengkap: namaLengkap,
          nip: nip,
          role: role,
          created_at: new Date().toISOString()
        }, ['id_user', 'username', 'nip']);
        return { success: true, message: 'Akun "' + username + '" berhasil ditambahkan.' };
      }
    }

    if (t === 'kelas') {
      var idKelas = strVal_(p.id_kelas);
      var namaKelas = strVal_(p.nama_kelas);
      var tingkat = strVal_(p.tingkat);
      var fase = strVal_(p.fase);
      var waliKelas = strVal_(p.wali_kelas);
      var nipWali = strVal_(p.nip_wali_kelas);

      if (!namaKelas || !tingkat) throw new Error('Nama kelas dan tingkat wajib diisi.');

      var shK = ensureSheet_('Kelas');
      var kelasRows = readSheetObjects_('Kelas');
      for (var k = 0; k < kelasRows.length; k++) {
        if (strVal_(kelasRows[k].id_kelas) !== idKelas && normStr_(kelasRows[k].nama_kelas) === normStr_(namaKelas)) {
          throw new Error('Kelas "' + namaKelas + '" sudah terdaftar.');
        }
      }

      if (idKelas) {
        var targetK = kelasRows.filter(function (x) { return strVal_(x.id_kelas) === idKelas; })[0];
        if (!targetK) throw new Error('Data kelas tidak ditemukan.');
        targetK.nama_kelas = namaKelas;
        targetK.tingkat = tingkat;
        targetK.fase = fase;
        targetK.wali_kelas = waliKelas;
        targetK.nip_wali_kelas = nipWali;
        writeRowByHeaders_(shK, targetK._row, targetK, ['id_kelas', 'nama_kelas', 'tingkat', 'nip_wali_kelas']);
        return { success: true, message: 'Data kelas "' + namaKelas + '" berhasil diperbarui.' };
      } else {
        var newIdK = generateId_('KLS');
        appendRowByHeaders_(shK, {
          id_kelas: newIdK,
          nama_kelas: namaKelas,
          tingkat: tingkat,
          fase: fase,
          wali_kelas: waliKelas,
          nip_wali_kelas: nipWali
        }, ['id_kelas', 'nama_kelas', 'tingkat', 'nip_wali_kelas']);
        return { success: true, message: 'Kelas "' + namaKelas + '" berhasil ditambahkan.' };
      }
    }

    if (t === 'siswa') {
      var origNisn = strVal_(p.original_nisn);
      var nisn = strVal_(p.nisn);
      var nis = strVal_(p.nis);
      var namaSiswa = strVal_(p.nama_siswa);
      var idKls = strVal_(p.id_kelas);
      var jk = strVal_(p.jenis_kelamin || 'L').toUpperCase() === 'P' ? 'P' : 'L';

      if (!nisn || !namaSiswa || !idKls) throw new Error('NISN, nama siswa, dan kelas wajib diisi.');

      var shS = ensureSheet_('Siswa');
      var siswaRows = readSheetObjects_('Siswa');
      for (var s = 0; s < siswaRows.length; s++) {
        var curNisn = strVal_(siswaRows[s].nisn);
        if (curNisn !== origNisn && curNisn === nisn) {
          throw new Error('NISN "' + nisn + '" sudah terdaftar.');
        }
      }

      if (origNisn) {
        var targetS = siswaRows.filter(function (x) { return strVal_(x.nisn) === origNisn; })[0];
        if (!targetS) throw new Error('Data siswa yang akan diedit tidak ditemukan.');
        targetS.nisn = nisn;
        targetS.nis = nis;
        targetS.nama_siswa = namaSiswa;
        targetS.id_kelas = idKls;
        targetS.jenis_kelamin = jk;
        if (!strVal_(targetS.password_siswa)) {
          targetS.password_siswa = generateStudentPassCode_(nisn);
        }
        writeRowByHeaders_(shS, targetS._row, targetS, ['nisn', 'nis', 'id_kelas', 'password_siswa', 'ttl']);
        return { success: true, message: 'Data siswa "' + namaSiswa + '" berhasil diperbarui.' };
      } else {
        appendRowByHeaders_(shS, {
          nisn: nisn,
          nis: nis,
          nama_siswa: namaSiswa,
          id_kelas: idKls,
          jenis_kelamin: jk,
          password_siswa: generateStudentPassCode_(nisn),
          ttl: ''
        }, ['nisn', 'nis', 'id_kelas', 'password_siswa', 'ttl']);
        return { success: true, message: 'Siswa "' + namaSiswa + '" berhasil ditambahkan.' };
      }
    }

    if (t === 'mapel') {
      var idMapel = strVal_(p.id_mapel);
      var namaMapel = strVal_(p.nama_mapel);
      var kelompok = strVal_(p.kelompok);
      var idKlsM = strVal_(p.id_kelas);
      var idGuruM = strVal_(p.id_guru);
      var jumlahJp = Number(p.jumlah_jp) || 2;
      var urutan = p.urutan !== '' && p.urutan !== null && p.urutan !== undefined ? Number(p.urutan) : '';

      if (!namaMapel || !idKlsM || !idGuruM) {
        throw new Error('Nama mata pelajaran, kelas, dan guru pengampu wajib diisi.');
      }

      var shM = ensureSheet_('Mapel');
      var mapelRows = readSheetObjects_('Mapel');
      for (var m = 0; m < mapelRows.length; m++) {
        if (strVal_(mapelRows[m].id_mapel) !== idMapel &&
            normStr_(mapelRows[m].nama_mapel) === normStr_(namaMapel) &&
            strVal_(mapelRows[m].id_kelas) === idKlsM) {
          throw new Error('Mata pelajaran "' + namaMapel + '" sudah terdaftar di kelas ini.');
        }
      }

      if (idMapel) {
        var targetM = mapelRows.filter(function (x) { return strVal_(x.id_mapel) === idMapel; })[0];
        if (!targetM) throw new Error('Data mata pelajaran tidak ditemukan.');
        targetM.nama_mapel = namaMapel;
        targetM.kelompok = kelompok;
        targetM.id_kelas = idKlsM;
        targetM.id_guru = idGuruM;
        targetM.jumlah_jp = jumlahJp;
        targetM.urutan = urutan;
        writeRowByHeaders_(shM, targetM._row, targetM, ['id_mapel', 'id_kelas', 'id_guru']);
        return { success: true, message: 'Mata pelajaran "' + namaMapel + '" berhasil diperbarui.' };
      } else {
        var newIdM = generateId_('MPL');
        appendRowByHeaders_(shM, {
          id_mapel: newIdM,
          nama_mapel: namaMapel,
          kelompok: kelompok,
          id_kelas: idKlsM,
          id_guru: idGuruM,
          jumlah_jp: jumlahJp,
          bobot_sumatif: 60,
          bobot_sas: 40,
          lm1_title: 'Lingkup Materi 1',
          lm2_title: 'Lingkup Materi 2',
          lm3_title: 'Lingkup Materi 3',
          lm4_title: 'Lingkup Materi 4',
          status_kirim: 'BELUM',
          tgl_kirim: '',
          urutan: urutan
        }, ['id_mapel', 'id_kelas', 'id_guru']);
        return { success: true, message: 'Mata pelajaran "' + namaMapel + '" berhasil ditambahkan.' };
      }
    }

    throw new Error('Tipe data administrasi tidak dikenali: ' + type);
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteAdminItem(token, type, id) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var adminUser = requireAuth_(token, true);
    var t = normStr_(type);
    var targetId = strVal_(id);
    if (!targetId) throw new Error('ID data tidak valid.');

    var config = {
      user: { sheet: 'Users', keys: ['id_user', 'user_id', 'id'], label: 'Akun pengguna' },
      kelas: { sheet: 'Kelas', keys: ['id_kelas'], label: 'Data kelas' },
      siswa: { sheet: 'Siswa', keys: ['nisn'], label: 'Data siswa' },
      mapel: { sheet: 'Mapel', keys: ['id_mapel'], label: 'Mata pelajaran' }
    }[t];

    if (!config) throw new Error('Tipe data tidak dikenali: ' + type);
    if (t === 'user' && targetId === adminUser.id_user) {
      throw new Error('Anda tidak dapat menghapus akun Administrator yang sedang aktif digunakan.');
    }

    var sh = ensureSheet_(config.sheet);
    var rows = readSheetObjects_(config.sheet);
    var deleted = false;
    for (var i = rows.length - 1; i >= 0; i--) {
      if (strVal_(getField_(rows[i], config.keys)) === targetId) {
        sh.deleteRow(rows[i]._row);
        deleted = true;
        break;
      }
    }
    if (!deleted) throw new Error(config.label + ' tidak ditemukan.');

    return { success: true, message: config.label + ' berhasil dihapus.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveSekolah(token, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    requireAuth_(token, true);
    var p = payload || {};
    saveSekolahObj_({
      instansi: strVal_(p.instansi),
      label_satuan: strVal_(p.label_satuan || 'Madrasah'),
      jenjang: strVal_(p.jenjang),
      logo_sampul_mode: strVal_(p.logo_sampul_mode || 'KEMENAG'),
      nama_sekolah: strVal_(p.nama_sekolah),
      nsm: strVal_(p.nsm),
      npsn: strVal_(p.npsn),
      alamat: strVal_(p.alamat),
      kode_pos: strVal_(p.kode_pos),
      kelurahan: strVal_(p.kelurahan),
      kecamatan: strVal_(p.kecamatan),
      kab_kota: strVal_(p.kab_kota),
      provinsi: strVal_(p.provinsi),
      website: strVal_(p.website),
      email: strVal_(p.email),
      kecamatan_provinsi: strVal_(p.kecamatan_provinsi),
      tahun_ajaran: strVal_(p.tahun_ajaran),
      semester: strVal_(p.semester),
      kota: strVal_(p.kota),
      tanggal_raport: strVal_(p.tanggal_raport),
      kepala_sekolah: strVal_(p.kepala_sekolah),
      nip_kepala_sekolah: strVal_(p.nip_kepala_sekolah),
      logo_sekolah: p.logo_sekolah || ''
    });
    return { success: true, message: 'Identitas sekolah berhasil disimpan.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiBulkImportSiswa(token, rows, options) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    requireAuth_(token, true);
    if (!Array.isArray(rows) || !rows.length) {
      throw new Error('Tidak ada baris data siswa untuk diimpor.');
    }

    var dupMode = strVal_(options && options.duplicateMode).toUpperCase() || 'REPLACE';
    var sh = ensureSheet_('Siswa');
    var existing = readSheetObjects_('Siswa');
    var byNisn = {};
    var byNameClass = {};
    existing.forEach(function (s) {
      byNisn[strVal_(s.nisn)] = s;
      byNameClass[normStr_(s.nama_siswa) + '__' + strVal_(s.id_kelas)] = s;
    });

    var inserted = 0;
    var updated = 0;
    var skipped = 0;

    rows.forEach(function (r) {
      var nisn = strVal_(r.nisn);
      var nama = strVal_(r.nama_siswa);
      var idKelas = strVal_(r.id_kelas);
      if (!nisn || !nama || !idKelas) return;

      var nis = strVal_(r.nis);
      var jk = strVal_(r.jenis_kelamin || 'L').toUpperCase() === 'P' ? 'P' : 'L';
      var ncKey = normStr_(nama) + '__' + idKelas;
      var dup = byNisn[nisn] || byNameClass[ncKey];

      if (dup) {
        if (dupMode === 'SKIP') {
          skipped++;
          return;
        }
        dup.nisn = nisn;
        dup.nis = nis;
        dup.nama_siswa = nama;
        dup.id_kelas = idKelas;
        dup.jenis_kelamin = jk;
        if (!strVal_(dup.password_siswa)) {
          dup.password_siswa = generateStudentPassCode_(nisn);
        }
        writeRowByHeaders_(sh, dup._row, dup, ['nisn', 'nis', 'id_kelas', 'password_siswa', 'ttl']);
        byNisn[nisn] = dup;
        byNameClass[ncKey] = dup;
        updated++;
      } else {
        var rec = {
          nisn: nisn,
          nis: nis,
          nama_siswa: nama,
          id_kelas: idKelas,
          jenis_kelamin: jk,
          password_siswa: generateStudentPassCode_(nisn),
          ttl: ''
        };
        rec._row = appendRowByHeaders_(sh, rec, ['nisn', 'nis', 'id_kelas', 'password_siswa', 'ttl']);
        byNisn[nisn] = rec;
        byNameClass[ncKey] = rec;
        inserted++;
      }
    });

    return {
      success: true,
      message: 'Import siswa selesai: ' + inserted + ' baru, ' + updated + ' diperbarui' + (skipped ? ', ' + skipped + ' dilewati' : '') + '.'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiScanDuplicates(token, scope) {
  try {
    requireAuth_(token, true);
    var sc = strVal_(scope || 'ALL').toUpperCase();
    var duplicates = [];

    if (sc === 'ALL' || sc === 'USERS') {
      var seenU = {};
      readSheetObjects_('Users').forEach(function (u) {
        var uname = strVal_(getField_(u, ['username', 'user', 'nama_pengguna']));
        var key = normStr_(uname);
        if (!key) return;
        if (seenU[key]) {
          duplicates.push({
            kategori: 'Akun Pengguna',
            sheet: 'Users',
            type: 'user',
            id: strVal_(getField_(u, ['id_user', 'user_id', 'id'])),
            row: u._row,
            label: uname + ' (' + strVal_(getField_(u, ['nama_lengkap', 'nama'])) + ')',
            alasan: 'Username ganda'
          });
        } else {
          seenU[key] = true;
        }
      });
    }

    if (sc === 'ALL' || sc === 'KELAS') {
      var seenK = {};
      readSheetObjects_('Kelas').forEach(function (k) {
        var key = normStr_(k.nama_kelas);
        if (!key) return;
        if (seenK[key]) {
          duplicates.push({
            kategori: 'Kelas',
            sheet: 'Kelas',
            type: 'kelas',
            id: strVal_(k.id_kelas),
            row: k._row,
            label: strVal_(k.nama_kelas),
            alasan: 'Nama kelas ganda'
          });
        } else {
          seenK[key] = true;
        }
      });
    }

    if (sc === 'ALL' || sc === 'SISWA') {
      var seenNisn = {};
      var seenNc = {};
      readSheetObjects_('Siswa').forEach(function (s) {
        var nisn = strVal_(s.nisn);
        var ncKey = normStr_(s.nama_siswa) + '__' + strVal_(s.id_kelas);
        if ((nisn && seenNisn[nisn]) || seenNc[ncKey]) {
          duplicates.push({
            kategori: 'Siswa',
            sheet: 'Siswa',
            type: 'siswa',
            id: nisn,
            row: s._row,
            label: strVal_(s.nama_siswa) + ' (NISN: ' + nisn + ')',
            alasan: seenNisn[nisn] ? 'NISN ganda' : 'Nama siswa & kelas ganda'
          });
        } else {
          if (nisn) seenNisn[nisn] = true;
          seenNc[ncKey] = true;
        }
      });
    }

    if (sc === 'ALL' || sc === 'MAPEL') {
      var seenM = {};
      readSheetObjects_('Mapel').forEach(function (m) {
        var key = normStr_(m.nama_mapel) + '__' + strVal_(m.id_kelas);
        if (seenM[key]) {
          duplicates.push({
            kategori: 'Mata Pelajaran',
            sheet: 'Mapel',
            type: 'mapel',
            id: strVal_(m.id_mapel),
            row: m._row,
            label: strVal_(m.nama_mapel) + ' (' + strVal_(m.id_kelas) + ')',
            alasan: 'Mapel ganda di kelas yang sama'
          });
        } else {
          seenM[key] = true;
        }
      });
    }

    return { success: true, duplicates: duplicates };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiDeleteDuplicates(token, items) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    requireAuth_(token, true);
    if (!Array.isArray(items) || !items.length) {
      throw new Error('Tidak ada baris data ganda yang dipilih.');
    }

    var grouped = {};
    items.forEach(function (it) {
      var shName = strVal_(it.sheet);
      var rowNum = Number(it.row);
      if (!shName || isNaN(rowNum) || rowNum < 2 || !SHEETS_SCHEMA[shName]) return;
      if (!grouped[shName]) grouped[shName] = [];
      if (grouped[shName].indexOf(rowNum) === -1) grouped[shName].push(rowNum);
    });

    var deletedCount = 0;
    Object.keys(grouped).forEach(function (shName) {
      var sh = ensureSheet_(shName);
      var rowsDesc = grouped[shName].sort(function (a, b) { return b - a; });
      rowsDesc.forEach(function (r) {
        if (r >= 2 && r <= sh.getLastRow()) {
          sh.deleteRow(r);
          deletedCount++;
        }
      });
    });

    return { success: true, message: deletedCount + ' baris data ganda berhasil dihapus.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiGetLegerKelasAdmin(token, idKelas) {
  try {
    requireAuth_(token, true);
    var targetKelasId = strVal_(idKelas);
    if (!targetKelasId) throw new Error('Pilih kelas terlebih dahulu.');

    var sekolah = getSekolahObj_();
    var kelasObj = readSheetObjects_('Kelas').filter(function (k) {
      return strVal_(k.id_kelas) === targetKelasId;
    })[0];
    if (!kelasObj) throw new Error('Data kelas tidak ditemukan. Muat ulang daftar kelas dan coba kembali.');

    var guruMap = {};
    readSheetObjects_('Users').forEach(function (u) {
      var su = sanitizeUser_(u);
      if (su.id_user) guruMap[su.id_user] = su.nama_lengkap;
    });

    var mapelKelas = sortMapelsForRaport_(
      readSheetObjects_('Mapel').filter(function (m) {
        return strVal_(m.id_kelas) === targetKelasId && strVal_(m.id_mapel) !== '';
      })
    );

    var siswaKelas = readSheetObjects_('Siswa')
      .filter(function (s) {
        return strVal_(s.id_kelas) === targetKelasId && strVal_(s.nisn) !== '';
      })
      .sort(function (a, b) {
        return strVal_(a.nama_siswa).localeCompare(strVal_(b.nama_siswa), 'id');
      });

    var nilaiIndex = {};
    readSheetObjects_('Nilai').forEach(function (n) {
      var idm = strVal_(n.id_mapel);
      var nisn = strVal_(n.nisn);
      if (idm && nisn) nilaiIndex[idm + '__' + nisn] = n;
    });

    // RaportHal2 diindeks berdasarkan NISN dan kelas agar tidak tertukar
    // jika data siswa lama memiliki NISN yang sama pada kelas berbeda.
    var hal2ByStudent = {};
    readSheetObjects_('RaportHal2').forEach(function (h) {
      var nisn = strVal_(h.nisn);
      var idk = strVal_(h.id_kelas);
      if (nisn) hal2ByStudent[idk + '__' + nisn] = h;
    });

    var mapelStats = {};
    mapelKelas.forEach(function (m) {
      mapelStats[strVal_(m.id_mapel)] = { sum: 0, count: 0 };
    });

    var students = siswaKelas.map(function (s) {
      var nisn = strVal_(s.nisn);
      var nilaiMap = {};
      var total = 0;
      var count = 0;

      mapelKelas.forEach(function (m) {
        var idm = strVal_(m.id_mapel);
        var n = nilaiIndex[idm + '__' + nisn] || {};
        var bSum = strVal_(m.bobot_sumatif) !== '' ? Number(m.bobot_sumatif) : 60;
        var bSas = strVal_(m.bobot_sas) !== '' ? Number(m.bobot_sas) : 40;
        var lmTitles = [
          strVal_(m.lm1_title) || 'Lingkup Materi 1',
          strVal_(m.lm2_title) || 'Lingkup Materi 2',
          strVal_(m.lm3_title) || 'Lingkup Materi 3',
          strVal_(m.lm4_title) || 'Lingkup Materi 4'
        ];
        var calc = computeNilaiMetrics_(n.lm1, n.lm2, n.lm3, n.lm4, n.nilai_sas, bSum, bSas, lmTitles);
        var storedFinal = parseScoreOrEmpty_(n.nilai_akhir);
        var finalScore = calc.nilai_akhir !== '' ? calc.nilai_akhir : storedFinal;
        nilaiMap[idm] = finalScore;

        if (finalScore !== '' && isFinite(Number(finalScore))) {
          var numericScore = Number(finalScore);
          total += numericScore;
          count++;
          mapelStats[idm].sum += numericScore;
          mapelStats[idm].count++;
        }
      });

      var h2 = hal2ByStudent[targetKelasId + '__' + nisn] || {};
      var jumlah = count ? Math.round(total * 100) / 100 : '';
      var rata = count ? Math.round((total / count) * 100) / 100 : '';
      return {
        nisn: nisn,
        nis: strVal_(s.nis),
        nama_siswa: strVal_(s.nama_siswa),
        jenis_kelamin: strVal_(s.jenis_kelamin || 'L'),
        nilai_map: nilaiMap,
        jumlah_nilai: jumlah,
        mapel_terisi: count,
        rata_rata: rata,
        ranking: '',
        sakit: Number(h2.sakit || 0) || 0,
        izin: Number(h2.izin || 0) || 0,
        alpa: Number(h2.alpa || 0) || 0
      };
    });

    // Peringkat dihitung dari rata-rata akhir per mata pelajaran yang sudah memiliki
    // nilai akhir. Ini menghindari bias siswa yang jumlah mapel terisinya berbeda.
    var ranked = students.filter(function (s) {
      return s.rata_rata !== '' && isFinite(Number(s.rata_rata));
    }).slice();
    ranked.sort(function (a, b) {
      var diff = Number(b.rata_rata) - Number(a.rata_rata);
      if (diff !== 0) return diff;
      return strVal_(a.nama_siswa).localeCompare(strVal_(b.nama_siswa), 'id');
    });
    var previousAverage = null;
    var previousRank = 0;
    ranked.forEach(function (student, index) {
      var currentAverage = Math.round(Number(student.rata_rata) * 100) / 100;
      if (previousAverage !== null && currentAverage === previousAverage) {
        student.ranking = previousRank;
      } else {
        student.ranking = index + 1;
        previousRank = index + 1;
        previousAverage = currentAverage;
      }
    });

    var mapelsOut = mapelKelas.map(function (m) {
      var idm = strVal_(m.id_mapel);
      var st = mapelStats[idm] || { sum: 0, count: 0 };
      var status = strVal_(m.status_kirim || 'BELUM').toUpperCase();
      return {
        id_mapel: idm,
        nama_mapel: strVal_(m.nama_mapel),
        kelompok: strVal_(m.kelompok),
        id_guru: strVal_(m.id_guru),
        nama_guru: guruMap[strVal_(m.id_guru)] || '-',
        jumlah_jp: Number(m.jumlah_jp) || 2,
        status_kirim: status,
        tgl_kirim: strVal_(m.tgl_kirim),
        jumlah_nilai_terisi: st.count,
        jumlah_nilai_terkirim: status === 'TERKIRIM' ? st.count : 0,
        rata_kelas: st.count > 0 ? Math.round((st.sum / st.count) * 100) / 100 : ''
      };
    });

    return {
      success: true,
      sekolah: sekolah || {},
      kelas: {
        id_kelas: strVal_(kelasObj.id_kelas),
        nama_kelas: strVal_(kelasObj.nama_kelas),
        tingkat: strVal_(kelasObj.tingkat),
        fase: strVal_(kelasObj.fase),
        wali_kelas: strVal_(kelasObj.wali_kelas),
        nip_wali_kelas: strVal_(kelasObj.nip_wali_kelas)
      },
      mapels: mapelsOut,
      students: students,
      summary: {
        jumlah_mapel: mapelKelas.length,
        jumlah_siswa: students.length,
        jumlah_siswa_bernilai: ranked.length,
        jumlah_mapel_terkirim: mapelsOut.filter(function (m) { return m.status_kirim === 'TERKIRIM'; }).length
      }
    };
  } catch (err) {
    return { success: false, message: err && err.message ? err.message : String(err) };
  }
}

/* ==================== API PERWALIAN & KOKURIKULER ==================== */

function apiGetPerwalianData(token, idKelas) {
  try {
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var targetKelasId = access.kelas.id_kelas;

    var hal2ByNisn = {};
    readSheetObjects_('RaportHal2').forEach(function (h) {
      hal2ByNisn[strVal_(h.nisn)] = h;
    });

    var students = readSheetObjects_('Siswa')
      .filter(function (s) { return strVal_(s.id_kelas) === targetKelasId; })
      .sort(function (a, b) { return strVal_(a.nama_siswa).localeCompare(strVal_(b.nama_siswa)); })
      .map(function (s) {
        var nisn = strVal_(s.nisn);
        var h2 = hal2ByNisn[nisn] || {};
        var prestasi = safeJsonParse_(h2.prestasi_json, []);
        var t2qPba = normalizeT2qPbaList_(h2.t2q_pba_json);
        return {
          nisn: nisn,
          nis: strVal_(s.nis),
          nama_siswa: strVal_(s.nama_siswa),
          jenis_kelamin: strVal_(s.jenis_kelamin || 'L'),
          password_siswa: strVal_(s.password_siswa) || generateStudentPassCode_(nisn),
          ttl: strVal_(s.ttl),
          biodata: normalizeBiodataSiswa_(s.biodata_json),
          sakit: Number(h2.sakit || 0) || 0,
          izin: Number(h2.izin || 0) || 0,
          alpa: Number(h2.alpa || 0) || 0,
          catatan_wali: strVal_(h2.catatan_wali),
          prestasi: Array.isArray(prestasi) ? prestasi : [],
          t2q_pba: t2qPba
        };
      });

    var kokurikuler = readSheetObjects_('Kokurikuler')
      .filter(function (k) { return strVal_(k.id_kelas) === targetKelasId; })
      .map(function (k) {
        var nMap = safeJsonParse_(k.nilai_json, {});
        return {
          id_kokurikuler: strVal_(k.id_kokurikuler),
          id_kelas: strVal_(k.id_kelas),
          dpl_panca_cinta: strVal_(k.dpl_panca_cinta),
          deskripsi: strVal_(k.deskripsi),
          koordinator: strVal_(k.koordinator),
          nilai_map: nMap && typeof nMap === 'object' && !Array.isArray(nMap) ? nMap : {},
          status_kirim: strVal_(k.status_kirim || 'DRAFT'),
          tgl_kirim: strVal_(k.tgl_kirim)
        };
      });

    return {
      success: true,
      kelas: access.kelas,
      perwalian_kelas: access.allClasses,
      kokurikuler: kokurikuler,
      students: students
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Tambah atau edit item Penilaian Kokurikuler (DPL/Panca Cinta & Deskripsi Penilaian).
 */
function apiSaveKokurikuler(token, idKelas, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var p = payload || {};

    var dpl = strVal_(p.dpl_panca_cinta);
    var deskripsi = strVal_(p.deskripsi);
    var idKoku = strVal_(p.id_kokurikuler);

    if (!dpl) throw new Error('Pilihan DPL/Panca Cinta wajib dipilih.');
    if (!deskripsi) throw new Error('Deskripsi Penilaian wajib diisi.');

    var sh = ensureSheet_('Kokurikuler');
    var rows = readSheetObjects_('Kokurikuler');
    var nowIso = new Date().toISOString();

    if (idKoku) {
      var existing = rows.filter(function (r) {
        return strVal_(r.id_kokurikuler) === idKoku && strVal_(r.id_kelas) === access.kelas.id_kelas;
      })[0];
      if (!existing) throw new Error('Data penilaian kokurikuler tidak ditemukan.');
      existing.dpl_panca_cinta = dpl;
      existing.deskripsi = deskripsi;
      existing.koordinator = strVal_(existing.koordinator) || user.nama_lengkap;
      existing.updated_at = nowIso;
      writeRowByHeaders_(sh, existing._row, existing, ['id_kokurikuler', 'id_kelas']);
      return { success: true, message: 'Penilaian Kokurikuler berhasil diperbarui.' };
    } else {
      var newId = generateId_('KOK');
      appendRowByHeaders_(sh, {
        id_kokurikuler: newId,
        id_kelas: access.kelas.id_kelas,
        dpl_panca_cinta: dpl,
        deskripsi: deskripsi,
        koordinator: user.nama_lengkap,
        nilai_json: '{}',
        status_kirim: 'DRAFT',
        tgl_kirim: '',
        updated_at: nowIso
      }, ['id_kokurikuler', 'id_kelas']);
      return { success: true, message: 'Penilaian Kokurikuler berhasil ditambahkan.', id: newId };
    }
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus item Penilaian Kokurikuler.
 */
function apiDeleteKokurikuler(token, idKelas, idKokurikuler) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var targetId = strVal_(idKokurikuler);
    if (!targetId) throw new Error('ID penilaian kokurikuler tidak valid.');

    var sh = ensureSheet_('Kokurikuler');
    var rows = readSheetObjects_('Kokurikuler');
    var deleted = false;
    for (var i = rows.length - 1; i >= 0; i--) {
      if (strVal_(rows[i].id_kokurikuler) === targetId && strVal_(rows[i].id_kelas) === access.kelas.id_kelas) {
        sh.deleteRow(rows[i]._row);
        deleted = true;
        break;
      }
    }
    if (!deleted) throw new Error('Data kokurikuler tidak ditemukan.');
    return { success: true, message: 'Data penilaian kokurikuler berhasil dihapus.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menyimpan nilai capaian kokurikuler per siswa untuk satu item DPL/Panca Cinta.
 */
function apiSaveKokurikulerNilai(token, idKelas, idKokurikuler, nilaiMap) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var targetId = strVal_(idKokurikuler);

    var sh = ensureSheet_('Kokurikuler');
    var rows = readSheetObjects_('Kokurikuler');
    var target = rows.filter(function (r) {
      return strVal_(r.id_kokurikuler) === targetId && strVal_(r.id_kelas) === access.kelas.id_kelas;
    })[0];

    if (!target) throw new Error('Item penilaian kokurikuler tidak ditemukan.');

    target.nilai_json = JSON.stringify(nilaiMap && typeof nilaiMap === 'object' && !Array.isArray(nilaiMap) ? nilaiMap : {});
    if (strVal_(target.status_kirim) !== 'TERKIRIM') {
      target.status_kirim = 'DRAFT';
    }
    target.updated_at = new Date().toISOString();
    writeRowByHeaders_(sh, target._row, target, ['id_kokurikuler', 'id_kelas']);

    return { success: true, message: 'Nilai kokurikuler siswa berhasil disimpan.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Mengirim seluruh Penilaian Kokurikuler kelas dan menyinkronkan narasinya ke RaportHal2.
 */
function apiKirimKokurikuler(token, idKelas) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var targetKelasId = access.kelas.id_kelas;

    var shKoku = ensureSheet_('Kokurikuler');
    var kokuRows = readSheetObjects_('Kokurikuler').filter(function (r) {
      return strVal_(r.id_kelas) === targetKelasId;
    });

    if (!kokuRows.length) {
      throw new Error('Belum ada data Penilaian Kokurikuler untuk dikirim. Tambahkan penilaian terlebih dahulu.');
    }

    var tglIndo = formatTanggalIndo_(new Date());
    var nowIso = new Date().toISOString();

    kokuRows.forEach(function (r) {
      r.status_kirim = 'TERKIRIM';
      r.tgl_kirim = tglIndo;
      r.updated_at = nowIso;
      writeRowByHeaders_(shKoku, r._row, r, ['id_kokurikuler', 'id_kelas']);
    });

    var siswaKelas = readSheetObjects_('Siswa').filter(function (s) {
      return strVal_(s.id_kelas) === targetKelasId;
    });
    var shHal2 = ensureSheet_('RaportHal2');
    var hal2Rows = readSheetObjects_('RaportHal2');
    var hal2ByNisn = {};
    hal2Rows.forEach(function (h) { hal2ByNisn[strVal_(h.nisn)] = h; });

    siswaKelas.forEach(function (s) {
      var nisn = strVal_(s.nisn);
      var sentences = [];
      kokuRows.forEach(function (kr) {
        var nMap = safeJsonParse_(kr.nilai_json, {});
        var entry = nMap && nMap[nisn] ? nMap[nisn] : null;
        var predikat = entry && entry.predikat ? strVal_(entry.predikat) : '';
        var note = entry && entry.catatan ? strVal_(entry.catatan) : '';
        if (predikat) {
          sentences.push('Pada dimensi ' + strVal_(kr.dpl_panca_cinta) + ', peserta didik menunjukkan capaian ' + predikat + ' dalam ' + strVal_(kr.deskripsi) + (note ? ' (' + note + ')' : '') + '.');
        } else {
          sentences.push(strVal_(kr.dpl_panca_cinta) + ': ' + strVal_(kr.deskripsi) + '.');
        }
      });

      var summaryText = sentences.join(' ');
      if (!summaryText) return;

      var existing = hal2ByNisn[nisn];
      if (existing) {
        existing.kokurikuler = summaryText;
        existing.updated_at = nowIso;
        writeRowByHeaders_(shHal2, existing._row, existing, ['nisn', 'id_kelas']);
      } else {
        appendRowByHeaders_(shHal2, {
          nisn: nisn,
          id_kelas: targetKelasId,
          kokurikuler: summaryText,
          ekskul_json: '[]',
          prestasi_json: '[]',
          sakit: 0,
          izin: 0,
          alpa: 0,
          catatan_wali: '',
          updated_at: nowIso
        }, ['nisn', 'id_kelas']);
      }
    });

    return {
      success: true,
      message: 'Penilaian Kokurikuler kelas ' + access.kelas.nama_kelas + ' berhasil dikirim dan disinkronkan ke Raport.'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Edit Data Siswa oleh Wali Kelas (termasuk Password Siswa & TTL).
 */
function apiSavePerwalianSiswa(token, idKelas, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var p = payload || {};

    var nisn = strVal_(p.nisn);
    var nama = strVal_(p.nama_siswa);
    if (!nisn || !nama) throw new Error('NISN dan Nama Siswa wajib diisi.');

    var sh = ensureSheet_('Siswa');
    var rows = readSheetObjects_('Siswa');
    var target = rows.filter(function (s) {
      return strVal_(s.nisn) === nisn && strVal_(s.id_kelas) === access.kelas.id_kelas;
    })[0];

    if (!target) throw new Error('Data siswa tidak ditemukan di kelas perwalian ini.');

    target.nis = strVal_(p.nis !== undefined ? p.nis : target.nis);
    target.nama_siswa = nama;
    target.jenis_kelamin = strVal_(p.jenis_kelamin || target.jenis_kelamin || 'L').toUpperCase() === 'P' ? 'P' : 'L';
    target.password_siswa = strVal_(p.password_siswa !== undefined ? p.password_siswa : target.password_siswa) || generateStudentPassCode_(nisn);
    target.ttl = strVal_(p.ttl !== undefined ? p.ttl : target.ttl);
    if (p.biodata && typeof p.biodata === 'object') {
      target.biodata_json = JSON.stringify(normalizeBiodataSiswa_(p.biodata));
    }

    writeRowByHeaders_(sh, target._row, target, ['nisn', 'nis', 'id_kelas', 'password_siswa', 'ttl']);
    return { success: true, message: 'Data siswa "' + nama + '" berhasil diperbarui.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Simpan massal Data Absen Siswa (Sakit, Izin, Alpa) oleh Wali Kelas ke RaportHal2.
 */
function apiSavePerwalianAbsen(token, idKelas, rows) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var targetKelasId = access.kelas.id_kelas;

    if (!Array.isArray(rows) || !rows.length) {
      throw new Error('Tidak ada data absensi siswa untuk disimpan.');
    }

    var sh = ensureSheet_('RaportHal2');
    var existingList = readSheetObjects_('RaportHal2');
    var byNisn = {};
    existingList.forEach(function (r) { byNisn[strVal_(r.nisn)] = r; });

    var nowIso = new Date().toISOString();
    rows.forEach(function (r) {
      var nisn = strVal_(r.nisn);
      if (!nisn) return;
      var sakit = Math.max(0, Number(r.sakit || 0) || 0);
      var izin = Math.max(0, Number(r.izin || 0) || 0);
      var alpa = Math.max(0, Number(r.alpa || 0) || 0);

      var cur = byNisn[nisn];
      if (cur) {
        cur.id_kelas = targetKelasId;
        cur.sakit = sakit;
        cur.izin = izin;
        cur.alpa = alpa;
        cur.updated_at = nowIso;
        writeRowByHeaders_(sh, cur._row, cur, ['nisn', 'id_kelas']);
      } else {
        var rec = {
          nisn: nisn,
          id_kelas: targetKelasId,
          kokurikuler: '',
          ekskul_json: '[]',
          prestasi_json: '[]',
          sakit: sakit,
          izin: izin,
          alpa: alpa,
          catatan_wali: '',
          updated_at: nowIso
        };
        rec._row = appendRowByHeaders_(sh, rec, ['nisn', 'id_kelas']);
        byNisn[nisn] = rec;
      }
    });

    return { success: true, message: 'Data Absen Siswa kelas ' + access.kelas.nama_kelas + ' berhasil disimpan.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Simpan massal Catatan Wali Kelas ke RaportHal2.
 */
function apiSavePerwalianCatatan(token, idKelas, rows) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var targetKelasId = access.kelas.id_kelas;

    if (!Array.isArray(rows) || !rows.length) {
      throw new Error('Tidak ada catatan wali kelas untuk disimpan.');
    }

    var sh = ensureSheet_('RaportHal2');
    var existingList = readSheetObjects_('RaportHal2');
    var byNisn = {};
    existingList.forEach(function (r) { byNisn[strVal_(r.nisn)] = r; });

    var nowIso = new Date().toISOString();
    rows.forEach(function (r) {
      var nisn = strVal_(r.nisn);
      if (!nisn) return;
      var catatan = strVal_(r.catatan_wali);

      var cur = byNisn[nisn];
      if (cur) {
        cur.id_kelas = targetKelasId;
        cur.catatan_wali = catatan;
        cur.updated_at = nowIso;
        writeRowByHeaders_(sh, cur._row, cur, ['nisn', 'id_kelas']);
      } else {
        var rec = {
          nisn: nisn,
          id_kelas: targetKelasId,
          kokurikuler: '',
          ekskul_json: '[]',
          prestasi_json: '[]',
          sakit: 0,
          izin: 0,
          alpa: 0,
          catatan_wali: catatan,
          updated_at: nowIso
        };
        rec._row = appendRowByHeaders_(sh, rec, ['nisn', 'id_kelas']);
        byNisn[nisn] = rec;
      }
    });

    return { success: true, message: 'Catatan Wali Kelas ' + access.kelas.nama_kelas + ' berhasil disimpan.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tambah Prestasi untuk siswa tertentu ke RaportHal2.
 */
function apiAddPerwalianPrestasi(token, idKelas, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var targetKelasId = access.kelas.id_kelas;
    var p = payload || {};

    var nisn = strVal_(p.nisn);
    var namaPrestasi = strVal_(p.nama_prestasi);
    var keterangan = strVal_(p.keterangan);

    if (!nisn) throw new Error('Siswa wajib dipilih.');
    if (!namaPrestasi) throw new Error('Nama Prestasi wajib diisi.');

    var siswaExists = readSheetObjects_('Siswa').some(function (s) {
      return strVal_(s.nisn) === nisn && strVal_(s.id_kelas) === targetKelasId;
    });
    if (!siswaExists) throw new Error('Siswa tidak ditemukan pada kelas ini.');

    var sh = ensureSheet_('RaportHal2');
    var existing = readSheetObjects_('RaportHal2').filter(function (r) {
      return strVal_(r.nisn) === nisn;
    })[0];

    var nowIso = new Date().toISOString();
    var item = { jenis: namaPrestasi, keterangan: keterangan };

    if (existing) {
      var list = safeJsonParse_(existing.prestasi_json, []);
      if (!Array.isArray(list)) list = [];
      list.push(item);
      existing.id_kelas = targetKelasId;
      existing.prestasi_json = JSON.stringify(list);
      existing.updated_at = nowIso;
      writeRowByHeaders_(sh, existing._row, existing, ['nisn', 'id_kelas']);
    } else {
      appendRowByHeaders_(sh, {
        nisn: nisn,
        id_kelas: targetKelasId,
        kokurikuler: '',
        ekskul_json: '[]',
        prestasi_json: JSON.stringify([item]),
        sakit: 0,
        izin: 0,
        alpa: 0,
        catatan_wali: '',
        updated_at: nowIso
      }, ['nisn', 'id_kelas']);
    }

    return { success: true, message: 'Data prestasi siswa berhasil ditambahkan.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus satu item Prestasi siswa berdasarkan indeks dari RaportHal2.
 */
function apiDeletePerwalianPrestasi(token, idKelas, nisn, prestasiIndex) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var user = requireAuth_(token, false);
    requirePerwalianAccess_(user, idKelas);

    var targetNisn = strVal_(nisn);
    var idx = Number(prestasiIndex);
    if (!targetNisn || isNaN(idx) || idx < 0) throw new Error('Parameter prestasi tidak valid.');

    var sh = ensureSheet_('RaportHal2');
    var existing = readSheetObjects_('RaportHal2').filter(function (r) {
      return strVal_(r.nisn) === targetNisn;
    })[0];

    if (!existing) throw new Error('Data prestasi siswa tidak ditemukan.');
    var list = safeJsonParse_(existing.prestasi_json, []);
    if (!Array.isArray(list) || idx >= list.length) {
      throw new Error('Item prestasi tidak ditemukan.');
    }

    list.splice(idx, 1);
    existing.prestasi_json = JSON.stringify(list);
    existing.updated_at = new Date().toISOString();
    writeRowByHeaders_(sh, existing._row, existing, ['nisn', 'id_kelas']);

    return { success: true, message: 'Item prestasi berhasil dihapus.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Simpan massal Penilaian T2Q & PBA (Predikat A/B/C & Deskripsi Sangat Baik/Baik/Cukup) ke RaportHal2.
 */
function apiSavePerwalianT2qPba(token, idKelas, rows) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var user = requireAuth_(token, false);
    var access = requirePerwalianAccess_(user, idKelas);
    var targetKelasId = access.kelas.id_kelas;

    if (!Array.isArray(rows) || !rows.length) {
      throw new Error('Tidak ada data penilaian T2Q & PBA untuk disimpan.');
    }

    var sh = ensureSheet_('RaportHal2');
    var existingList = readSheetObjects_('RaportHal2');
    var byNisn = {};
    existingList.forEach(function (r) { byNisn[strVal_(r.nisn)] = r; });

    var nowIso = new Date().toISOString();
    rows.forEach(function (r) {
      var nisn = strVal_(r.nisn);
      if (!nisn) return;
      var normalizedItems = normalizeT2qPbaList_(r.items);
      var jsonStr = JSON.stringify(normalizedItems);

      var cur = byNisn[nisn];
      if (cur) {
        cur.id_kelas = targetKelasId;
        cur.t2q_pba_json = jsonStr;
        cur.updated_at = nowIso;
        writeRowByHeaders_(sh, cur._row, cur, ['nisn', 'id_kelas']);
      } else {
        var rec = {
          nisn: nisn,
          id_kelas: targetKelasId,
          kokurikuler: '',
          ekskul_json: '[]',
          prestasi_json: '[]',
          t2q_pba_json: jsonStr,
          sakit: 0,
          izin: 0,
          alpa: 0,
          catatan_wali: '',
          updated_at: nowIso
        };
        rec._row = appendRowByHeaders_(sh, rec, ['nisn', 'id_kelas']);
        byNisn[nisn] = rec;
      }
    });

    return { success: true, message: 'Penilaian T2Q & PBA kelas ' + access.kelas.nama_kelas + ' berhasil disimpan.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function getEkskulAuthorized_(user, idEkskul) {
  var targetId = strVal_(idEkskul);
  if (!targetId) throw new Error('ID ekstrakurikuler tidak valid.');
  var rows = readSheetObjects_('Ekstrakurikuler');
  var found = rows.filter(function (r) {
    return strVal_(r.id_ekskul) === targetId;
  })[0];
  if (!found) throw new Error('Data ekstrakurikuler tidak ditemukan.');
  if (user.role !== 'ADMIN' && strVal_(found.id_pembina) !== user.id_user) {
    throw new Error('Anda tidak memiliki hak akses untuk ekstrakurikuler ini.');
  }
  return found;
}

function getEkskulListForUser_(user) {
  var rows = readSheetObjects_('Ekstrakurikuler');
  var usersMap = {};
  readSheetObjects_('Users').forEach(function (u) {
    var su = sanitizeUser_(u);
    usersMap[su.id_user] = su.nama_lengkap;
  });

  return rows
    .filter(function (r) {
      if (user.role === 'ADMIN') return true;
      return strVal_(r.id_pembina) === user.id_user;
    })
    .map(function (r) {
      var idPembina = strVal_(r.id_pembina);
      var nMap = safeJsonParse_(r.nilai_json, {});
      return {
        id_ekskul: strVal_(r.id_ekskul),
        nama_ekskul: strVal_(r.nama_ekskul),
        id_pembina: idPembina,
        nama_pembina: usersMap[idPembina] || strVal_(r.nama_pembina) || '-',
        keterangan_default: strVal_(r.keterangan_default),
        nilai_map: nMap && typeof nMap === 'object' && !Array.isArray(nMap) ? nMap : {},
        status_kirim: strVal_(r.status_kirim || 'BELUM'),
        tgl_kirim: strVal_(r.tgl_kirim)
      };
    });
}

function apiGetEkskulData(token) {
  try {
    var user = requireAuth_(token, false);
    var ekskul = getEkskulListForUser_(user);
    var kelasList = readSheetObjects_('Kelas').map(function (k) {
      return {
        id_kelas: strVal_(k.id_kelas),
        nama_kelas: strVal_(k.nama_kelas)
      };
    });
    var kelasNameMap = {};
    kelasList.forEach(function (k) { kelasNameMap[k.id_kelas] = k.nama_kelas; });

    var students = readSheetObjects_('Siswa')
      .map(function (s) {
        var idk = strVal_(s.id_kelas);
        return {
          nisn: strVal_(s.nisn),
          nis: strVal_(s.nis),
          nama_siswa: strVal_(s.nama_siswa),
          id_kelas: idk,
          nama_kelas: kelasNameMap[idk] || idk,
          jenis_kelamin: strVal_(s.jenis_kelamin || 'L')
        };
      })
      .sort(function (a, b) {
        var kc = a.nama_kelas.localeCompare(b.nama_kelas);
        if (kc !== 0) return kc;
        return a.nama_siswa.localeCompare(b.nama_siswa);
      });

    var users = user.role === 'ADMIN'
      ? readSheetObjects_('Users').map(function (u) { return sanitizeUser_(u); })
      : [];

    return {
      success: true,
      ekskul: ekskul,
      users: users,
      kelas: kelasList,
      students: students
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function apiSaveEkskul(token, payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    requireAuth_(token, true);
    var p = payload || {};

    var idEkskul = strVal_(p.id_ekskul);
    var namaEkskul = strVal_(p.nama_ekskul);
    var idPembina = strVal_(p.id_pembina);
    var ketDefault = strVal_(p.keterangan_default);

    if (!namaEkskul) throw new Error('Nama Ekstrakurikuler wajib diisi.');
    if (!idPembina) throw new Error('Pembina Ekstrakurikuler wajib dipilih.');

    var pembinaObj = readSheetObjects_('Users').filter(function (u) {
      return strVal_(getField_(u, ['id_user', 'user_id', 'id'])) === idPembina;
    })[0];
    if (!pembinaObj) throw new Error('Akun pembina tidak ditemukan.');
    var namaPembina = sanitizeUser_(pembinaObj).nama_lengkap;

    var sh = ensureSheet_('Ekstrakurikuler');
    var rows = readSheetObjects_('Ekstrakurikuler');
    for (var i = 0; i < rows.length; i++) {
      if (strVal_(rows[i].id_ekskul) !== idEkskul && normStr_(rows[i].nama_ekskul) === normStr_(namaEkskul)) {
        throw new Error('Ekstrakurikuler "' + namaEkskul + '" sudah terdaftar.');
      }
    }

    var nowIso = new Date().toISOString();
    if (idEkskul) {
      var target = rows.filter(function (r) { return strVal_(r.id_ekskul) === idEkskul; })[0];
      if (!target) throw new Error('Data ekstrakurikuler tidak ditemukan.');
      target.nama_ekskul = namaEkskul;
      target.id_pembina = idPembina;
      target.nama_pembina = namaPembina;
      target.keterangan_default = ketDefault;
      target.updated_at = nowIso;
      writeRowByHeaders_(sh, target._row, target, ['id_ekskul', 'id_pembina']);
      return { success: true, message: 'Data ekstrakurikuler "' + namaEkskul + '" berhasil diperbarui.' };
    } else {
      var newId = generateId_('EKS');
      appendRowByHeaders_(sh, {
        id_ekskul: newId,
        nama_ekskul: namaEkskul,
        id_pembina: idPembina,
        nama_pembina: namaPembina,
        keterangan_default: ketDefault,
        nilai_json: '{}',
        status_kirim: 'BELUM',
        tgl_kirim: '',
        updated_at: nowIso
      }, ['id_ekskul', 'id_pembina']);
      return { success: true, message: 'Ekstrakurikuler "' + namaEkskul + '" berhasil ditambahkan.' };
    }
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteEkskul(token, idEkskul) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    requireAuth_(token, true);
    var targetId = strVal_(idEkskul);
    if (!targetId) throw new Error('ID ekstrakurikuler tidak valid.');

    var sh = ensureSheet_('Ekstrakurikuler');
    var rows = readSheetObjects_('Ekstrakurikuler');
    var deleted = false;
    for (var i = rows.length - 1; i >= 0; i--) {
      if (strVal_(rows[i].id_ekskul) === targetId) {
        sh.deleteRow(rows[i]._row);
        deleted = true;
        break;
      }
    }
    if (!deleted) throw new Error('Data ekstrakurikuler tidak ditemukan.');
    return { success: true, message: 'Data ekstrakurikuler berhasil dihapus.' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveEkskulNilai(token, idEkskul, nilaiMap) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var user = requireAuth_(token, false);
    var target = getEkskulAuthorized_(user, idEkskul);

    var cleanMap = {};
    if (nilaiMap && typeof nilaiMap === 'object' && !Array.isArray(nilaiMap)) {
      Object.keys(nilaiMap).forEach(function (nisn) {
        var key = strVal_(nisn);
        var entry = nilaiMap[nisn];
        if (!key || !entry || typeof entry !== 'object') return;
        cleanMap[key] = {
          nilai: strVal_(entry.nilai),
          keterangan: strVal_(entry.keterangan)
        };
      });
    }

    target.nilai_json = JSON.stringify(cleanMap);
    if (strVal_(target.status_kirim) !== 'TERKIRIM') {
      target.status_kirim = Object.keys(cleanMap).length > 0 ? 'DRAFT' : 'BELUM';
    }
    target.updated_at = new Date().toISOString();

    writeRowByHeaders_(ensureSheet_('Ekstrakurikuler'), target._row, target, ['id_ekskul', 'id_pembina']);
    return {
      success: true,
      message: 'Nilai ekstrakurikuler "' + strVal_(target.nama_ekskul) + '" (' + Object.keys(cleanMap).length + ' siswa) berhasil disimpan.'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function apiKirimEkskul(token, idEkskul) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var user = requireAuth_(token, false);
    var target = getEkskulAuthorized_(user, idEkskul);

    var nilaiMap = safeJsonParse_(target.nilai_json, {});
    if (!nilaiMap || typeof nilaiMap !== 'object' || Array.isArray(nilaiMap)) nilaiMap = {};

    var namaEkskul = strVal_(target.nama_ekskul);
    var namaNorm = normStr_(namaEkskul);
    var nowIso = new Date().toISOString();

    var siswaList = readSheetObjects_('Siswa');
    var siswaKelasByNisn = {};
    siswaList.forEach(function (s) {
      siswaKelasByNisn[strVal_(s.nisn)] = strVal_(s.id_kelas);
    });

    var shHal2 = ensureSheet_('RaportHal2');
    var hal2Rows = readSheetObjects_('RaportHal2');
    var hal2ByNisn = {};
    hal2Rows.forEach(function (h) {
      hal2ByNisn[strVal_(h.nisn)] = h;
    });

    var syncedCount = 0;

    hal2Rows.forEach(function (h) {
      var nisn = strVal_(h.nisn);
      var list = safeJsonParse_(h.ekskul_json, []);
      if (!Array.isArray(list)) list = [];

      var hadBefore = list.some(function (it) { return normStr_(it && it.kegiatan) === namaNorm; });
      var filtered = list.filter(function (it) { return normStr_(it && it.kegiatan) !== namaNorm; });

      var entry = nilaiMap[nisn];
      if (entry && (strVal_(entry.nilai) || strVal_(entry.keterangan))) {
        filtered.push({
          kegiatan: namaEkskul,
          nilai: strVal_(entry.nilai),
          keterangan: strVal_(entry.keterangan)
        });
        h.ekskul_json = JSON.stringify(filtered);
        h.updated_at = nowIso;
        writeRowByHeaders_(shHal2, h._row, h, ['nisn', 'id_kelas']);
        syncedCount++;
      } else if (hadBefore) {
        h.ekskul_json = JSON.stringify(filtered);
        h.updated_at = nowIso;
        writeRowByHeaders_(shHal2, h._row, h, ['nisn', 'id_kelas']);
      }
    });

    Object.keys(nilaiMap).forEach(function (nisn) {
      if (hal2ByNisn[nisn]) return;
      var entry = nilaiMap[nisn];
      if (!entry || (!strVal_(entry.nilai) && !strVal_(entry.keterangan))) return;

      appendRowByHeaders_(shHal2, {
        nisn: nisn,
        id_kelas: siswaKelasByNisn[nisn] || '',
        kokurikuler: '',
        ekskul_json: JSON.stringify([{
          kegiatan: namaEkskul,
          nilai: strVal_(entry.nilai),
          keterangan: strVal_(entry.keterangan)
        }]),
        prestasi_json: '[]',
        sakit: 0,
        izin: 0,
        alpa: 0,
        catatan_wali: '',
        updated_at: nowIso
      }, ['nisn', 'id_kelas']);
      syncedCount++;
    });

    target.status_kirim = 'TERKIRIM';
    target.tgl_kirim = formatTanggalIndo_(new Date());
    target.updated_at = nowIso;
    writeRowByHeaders_(ensureSheet_('Ekstrakurikuler'), target._row, target, ['id_ekskul', 'id_pembina']);

    return {
      success: true,
      message: 'Ekstrakurikuler "' + namaEkskul + '" berhasil dikirim & disinkronkan ke Raport Halaman 2 (' + syncedCount + ' siswa).'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/* ==================== UTILITAS PEMULIHAN & DIAGNOSA LOGIN ==================== */

/**
 * Jalankan fungsi ini langsung dari Editor Google Apps Script (pilih resetPasswordAdmin lalu klik Run)
 * apabila Administrator lupa password atau gagal login setelah migrasi spreadsheet.
 * Password Administrator akan diatur ulang menjadi: admin123
 */
function resetPasswordAdmin() {
  ensureAllSheets_();
  var sh = ensureSheet_('Users');
  var users = readSheetObjects_('Users');
  var defaultPass = 'admin123';
  var newSalt = Utilities.getUuid().slice(0, 12);
  var newHash = hashPassword_(defaultPass, newSalt);

  var adminRow = null;
  for (var i = 0; i < users.length; i++) {
    var role = strVal_(getField_(users[i], ['role', 'peran', 'level'])).toUpperCase();
    var uname = normStr_(getField_(users[i], ['username', 'user', 'nama_pengguna']));
    if (role === 'ADMIN' || uname === 'admin') {
      adminRow = users[i];
      break;
    }
  }

  if (adminRow) {
    if (!strVal_(adminRow.id_user)) adminRow.id_user = generateId_('USR');
    if (!strVal_(adminRow.username)) adminRow.username = 'admin';
    if (!strVal_(adminRow.nama_lengkap)) adminRow.nama_lengkap = 'Administrator';
    adminRow.role = 'ADMIN';
    adminRow.salt = newSalt;
    adminRow.password_hash = newHash;
    if ('password' in adminRow) adminRow.password = '';
    writeRowByHeaders_(sh, adminRow._row, adminRow, ['id_user', 'username', 'nip']);
    Logger.log('Password Admin berhasil direset! Username: ' + adminRow.username + ' | Password baru: ' + defaultPass);
    return 'Berhasil reset. Username: ' + adminRow.username + ' | Password: ' + defaultPass;
  } else {
    var newId = generateId_('USR');
    appendRowByHeaders_(sh, {
      id_user: newId,
      username: 'admin',
      password_hash: newHash,
      salt: newSalt,
      nama_lengkap: 'Administrator',
      nip: '',
      role: 'ADMIN',
      created_at: new Date().toISOString()
    }, ['id_user', 'username', 'nip']);
    Logger.log('Akun Admin baru berhasil dibuat! Username: admin | Password: ' + defaultPass);
    return 'Akun Admin dibuat. Username: admin | Password: ' + defaultPass;
  }
}

/**
 * Jalankan dari Editor Apps Script untuk melihat daftar username & kolom sheet Users pada Execution Log.
 */
function diagnosaLogin() {
  var sh = ensureSheet_('Users');
  var headers = getSheetHeaders_(sh);
  var users = readSheetObjects_('Users');
  Logger.log('Header sheet Users: ' + JSON.stringify(headers));
  Logger.log('Jumlah baris user: ' + users.length);
  users.forEach(function (u, idx) {
    Logger.log(
      (idx + 1) + '. Baris ' + u._row +
      ' | id_user=' + strVal_(getField_(u, ['id_user', 'user_id', 'id'])) +
      ' | username=' + strVal_(getField_(u, ['username', 'user', 'nama_pengguna'])) +
      ' | role=' + strVal_(getField_(u, ['role', 'peran', 'level'])) +
      ' | has_hash=' + (!!strVal_(getField_(u, ['password_hash', 'password']))) +
      ' | has_salt=' + (!!strVal_(getField_(u, ['salt'])))
    );
  });
}
