/**
 * OAuthScope: https://www.googleapis.com/auth/drive
 */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Aplikasi OSIS - Mandala Cendekia')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function mintaIzinDrive() {
  DriveApp.getRootFolder();
}

function getSheet(name) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

// ============================================================
// SUMBER DATA UTAMA MENU OSIS
// Spreadsheet terpusat ID: 1u6QyRIBXwH7YQnBL9bg8ll-QGUuAVxTWzgUV2wdzXVI
// ============================================================
const OSIS_DATA_SPREADSHEET_ID = '1u6QyRIBXwH7YQnBL9bg8ll-QGUuAVxTWzgUV2wdzXVI';

function getOsisDataSpreadsheet_() {
  return SpreadsheetApp.openById(OSIS_DATA_SPREADSHEET_ID);
}

function getOsisDataSheet_(name, headers) {
  const ss = getOsisDataSpreadsheet_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (headers && headers.length) {
    const range = sheet.getRange(1, 1, 1, headers.length);
    const current = range.getDisplayValues()[0].map(v => String(v || '').trim());
    const needHeader = headers.some((h, i) => current[i] !== h);
    if (needHeader) range.setValues([headers]);
  }
  return sheet;
}

// ============================================================
// FITUR ABSENSI (SESUAI HEADER SHEET ABSENSI)
// Header: Waktu / Tanggal Absensi | Nama Pengurus | Sekbid | Jabatan | Status Kehadiran | Keterangan / Alasan | Jenis Kegiatan
// ============================================================
const ABSENSI_HEADERS = [
  'Waktu / Tanggal Absensi',
  'Nama Pengurus',
  'Sekbid',
  'Jabatan',
  'Status Kehadiran',
  'Keterangan / Alasan',
  'Jenis Kegiatan'
];

function submitAbsensi(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOsisDataSheet_('Absensi', ABSENSI_HEADERS);
    const timeZone = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const timestamp = Utilities.formatDate(new Date(), timeZone, 'dd/MM/yyyy HH:mm:ss');
    
    sheet.appendRow([
      timestamp,
      payload.nama || '',
      payload.sekbid || '',
      payload.jabatan || '',
      payload.status || '',
      payload.keterangan || '',
      payload.jenisKegiatan || ''
    ]);
    
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan absensi: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function getRekapAbsensi(namaUser, isPembina) {
  try {
    const sheet = getOsisDataSheet_('Absensi', ABSENSI_HEADERS);
    const lastRow = sheet.getLastRow();
    
    if (lastRow < 2) {
      return {
        akumulasi: { hadir: 0, izin: 0, sakit: 0, alpha: 0 },
        detail: []
      };
    }

    const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
    const detail = [];
    const akumulasi = { hadir: 0, izin: 0, sakit: 0, alpha: 0 };

    for (let i = data.length - 1; i >= 0; i--) {
      const r = data[i];
      const tgl = r[0] instanceof Date 
        ? Utilities.formatDate(r[0], Session.getScriptTimeZone() || 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss')
        : String(r[0] || '');
      const nama = String(r[1] || '').trim();
      const sekbid = String(r[2] || '').trim();
      const jabatan = String(r[3] || '').trim();
      const status = String(r[4] || '').trim();
      const ket = String(r[5] || '').trim();
      const keg = String(r[6] || '').trim();

      // Hitung total akumulasi untuk akun bersangkutan (atau semua jika pembina)
      if (isPembina || nama.toLowerCase() === (namaUser || '').toLowerCase()) {
        const stLower = status.toLowerCase();
        if (stLower === 'hadir') akumulasi.hadir++;
        else if (stLower === 'izin') akumulasi.izin++;
        else if (stLower === 'sakit') akumulasi.sakit++;
        else if (stLower === 'alpha') akumulasi.alpha++;

        detail.push({
          idRow: i + 2,
          tanggal: tgl,
          nama: nama,
          sekbid: sekbid,
          jabatan: jabatan,
          status: status,
          keterangan: ket,
          jenisKegiatan: keg
        });
      }
    }

    return { akumulasi, detail };
  } catch (err) {
    return {
      akumulasi: { hadir: 0, izin: 0, sakit: 0, alpha: 0 },
      detail: []
    };
  }
}

function getRekapPembina() {
  try {
    const sheetAbsensi=getOsisDataSheet_('Absensi',ABSENSI_HEADERS);
    const sheetPengurus=getOsisDataSheet_('Pengurus',['ID','Nama','Sekbid','Jabatan','Username','Password','FotoURL']);
    const dataAbsensi=sheetAbsensi.getLastRow()>=2?sheetAbsensi.getRange(2,1,sheetAbsensi.getLastRow()-1,7).getValues():[];
    const dataPengurus=sheetPengurus.getLastRow()>=2?sheetPengurus.getRange(2,1,sheetPengurus.getLastRow()-1,7).getValues():[];
    const mapAnggota={};
    const isMandalaCendekiaProfile_=(sekbid,jabatan)=>{const s=String(sekbid||'').trim().toLowerCase(),j=String(jabatan||'').trim().toLowerCase();return s==='pengurus osis mandala cendekia'||j==='pengurus osis mandala cendekia';};
    for(let i=0;i<dataPengurus.length;i++){
      const nama=String(dataPengurus[i][1]||'').trim(); if(!nama) continue;
      const sekbid=String(dataPengurus[i][2]||'').trim(),jabatan=String(dataPengurus[i][3]||'').trim(),prioritas=isMandalaCendekiaProfile_(sekbid,jabatan);
      if(!mapAnggota[nama]) mapAnggota[nama]={nama:nama,sekbid:sekbid,jabatan:jabatan,_prioritasProfil:prioritas,hadir:0,izin:0,sakit:0,alpha:0,total:0,riwayatKegiatan:[]};
      else if(!mapAnggota[nama]._prioritasProfil&&prioritas){mapAnggota[nama].sekbid=sekbid;mapAnggota[nama].jabatan=jabatan;mapAnggota[nama]._prioritasProfil=true;}
    }
    for(let i=0;i<dataAbsensi.length;i++){
      const r=dataAbsensi[i];
      const tgl=r[0] instanceof Date?Utilities.formatDate(r[0],Session.getScriptTimeZone()||'Asia/Jakarta','dd/MM/yyyy HH:mm:ss'):String(r[0]||'');
      const nama=String(r[1]||'').trim(),sekbid=String(r[2]||'').trim(),jabatan=String(r[3]||'').trim(),status=String(r[4]||'').trim(),ket=String(r[5]||'').trim(),keg=String(r[6]||'').trim();
      if(!nama) continue;
      if(!mapAnggota[nama]) mapAnggota[nama]={nama:nama,sekbid:sekbid,jabatan:jabatan,_prioritasProfil:isMandalaCendekiaProfile_(sekbid,jabatan),hadir:0,izin:0,sakit:0,alpha:0,total:0,riwayatKegiatan:[]};
      else if(!mapAnggota[nama]._prioritasProfil&&isMandalaCendekiaProfile_(sekbid,jabatan)){mapAnggota[nama].sekbid=sekbid;mapAnggota[nama].jabatan=jabatan;mapAnggota[nama]._prioritasProfil=true;}
      const obj=mapAnggota[nama],stLower=status.toLowerCase();
      if(stLower==='hadir')obj.hadir++;else if(stLower==='izin')obj.izin++;else if(stLower==='sakit')obj.sakit++;else if(stLower==='alpha')obj.alpha++;
      obj.total++; obj.riwayatKegiatan.push({idRow:i+2,tanggal:tgl,kegiatan:keg,status:status,keterangan:ket});
    }
    return Object.values(mapAnggota).map(item=>{delete item._prioritasProfil;return item;});
  } catch(err){ return []; }
}

function deleteAbsensiRow(idRow, username) {
  try {
    if (!checkIsPembina_(username)) {
      return { success: false, message: 'Akses ditolak.' };
    }
    const sheet = getOsisDataSheet_('Absensi', ABSENSI_HEADERS);
    sheet.deleteRow(Number(idRow));
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: 'Gagal menghapus data: ' + err.message };
  }
}

// ============================================================
// FITUR JENIS KEGIATAN AKTIFF
// ============================================================
function getJenisKegiatanAktif() {
  const sheet = getSheet('Setting');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Key', 'Value']);
  }
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'JenisKegiatanAktif') {
      return data[i][1] || '';
    }
  }
  return '';
}

function setJenisKegiatanAktif(kegiatan) {
  const sheet = getSheet('Setting');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Key', 'Value']);
  }
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'JenisKegiatanAktif') {
      sheet.getRange(i + 1, 2).setValue(kegiatan);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  sheet.appendRow(['JenisKegiatanAktif', kegiatan]);
  SpreadsheetApp.flush();
  return { success: true };
}

// ============================================================
// LOGIN & KELOLA ANGGOTA
// ============================================================
function normalizeCredential_(value) {
  return String(value == null ? '' : value)
    .replace(/\u00A0/g, ' ')
    .trim();
}

function normalizeUsername_(value) {
  const s = normalizeCredential_(value);
  if (/^\d+$/.test(s)) {
    return s.replace(/^0+(?=\d)/, '');
  }
  return s.toLowerCase();
}

function normalizeHeader_(value) {
  return normalizeCredential_(value)
    .toLowerCase()
    .replace(/[\s_\-\/]+/g, '');
}

function checkLogin(username, password) {
  try {
    const ss = getOsisDataSpreadsheet_();
    let sheet = ss.getSheetByName('Pengurus');

    if (!sheet) {
      sheet = ss.getSheets().find(sh =>
        String(sh.getName() || '').trim().toLowerCase() === 'pengurus'
      );
    }

    if (!sheet) {
      return {
        success: false,
        message: 'Sheet Pengurus tidak ditemukan pada Spreadsheet OSIS.'
      };
    }

    const lastRow = sheet.getLastRow();
    const lastColumn = Math.max(sheet.getLastColumn(), 7);

    if (lastRow < 2) {
      return {
        success: false,
        message: 'Data akun pada sheet Pengurus belum tersedia.'
      };
    }

    // DisplayValues menjaga username/password yang berupa teks,
    // termasuk nilai dengan angka 0 di depan.
    const data = sheet.getRange(1, 1, lastRow, lastColumn)
      .getDisplayValues();

    const headers = data[0].map(normalizeHeader_);

    function findColumn(aliasList, fallback) {
      for (const alias of aliasList) {
        const idx = headers.indexOf(normalizeHeader_(alias));
        if (idx >= 0) return idx;
      }
      return fallback;
    }

    const col = {
      id: findColumn(['ID', 'ID Pengurus', 'ID Anggota', 'Kode'], 0),
      nama: findColumn(['Nama', 'Nama Pengurus', 'Nama Anggota', 'Nama Lengkap'], 1),
      sekbid: findColumn(['Sekbid', 'Bidang', 'Seksi'], 2),
      jabatan: findColumn(['Jabatan', 'Posisi'], 3),
      username: findColumn(['Username', 'User', 'Akun', 'Nama Pengguna'], 4),
      password: findColumn(['Password', 'Pass', 'Kata Sandi'], 5),
      foto: findColumn(['FotoURL', 'Foto URL', 'Foto', 'Foto Profil', 'URL Foto'], 6)
    };

    const inputUsername = normalizeUsername_(username);
    const inputPassword = normalizeCredential_(password);

    if (!inputUsername || !inputPassword) {
      return {
        success: false,
        message: 'Username dan password wajib diisi.'
      };
    }

    // Periksa seluruh baris akun pada sheet Pengurus.
    for (let r = 1; r < data.length; r++) {
      const row = data[r];
      const rowUsername = normalizeCredential_(row[col.username]);
      const rowPassword = normalizeCredential_(row[col.password]);

      if (!rowUsername) continue;

      const usernameMatch =
        normalizeUsername_(rowUsername) === inputUsername;

      // Password tetap exact; "00123" tidak disamakan dengan "123".
      const passwordMatch = rowPassword === inputPassword;

      if (usernameMatch && passwordMatch) {
        return {
          success: true,
          user: {
            id: row[col.id] || '',
            nama: row[col.nama] || '',
            sekbid: row[col.sekbid] || '',
            jabatan: row[col.jabatan] || '',
            username: row[col.username] || '',
            fotoUrl: row[col.foto] || ''
          }
        };
      }
    }

    return {
      success: false,
      message: 'Username atau password salah. Periksa data Username dan Password pada sheet Pengurus.'
    };

  } catch (err) {
    return {
      success: false,
      message: 'Login gagal: ' + (err && err.message ? err.message : err)
    };
  }
}

// ============================================================
// KELOLA ANGGOTA / PENGURUS
// ============================================================
// Data Pengurus selalu dibaca dari Spreadsheet OSIS terpusat.
// Tidak mengubah menu, tampilan, atau fungsi lain.

const PENGURUS_SHEET_NAME = 'Pengurus';
const PENGURUS_DEFAULT_HEADERS = ['ID','Nama','Sekbid','Jabatan','Username','Password','FotoURL'];

function getPengurusSheet_() {
  const ss = getOsisDataSpreadsheet_();
  let sheet = ss.getSheetByName(PENGURUS_SHEET_NAME);

  if (!sheet) {
    const target = PENGURUS_SHEET_NAME.toLowerCase().trim();
    sheet = ss.getSheets().find(sh =>
      sh.getName().toLowerCase().trim() === target
    );
  }

  if (!sheet) {
    sheet = ss.insertSheet(PENGURUS_SHEET_NAME);
    sheet.getRange(1, 1, 1, PENGURUS_DEFAULT_HEADERS.length)
      .setValues([PENGURUS_DEFAULT_HEADERS]);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, PENGURUS_DEFAULT_HEADERS.length)
      .setValues([PENGURUS_DEFAULT_HEADERS]);
  }

  return sheet;
}

function normalizePengurusHeader_(value) {
  return String(value == null ? '' : value)
    .trim().toLowerCase().replace(/[\s_\-\/]+/g, '');
}

function getPengurusColumnMap_(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 7);
  const headers = sheet.getRange(1, 1, 1, lastColumn)
    .getDisplayValues()[0]
    .map(v => String(v || '').trim());
  const h = headers.map(normalizePengurusHeader_);

  function find(names, fallback) {
    for (const name of names) {
      const i = h.indexOf(normalizePengurusHeader_(name));
      if (i >= 0) return i + 1;
    }
    return fallback;
  }

  return {
    idCol: find(['ID','ID Pengurus','ID Anggota','Kode','No'], 1),
    namaCol: find(['Nama','Nama Pengurus','Nama Anggota','Nama Lengkap'], 2),
    sekbidCol: find(['Sekbid','Bidang','Seksi'], 3),
    jabatanCol: find(['Jabatan','Posisi'], 4),
    usernameCol: find(['Username','User','Akun'], 5),
    passwordCol: find(['Password','Pass'], 6),
    fotoUrlCol: find(['FotoURL','Foto','Foto Profil','URL Foto'], 7)
  };
}

function getAnggotaList() {
  try {
    const sheet = getPengurusSheet_();
    const map = getPengurusColumnMap_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    const lastColumn = Math.max(
      sheet.getLastColumn(), map.idCol, map.namaCol,
      map.sekbidCol, map.jabatanCol, map.usernameCol
    );
    const data = sheet.getRange(2, 1, lastRow - 1, lastColumn)
      .getDisplayValues();

    return data.map((row, i) => ({
      id: String(row[map.idCol - 1] || '').trim() || 'ROW-' + (i + 2),
      nama: String(row[map.namaCol - 1] || '').trim(),
      sekbid: String(row[map.sekbidCol - 1] || '').trim(),
      jabatan: String(row[map.jabatanCol - 1] || '').trim(),
      username: String(row[map.usernameCol - 1] || '').trim()
    })).filter(x => x.nama);
  } catch (err) {
    throw new Error('Gagal membaca sheet Pengurus pada Spreadsheet OSIS: ' + err.message);
  }
}

function saveAnggota(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    payload = payload || {};
    const id = String(payload.id || '').trim();
    const nama = String(payload.nama || '').trim();
    const sekbid = String(payload.sekbid || '').trim();
    const jabatan = String(payload.jabatan || '').trim();
    const username = String(payload.username || '').trim();
    const password = String(payload.password || '').trim();

    if (!nama) return {success:false, message:'Nama anggota wajib diisi.'};

    const sheet = getPengurusSheet_();
    const map = getPengurusColumnMap_(sheet);
    const lastRow = sheet.getLastRow();

    if (id) {
      if (lastRow < 2) return {success:false, message:'Data Pengurus belum tersedia.'};

      const lastColumn = Math.max(sheet.getLastColumn(), map.idCol, map.namaCol,
        map.sekbidCol, map.jabatanCol, map.usernameCol, map.passwordCol);
      const data = sheet.getRange(2, 1, lastRow - 1, lastColumn).getDisplayValues();
      let targetRow = -1;

      for (let i = 0; i < data.length; i++) {
        const rowId = String(data[i][map.idCol - 1] || '').trim();
        if (rowId === id || id === 'ROW-' + (i + 2)) {
          targetRow = i + 2;
          break;
        }
      }

      if (targetRow < 0) return {success:false, message:'Data Pengurus dengan ID tersebut tidak ditemukan.'};

      sheet.getRange(targetRow, map.namaCol).setValue(nama);
      sheet.getRange(targetRow, map.sekbidCol).setValue(sekbid);
      sheet.getRange(targetRow, map.jabatanCol).setValue(jabatan);
      sheet.getRange(targetRow, map.usernameCol).setValue(username);
      if (password) sheet.getRange(targetRow, map.passwordCol).setValue(password);

      SpreadsheetApp.flush();
      return {success:true, id:id, message:'Data Pengurus berhasil diperbarui.'};
    }

    if (username && lastRow >= 2) {
      const users = sheet.getRange(2, map.usernameCol, lastRow - 1, 1)
        .getDisplayValues().flat();
      if (users.some(v => String(v || '').trim().toLowerCase() === username.toLowerCase())) {
        return {success:false, message:'Username tersebut sudah digunakan.'};
      }
    }

    const newId = 'ANG-' + new Date().getTime();
    const newRow = Math.max(sheet.getLastRow() + 1, 2);

    sheet.getRange(newRow, map.idCol).setValue(newId);
    sheet.getRange(newRow, map.namaCol).setValue(nama);
    sheet.getRange(newRow, map.sekbidCol).setValue(sekbid);
    sheet.getRange(newRow, map.jabatanCol).setValue(jabatan);
    sheet.getRange(newRow, map.usernameCol).setValue(username);
    sheet.getRange(newRow, map.passwordCol).setValue(password || '123456');
    sheet.getRange(newRow, map.fotoUrlCol).setValue('');

    SpreadsheetApp.flush();
    return {success:true, id:newId, message:'Data Pengurus berhasil ditambahkan.'};
  } catch (err) {
    return {success:false, message:'Gagal menyimpan data Pengurus: ' + err.message};
  } finally {
    lock.releaseLock();
  }
}

function updateFotoProfil(id, payload) {
  try {
    const folder = DriveApp.getRootFolder();
    const blob = Utilities.newBlob(Utilities.base64Decode(payload.data), payload.mimeType, payload.fileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const fileUrl = "https://lh3.googleusercontent.com/d/" + file.getId();

    const sheet = getOsisDataSheet_('Pengurus', ['ID','Nama','Sekbid','Jabatan','Username','Password','FotoURL']);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        sheet.getRange(i + 1, 7).setValue(fileUrl);
        break;
      }
    }
    SpreadsheetApp.flush();
    return { success: true, fotoUrl: fileUrl };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// ============================================================
// KELOLA SEKBID
// ============================================================
// Data Sekbid selalu diarahkan ke Spreadsheet OSIS terpusat.
// Struktur header lama tetap dipertahankan; sistem hanya mencari
// kolom ID/Nama Sekbid tanpa menimpa header sheet yang sudah ada.

const SEKBID_SHEET_NAME = 'Sekbid';
const SEKBID_DEFAULT_HEADERS = ['ID', 'Nama Sekbid'];

function getSekbidSheet_() {
  const ss = getOsisDataSpreadsheet_();
  let sheet = ss.getSheetByName(SEKBID_SHEET_NAME);

  if (!sheet) {
    const target = SEKBID_SHEET_NAME.toLowerCase().trim();
    sheet = ss.getSheets().find(sh =>
      sh.getName().toLowerCase().trim() === target
    );
  }

  if (!sheet) {
    sheet = ss.insertSheet(SEKBID_SHEET_NAME);
    sheet.getRange(1, 1, 1, 2).setValues([SEKBID_DEFAULT_HEADERS]);
    SpreadsheetApp.flush();
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 2).setValues([SEKBID_DEFAULT_HEADERS]);
    SpreadsheetApp.flush();
  }

  return sheet;
}

function normalizeSekbidHeader_(value) {
  return String(value == null ? '' : value)
    .trim()
    .toLowerCase()
    .replace(/[\s_\-\/]+/g, '');
}

function getSekbidColumnMap_(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 2);
  const headers = sheet.getRange(1, 1, 1, lastColumn)
    .getDisplayValues()[0]
    .map(v => String(v || '').trim());

  const normalized = headers.map(normalizeSekbidHeader_);

  const idAliases = ['id', 'idsekbid', 'kode', 'kodesekbid', 'nomor', 'nosekbid'];
  const namaAliases = ['namasekbid', 'nama', 'sekbid', 'bidang', 'namabidang', 'namaseksi'];

  let idCol = normalized.findIndex(h => idAliases.indexOf(h) >= 0);
  let namaCol = normalized.findIndex(h => namaAliases.indexOf(h) >= 0);

  // Fallback untuk format lama: kolom A = ID, kolom B = Nama Sekbid.
  if (idCol < 0) idCol = 0;
  if (namaCol < 0) namaCol = idCol === 0 ? 1 : 0;

  return {
    idCol: idCol + 1,
    namaCol: namaCol + 1
  };
}

function getSekbidList() {
  try {
    const sheet = getSekbidSheet_();
    const map = getSekbidColumnMap_(sheet);
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) return [];

    const lastColumn = Math.max(sheet.getLastColumn(), map.idCol, map.namaCol);
    const data = sheet.getRange(2, 1, lastRow - 1, lastColumn).getDisplayValues();
    const res = [];

    for (let i = 0; i < data.length; i++) {
      const nama = String(data[i][map.namaCol - 1] || '').trim();
      if (!nama) continue;

      let id = String(data[i][map.idCol - 1] || '').trim();
      if (!id) id = 'ROW-' + (i + 2);

      res.push({ id: id, nama: nama, rowNumber: i + 2 });
    }

    return res;
  } catch (err) {
    throw new Error('Gagal membaca sheet Sekbid pada Spreadsheet OSIS: ' + err.message);
  }
}

function addSekbid(nama) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const namaBersih = String(nama || '').trim();
    if (!namaBersih) {
      return { success: false, message: 'Nama Sekbid wajib diisi.' };
    }

    const sheet = getSekbidSheet_();
    const map = getSekbidColumnMap_(sheet);
    const lastRow = sheet.getLastRow();

    if (lastRow >= 2) {
      const values = sheet.getRange(2, map.namaCol, lastRow - 1, 1)
        .getDisplayValues()
        .flat()
        .map(v => String(v || '').trim().toLowerCase());

      if (values.indexOf(namaBersih.toLowerCase()) >= 0) {
        return { success: false, message: 'Nama Sekbid tersebut sudah ada.' };
      }
    }

    const id = 'SKB-' + new Date().getTime();
    const newRow = Math.max(sheet.getLastRow() + 1, 2);

    sheet.getRange(newRow, map.idCol).setValue(id);
    sheet.getRange(newRow, map.namaCol).setValue(namaBersih);
    SpreadsheetApp.flush();

    return { success: true, id: id, nama: namaBersih };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan Sekbid: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function updateSekbid(id, nama) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const idBersih = String(id || '').trim();
    const namaBersih = String(nama || '').trim();

    if (!idBersih) return { success: false, message: 'ID Sekbid tidak ditemukan.' };
    if (!namaBersih) return { success: false, message: 'Nama Sekbid wajib diisi.' };

    const sheet = getSekbidSheet_();
    const map = getSekbidColumnMap_(sheet);
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return { success: false, message: 'Data Sekbid belum tersedia.' };
    }

    const lastColumn = Math.max(sheet.getLastColumn(), map.idCol, map.namaCol);
    const data = sheet.getRange(2, 1, lastRow - 1, lastColumn).getDisplayValues();

    let targetRow = -1;

    for (let i = 0; i < data.length; i++) {
      const rowId = String(data[i][map.idCol - 1] || '').trim();

      if (rowId === idBersih || idBersih === 'ROW-' + (i + 2)) {
        targetRow = i + 2;
        break;
      }
    }

    if (targetRow < 0) {
      return { success: false, message: 'Data Sekbid dengan ID tersebut tidak ditemukan.' };
    }

    sheet.getRange(targetRow, map.namaCol).setValue(namaBersih);
    SpreadsheetApp.flush();

    return { success: true, id: idBersih, nama: namaBersih };
  } catch (err) {
    return { success: false, message: 'Gagal memperbarui Sekbid: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================
// FITUR JURNAL KEGIATAN
// ============================================================
function getJurnalList() {
  const sheet = getOsisDataSheet_('Jurnal', ['ID', 'Tanggal', 'Kegiatan', 'Sekbid', 'Catatan', 'FotoURL']);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  return data.map(r => ({
    id: r[0],
    tanggal: r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone() || 'Asia/Jakarta', 'dd/MM/yyyy') : r[1],
    kegiatan: r[2],
    sekbid: r[3],
    catatan: r[4],
    fotoUrl: r[5]
  })).reverse();
}

function saveJurnal(payload) {
  const sheet = getOsisDataSheet_('Jurnal', ['ID', 'Tanggal', 'Kegiatan', 'Sekbid', 'Catatan', 'FotoURL']);
  let fotoUrl = payload.existingFoto || '';

  if (payload.fileData) {
    const blob = Utilities.newBlob(Utilities.base64Decode(payload.fileData.data), payload.fileData.mimeType, payload.fileData.fileName);
    const file = DriveApp.getRootFolder().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fotoUrl = "https://lh3.googleusercontent.com/d/" + file.getId();
  }

  if (payload.id) {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(payload.id)) {
        sheet.getRange(i + 1, 3, 1, 4).setValues([[payload.kegiatan, payload.sekbid, payload.catatan, fotoUrl]]);
        break;
      }
    }
  } else {
    const newId = 'JRN-' + new Date().getTime();
    const tgl = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'dd/MM/yyyy');
    sheet.appendRow([newId, tgl, payload.kegiatan, payload.sekbid, payload.catatan, fotoUrl]);
  }
  SpreadsheetApp.flush();
  return { success: true };
}

function deleteJurnal(id) {
  const sheet = getOsisDataSheet_('Jurnal', ['ID', 'Tanggal', 'Kegiatan', 'Sekbid', 'Catatan', 'FotoURL']);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  SpreadsheetApp.flush();
  return { success: true };
}

// ============================================================
// FITUR DOWNLOAD & UPLOAD BERKAS
// ============================================================
function getBerkasList() {
  const sheet = getSheet('Berkas');

  // Struktur sheet Berkas:
  // A = ID | B = Tanggal | C = Nama Dokumen | D = URL/Aksi | E = Uploader | F = FileID
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['ID', 'Tanggal', 'Nama Dokumen', 'URL', 'Uploader', 'FileID']);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();

  return data.map(r => ({
    id: r[0],
    tanggal: r[1] instanceof Date
      ? Utilities.formatDate(r[1], Session.getScriptTimeZone() || 'Asia/Jakarta', 'dd/MM/yyyy')
      : r[1],
    namaDokumen: r[2],
    // Tombol aksi menggunakan URL yang berada pada kolom D.
    url: r[3],
    // Nama pengunggah disinkronkan langsung dari kolom E.
    uploader: r[4],
    fileId: r[5]
  })).reverse();
}

function uploadFilePembina(payload) {
  try {
    const blob = Utilities.newBlob(
      Utilities.base64Decode(payload.data),
      payload.mimeType,
      payload.fileName
    );
    const file = DriveApp.getRootFolder().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const sheet = getSheet('Berkas');

    // A = ID | B = Tanggal | C = Nama Dokumen | D = URL | E = Uploader | F = FileID
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['ID', 'Tanggal', 'Nama Dokumen', 'URL', 'Uploader', 'FileID']);
    }

    const newId = 'BRK-' + new Date().getTime();
    const tgl = Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone() || 'Asia/Jakarta',
      'dd/MM/yyyy'
    );

    // URL disimpan di kolom D dan nama Uploader di kolom E.
    sheet.appendRow([
      newId,
      tgl,
      payload.namaDokumen,
      file.getUrl(),
      payload.uploader,
      file.getId()
    ]);

    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function deleteBerkas(id) {
  try {
    const sheet = getSheet('Berkas');
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        const fileId = data[i][5];
        if (fileId) {
          try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
        }
        sheet.deleteRow(i + 1);
        break;
      }
    }
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function editBerkas(id, namaBaru) {
  try {
    const sheet = getSheet('Berkas');
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        sheet.getRange(i + 1, 3).setValue(namaBaru);
        break;
      }
    }
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// ============================================================
// FITUR KALENDER KEGIATAN
// ============================================================
function getKalenderSheet_() {
  const sheet = getSheet('Kalender');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['ID', 'Tanggal', 'Kegiatan', 'Catatan', 'Oleh', 'WaktuBuat']);
  }
  return sheet;
}

function getKalenderKegiatan(tahun, bulan) {
  const sheet = getKalenderSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  return values.map(r => {
    let tglIso = '';
    if (r[1] instanceof Date) {
      tglIso = Utilities.formatDate(r[1], Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
    } else {
      tglIso = String(r[1] || '').trim();
    }
    return {
      id: String(r[0] || ''),
      tanggal: tglIso,
      kegiatan: String(r[2] || ''),
      catatan: String(r[3] || ''),
      oleh: String(r[4] || '')
    };
  }).filter(r => r.tanggal !== '');
}

function saveKalenderKegiatan(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!checkIsPembina_(data.username)) {
      return { success: false, message: 'Akses ditolak.' };
    }

    const sheet = getKalenderSheet_();
    const id = String(data.id || '').trim();
    const tanggal = data.tanggal;
    const kegiatan = String(data.kegiatan || '').trim();
    const catatan = String(data.catatan || '').trim();
    const oleh = String(data.oleh || '').trim();

    if (!tanggal || !kegiatan) {
      return { success: false, message: 'Tanggal dan Nama Kegiatan wajib diisi.' };
    }

    if (id) {
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
        const idx = ids.findIndex(v => String(v).trim() === id);
        if (idx >= 0) {
          sheet.getRange(idx + 2, 2, 1, 4).setValues([[tanggal, kegiatan, catatan, oleh]]);
          SpreadsheetApp.flush();
          return { success: true, mode: 'update' };
        }
      }
    }

    const newId = 'KAL-' + new Date().getTime();
    sheet.appendRow([newId, tanggal, kegiatan, catatan, oleh, new Date()]);
    SpreadsheetApp.flush();
    return { success: true, mode: 'insert' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteKalenderKegiatan(id, username) {
  try {
    if (!checkIsPembina_(username)) {
      return { success: false, message: 'Akses ditolak.' };
    }
    const sheet = getKalenderSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'Data belum ada.' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
    const idx = ids.findIndex(v => String(v).trim() === String(id).trim());
    if (idx < 0) return { success: false, message: 'Jadwal tidak ditemukan.' };

    sheet.deleteRow(idx + 2);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// ============================================================
// FITUR PENGUMUMAN
// ============================================================
function getPengumumanSheet_() {
  const sheet = getSheet('Pengumuman');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['ID', 'Tanggal', 'Judul', 'Isi', 'Aktif', 'Oleh', 'WaktuBuat']);
  }
  return sheet;
}

function getPengumuman() {
  const sheet = getPengumumanSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  return values.map(r => {
    let tglIso = '';
    if (r[1] instanceof Date) {
      tglIso = Utilities.formatDate(r[1], Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
    } else {
      tglIso = String(r[1] || '').trim();
    }
    return {
      id: String(r[0] || ''),
      tanggal: tglIso,
      judul: String(r[2] || ''),
      isi: String(r[3] || ''),
      aktif: r[4] === true || String(r[4]).toLowerCase() === 'true',
      oleh: String(r[5] || '')
    };
  }).reverse();
}

function savePengumuman(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!checkIsPembina_(data.username)) {
      return { success: false, message: 'Akses ditolak.' };
    }

    const sheet = getPengumumanSheet_();
    const id = String(data.id || '').trim();
    const tanggal = data.tanggal;
    const judul = String(data.judul || '').trim();
    const isi = String(data.isi || '').trim();
    const aktif = data.aktif === true;
    const oleh = String(data.oleh || '').trim();

    if (!tanggal || !judul || !isi) {
      return { success: false, message: 'Tanggal, Judul, dan Isi pengumuman wajib diisi.' };
    }

    if (id) {
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
        const idx = ids.findIndex(v => String(v).trim() === id);
        if (idx >= 0) {
          sheet.getRange(idx + 2, 2, 1, 5).setValues([[tanggal, judul, isi, aktif, oleh]]);
          SpreadsheetApp.flush();
          return { success: true, mode: 'update' };
        }
      }
    }

    const newId = 'PGM-' + new Date().getTime();
    sheet.appendRow([newId, tanggal, judul, isi, aktif, oleh, new Date()]);
    SpreadsheetApp.flush();
    return { success: true, mode: 'insert' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function deletePengumuman(id, username) {
  try {
    if (!checkIsPembina_(username)) {
      return { success: false, message: 'Akses ditolak.' };
    }
    const sheet = getPengumumanSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'Data belum ada.' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
    const idx = ids.findIndex(v => String(v).trim() === String(id).trim());
    if (idx < 0) return { success: false, message: 'Pengumuman tidak ditemukan.' };

    sheet.deleteRow(idx + 2);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function checkIsPembina_(username) {
  if (!username) return false;
  const sheet = getOsisDataSheet_('Pengurus', ['ID','Nama','Sekbid','Jabatan','Username','Password','FotoURL']);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][4]).trim() === String(username).trim()) {
      const sekbid = String(data[i][2] || '').trim().toLowerCase();
      const jabatan = String(data[i][3] || '').trim().toLowerCase();
      return jabatan === 'pembina osis' || sekbid === 'pembina osis' || jabatan === 'admin' || sekbid === 'admin';
    }
  }
  return false;
}

// ============================================================
// FITUR SURAT RESMI OSIS
// ============================================================
const SURAT_SPREADSHEET_ID = '1u6QyRIBXwH7YQnBL9bg8ll-QGUuAVxTWzgUV2wdzXVI';
const SURAT_SHEET_NAME = 'Surat';
const SURAT_SHEET_GID = 77910013;
const SURAT_HEADERS = ['ID Surat', 'Tanggal Surat', 'No. Surat', 'Jenis Surat', 'Perihal', 'Tujuan'];

function getSuratSpreadsheet_() {
  return SpreadsheetApp.openById(SURAT_SPREADSHEET_ID);
}

function getSuratSheet_() {
  const ss = getSuratSpreadsheet_();
  let sheet = ss.getSheets().find(sh => sh.getSheetId() === SURAT_SHEET_GID);
  if (!sheet) sheet = ss.getSheetByName(SURAT_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SURAT_SHEET_NAME);

  const headerRange = sheet.getRange(1, 1, 1, SURAT_HEADERS.length);
  const currentHeaders = headerRange.getValues()[0].map(v => String(v || '').trim());
  const same = SURAT_HEADERS.every((h, i) => currentHeaders[i] === h);
  if (!same) headerRange.setValues([SURAT_HEADERS]);
  return sheet;
}

function getSuratConnectionInfo() {
  try {
    const ss = getSuratSpreadsheet_();
    const sheet = getSuratSheet_();
    return {
      success: true,
      spreadsheetName: ss.getName(),
      sheetName: sheet.getName(),
      gid: sheet.getSheetId()
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function formatTanggalSurat_(value) {
  if (!value) return '-';
  const d = value instanceof Date ? value : new Date(value);
  if (isNaN(d.getTime())) return String(value);
  const bulan = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  return Utilities.formatDate(d, tz, 'dd') + ' ' + bulan[Number(Utilities.formatDate(d, tz, 'M')) - 1] + ' ' + Utilities.formatDate(d, tz, 'yyyy');
}

function getSuratList() {
  const sheet = getSuratSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  return values
    .map((r, idx) => ({
      row: idx + 2,
      id: String(r[0] || ''),
      tanggal: formatTanggalSurat_(r[1]),
      tanggalIso: r[1] instanceof Date && !isNaN(r[1].getTime())
        ? Utilities.formatDate(r[1], Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd')
        : '',
      noSurat: String(r[2] || ''),
      jenisSurat: String(r[3] || ''),
      perihal: String(r[4] || ''),
      tujuan: String(r[5] || '')
    }))
    .filter(r => r.id || r.noSurat || r.jenisSurat || r.perihal || r.tujuan)
    .reverse();
}

function getNextNomorSurat(jenisSurat, tanggalSurat) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSuratSheet_();
    const lastRow = sheet.getLastRow();

    const tanggalRef = tanggalSurat
      ? new Date(String(tanggalSurat) + 'T00:00:00')
      : new Date();
    const tahun = tanggalRef.getFullYear();
    const bulan = tanggalRef.getMonth() + 1;
    const bulanRomawi = [
      'I', 'II', 'III', 'IV', 'V', 'VI',
      'VII', 'VIII', 'IX', 'X', 'XI', 'XII'
    ][bulan - 1];
    const codeMap = {
      'surat undangan': 'UND',
      'undangan': 'UND',
      'surat keputusan': 'SK',
      'keputusan': 'SK',
      'surat tugas': 'ST',
      'tugas': 'ST',
      'surat permohonan': 'PMH',
      'permohonan': 'PMH',
      'surat pemberitahuan': 'PBT',
      'pemberitahuan': 'PBT'
    };
    const kode = codeMap[String(jenisSurat || '').trim().toLowerCase()] || 'OSIS';
    let max = 0;

    if (lastRow >= 2) {
      const data = sheet.getRange(2, 3, lastRow - 1, 1).getValues();
      data.forEach(r => {
        const val = String(r[0] || '');
        const match = val.match(/^(\d+)\//);
        if (match) {
          const num = parseInt(match[1], 10);
          if (!isNaN(num) && num > max) max = num;
        }
      });
    }

    const nextNum = String(max + 1).padStart(3, '0');
    return `${nextNum}/${kode}/OSIS/${bulanRomawi}/${tahun}`;
  } catch (err) {
    return '001/OSIS/VIII/2026';
  } finally {
    lock.releaseLock();
  }
}

function saveSurat(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSuratSheet_();
    const id = String(payload.id || '').trim();
    const tanggal = payload.tanggal ? new Date(payload.tanggal + 'T00:00:00') : new Date();

    if (id) {
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
        const idx = ids.findIndex(v => String(v).trim() === id);
        if (idx >= 0) {
          sheet.getRange(idx + 2, 2, 1, 5).setValues([[
            tanggal,
            payload.noSurat,
            payload.jenisSurat,
            payload.perihal,
            payload.tujuan
          ]]);
          SpreadsheetApp.flush();
          return { success: true, mode: 'update' };
        }
      }
    }

    const newId = 'SRT-' + new Date().getTime();
    sheet.appendRow([
      newId,
      tanggal,
      payload.noSurat,
      payload.jenisSurat,
      payload.perihal,
      payload.tujuan
    ]);
    SpreadsheetApp.flush();
    return { success: true, mode: 'insert' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteSurat(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSuratSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'Data belum ada.' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat();
    const idx = ids.findIndex(v => String(v).trim() === String(id).trim());

    if (idx < 0) return { success: false, message: 'Surat tidak ditemukan.' };

    sheet.deleteRow(idx + 2);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}
// ============================================================
// FITUR DISPENSASI SISWA — SURAT DIBUAT LANGSUNG DARI TEMPLATE DOCX YANG DIKIRIM
// Tidak menggunakan Google Docs template/link.
// Struktur surat mengikuti file TEMPLATE DISPENSASI.docx:
// halaman 1 = surat dispensasi; halaman 2 = lampiran NO/NAMA/KELAS.
// ============================================================
const DISPENSASI_SHEET_NAME = 'Dispensasi';
const DISPENSASI_HEADERS = [
  'ID', 'Tanggal Buat', 'Dasar Surat', 'Kegiatan', 'Hari',
  'Tanggal Kegiatan', 'Waktu', 'Tempat', 'Perihal',
  'Nama Siswa', 'Kelas', 'Dibuat Oleh', 'Word URL'
];

function getDispensasiSheet_() {
  const ss = getOsisDataSpreadsheet_();
  let sheet = ss.getSheetByName(DISPENSASI_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(DISPENSASI_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DISPENSASI_HEADERS.length).setValues([DISPENSASI_HEADERS]);
  } else {
    const current = sheet.getRange(1, 1, 1, DISPENSASI_HEADERS.length).getDisplayValues()[0];
    const same = DISPENSASI_HEADERS.every((h, i) => current[i] === h);
    if (!same) sheet.getRange(1, 1, 1, DISPENSASI_HEADERS.length).setValues([DISPENSASI_HEADERS]);
  }
  return sheet;
}

function getUsersForDispensasi() {
  try {
    const sheet = getPengurusSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    const lastColumn = Math.max(sheet.getLastColumn(), 8);
    const data = sheet.getRange(2, 1, lastRow - 1, lastColumn).getDisplayValues();
    const result = [];
    const seen = {};
    data.forEach((row, i) => {
      const nama = String(row[1] || '').replace(/\u00A0/g, ' ').trim();
      const jabatan = String(row[3] || '').replace(/\u00A0/g, ' ').trim();
      const kelas = String(row[7] || '').replace(/\u00A0/g, ' ').trim();
      if (!nama) return;
      const key = nama.toLowerCase();
      if (seen[key]) return;
      seen[key] = true;
      result.push({
        id: 'ROW-' + (i + 2),
        nama: nama,
        jabatan: jabatan || '-',
        kelas: kelas || '-'
      });
    });
    return result;
  } catch (err) {
    throw new Error('Gagal membaca siswa dari Pengurus kolom B dan kelas kolom H: ' + err.message);
  }
}

function normalizeDispensasiSiswa_(items) {
  if (!Array.isArray(items)) return [];
  return items.map(item => ({
    id: String(item && item.id || '').trim(),
    nama: String(item && item.nama || item || '').replace(/\u00A0/g, ' ').trim(),
    kelas: String(item && item.kelas || '').replace(/\u00A0/g, ' ').trim()
  })).filter(x => x.nama);
}

function formatDispensasiTanggal_(value) {
  if (!value) return '';
  const s = String(value).trim();
  const d = new Date(s + 'T00:00:00');
  if (isNaN(d.getTime())) return s;
  const bulan = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  return Utilities.formatDate(d, tz, 'dd') + ' ' + bulan[Number(Utilities.formatDate(d, tz, 'M')) - 1] + ' ' + Utilities.formatDate(d, tz, 'yyyy');
}

function formatDispensasiHari_(value, tanggal) {
  const explicit = String(value || '').trim();
  if (explicit) return explicit;
  if (!tanggal) return '';
  const d = new Date(String(tanggal) + 'T00:00:00');
  if (isNaN(d.getTime())) return '';
  return ['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'][d.getDay()];
}

function escapeHtmlDispensasi_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Membuat surat dispensasi secara mandiri dalam HTML yang kompatibel
 * dengan Microsoft Word. Tidak membuka Google Docs dan tidak memakai
 * DocumentApp.openById().
 */
function buildDispensasiDocumentHtml_(data) {
  const siswa = Array.isArray(data.siswa) ? data.siswa : [];
  const jumlah = siswa.length;

  /*
   * PRINT LAYOUT FINAL
   * - F4/Folio portrait 215 x 330 mm.
   * - Area isi memakai lebar yang sama dari kop sampai tabel.
   * - Halaman lampiran dihitung dari tinggi fisik halaman, bukan jumlah baris tetap.
   * - Setiap halaman tabel diisi sampai mendekati batas bawah yang aman.
   * - Baris tidak dipotong; bila tidak muat, seluruh baris pindah ke halaman berikutnya.
   */
  const PAGE_W_MM = 215;
  const PAGE_H_MM = 330;
  const MARGIN_TOP_MM = 10;
  const MARGIN_RIGHT_MM = 25.4;
  const MARGIN_BOTTOM_MM = 25.4;
  const MARGIN_LEFT_MM = 25.4;
  const CONTENT_W_MM = PAGE_W_MM - MARGIN_LEFT_MM - MARGIN_RIGHT_MM;
  const CONTENT_H_MM = PAGE_H_MM - MARGIN_TOP_MM - MARGIN_BOTTOM_MM;

  // BARIS TABEL DIBUAT SEPADAT MUNGKIN.
  // Jangan memberi tinggi tetap pada baris nama karena browser akan
  // meregangkan baris dan menghasilkan jarak kosong seperti pada gambar.
  // Nilai ini hanya dipakai untuk menghitung kapasitas halaman, bukan
  // sebagai tinggi fisik <tr>. Tinggi fisik mengikuti isi + padding; tinggi minimum baris dipaksa 0 agar tidak ada ruang kosong.
  const rowHeightMm = 4.2;
  const headerHeightMm = 6;
  const firstLampiranHeaderMm = 24;
  const signatureReserveMm = 38;

  // Kapasitas hanya digunakan untuk menentukan chunk awal.
  // Tinggi aktual setiap baris kemudian diregangkan agar tabel mengisi halaman.
  const firstAvailableMm = CONTENT_H_MM - firstLampiranHeaderMm - headerHeightMm;
  const continuationAvailableMm = CONTENT_H_MM - headerHeightMm;
  const lastAvailableMm = continuationAvailableMm - signatureReserveMm;
  const firstCapacity = Math.max(1, Math.floor(firstAvailableMm / rowHeightMm));
  const normalCapacity = Math.max(1, Math.floor(continuationAvailableMm / rowHeightMm));
  const lastCapacity = Math.max(1, Math.floor(lastAvailableMm / rowHeightMm));

  function makeChunks_(items) {
    if (!items.length) return [[]];
    if (items.length <= firstCapacity) return [items.slice()];

    // Cari jumlah halaman minimum yang tetap menyediakan ruang tanda tangan
    // pada halaman terakhir. Halaman tengah menggunakan kapasitas normal.
    let pages = 2;
    while (items.length > firstCapacity + Math.max(0, pages - 2) * normalCapacity + lastCapacity) {
      pages++;
    }

    const result = [];
    let offset = 0;
    for (let p = 0; p < pages; p++) {
      const isFirst = p === 0;
      const isLast = p === pages - 1;
      const cap = isFirst ? firstCapacity : (isLast ? lastCapacity : normalCapacity);
      const pagesRemaining = pages - p;
      const minRest = Math.max(0, pagesRemaining - 1);
      const maxTake = Math.min(cap, items.length - offset - minRest);
      const remaining = items.length - offset;
      // Sebarkan data seimbang agar tidak ada halaman yang terlalu kosong.
      const balanced = Math.ceil(remaining / pagesRemaining);
      const take = Math.max(1, Math.min(maxTake, balanced));
      result.push(items.slice(offset, offset + take));
      offset += take;
    }
    if (offset < items.length) result.push(items.slice(offset));
    return result;
  }

  const chunks = makeChunks_(siswa);
  const tableFont = jumlah > 80 ? '8.4pt' : (jumlah > 55 ? '8.8pt' : '9.2pt');
  const cellPad = '0.35mm 1.2mm';

  function makeRows_(items, offset, actualRowHeightMm) {
    return items.map((x, localIndex) => {
      const no = offset + localIndex + 1;
      return '<tr>' +
        '<td class="no">' + no + '</td>' +
        '<td class="nama">' + escapeHtmlDispensasi_(x.nama) + '</td>' +
        '<td class="kelas">' + escapeHtmlDispensasi_(x.kelas || '-') + '</td>' +
      '</tr>';
    }).join('');
  }

  const KOP_SURAT_ID = '1erXsZKmAZBiYovn-Z3lbuoh5i6usjrRX';
  const KOP_SURAT_URL = 'https://drive.google.com/thumbnail?id=' + KOP_SURAT_ID + '&sz=w2000';
  let KOP_SURAT_SRC = KOP_SURAT_URL;
  try {
    const kopBlob = DriveApp.getFileById(KOP_SURAT_ID).getBlob();
    const mime = kopBlob.getContentType() || 'image/png';
    KOP_SURAT_SRC = 'data:' + mime + ';base64,' + Utilities.base64Encode(kopBlob.getBytes());
  } catch (e) {}

  const css =
    '@page{size:215mm 330mm;margin:0;}'+
    '*{box-sizing:border-box;}' +
    'html,body{margin:0;padding:0;background:#fff;color:#000;}' +
    'body{font-family:"Times New Roman",Times,serif;font-size:11pt;line-height:1.24;}' +
    '.page{width:215mm;height:330mm;position:relative;margin:0 auto;padding:' + MARGIN_TOP_MM + 'mm ' + MARGIN_RIGHT_MM + 'mm ' + MARGIN_BOTTOM_MM + 'mm ' + MARGIN_LEFT_MM + 'mm;background:#fff;overflow:hidden;page-break-after:always;break-after:page;}' +
    '.page:last-child{page-break-after:auto;break-after:auto;}' +

    /* KOP dan isi memakai lebar yang sama. Tidak ada margin kiri/kanan berbeda. */
    '.kop-wrap{width:100%;height:39mm;overflow:hidden;margin:0 0 4mm 0;text-align:center;}' +
    '.kop-img{display:block;width:100%;height:39mm;object-fit:fill;object-position:center top;margin:0;}' +

    'table.meta{border-collapse:collapse;width:100%;table-layout:fixed;margin:0;}' +
    'table.meta td{padding:.75mm 0;vertical-align:top;}' +
    '.label{width:31mm;white-space:nowrap;font-weight:400;}' +
    '.colon{width:5mm;text-align:center;white-space:nowrap;}' +
    '.value{width:auto;}' +
    '.kepada{margin-top:4mm;line-height:1.3;}' +
    '.kepada .title,.dasar .title{font-weight:700;}' +
    '.dasar{margin-top:4mm;line-height:1.3;}' +
    '.dasar-value{margin-top:1mm;white-space:pre-line;}' +
    '.body-text{text-align:justify;margin-top:4mm;line-height:1.32;}' +
    '.detail{margin-top:1mm;}' +
    '.detail td{padding:.65mm 0;}' +
    '.closing{margin-top:4mm;text-align:justify;line-height:1.32;}' +
    '.signature{width:44%;margin-left:56%;margin-top:10mm;line-height:1.3;}' +
    '.signature .space{height:14mm;}' +
    '.signature .name,.footer-sign .name{font-weight:700;text-decoration:underline;white-space:nowrap;}' +

    '.lampiran-head{border-collapse:collapse;width:100%;table-layout:fixed;line-height:1.3;font-size:10.5pt;font-weight:700;margin:0;}' +
    '.lampiran-head td{padding:.45mm 0;vertical-align:top;}' +
    '.lampiran-title{text-align:center;font-weight:700;font-size:12pt;margin:4mm 0 3mm;}' +
    '.table-wrap{width:100%;height:auto;}' +
    'table.daftar{border-collapse:collapse;width:100%;table-layout:fixed;font-size:' + tableFont + ';}' +
    'table.daftar{break-inside:auto;page-break-inside:auto;}' +
    'table.daftar thead{display:table-header-group;}' +
    'table.daftar tbody{display:table-row-group;}' +
    'table.daftar tr{break-inside:avoid;page-break-inside:avoid;}' +
    'table.daftar th,table.daftar td{border:1px solid #444;padding:' + cellPad + ';vertical-align:middle;line-height:1.0;height:0!important;min-height:0!important;}' +
    'table.daftar tr{height:0!important;min-height:0!important;}' +
    'table.daftar th{font-weight:700;text-align:center;height:' + headerHeightMm + 'mm!important;min-height:0!important;padding-top:.6mm;padding-bottom:.6mm;line-height:1.0;}' +
    'table.daftar .no{width:10%;text-align:center;}' +
    'table.daftar .nama{width:70%;text-align:left;}' +
    'table.daftar .kelas{width:20%;text-align:center;}' +
    '.footer-sign{width:44%;margin-left:56%;margin-top:5mm;line-height:1.25;break-inside:avoid;page-break-inside:avoid;}' +
    '.footer-sign .space{height:10mm;}' +

    '@media print{' +
      'html,body{width:215mm;height:auto;background:#fff;}' +
      'body{-webkit-print-color-adjust:exact;print-color-adjust:exact;}' +
      '.page{width:215mm;height:330mm;min-height:330mm;margin:0;padding:' + MARGIN_TOP_MM + 'mm ' + MARGIN_RIGHT_MM + 'mm ' + MARGIN_BOTTOM_MM + 'mm ' + MARGIN_LEFT_MM + 'mm;overflow:hidden;}' +
      '.no-print{display:none!important;}' +
    '}' +
    '@media screen{' +
      'body{background:#e9ecef;padding:8mm 0;}' +
      '.page{box-shadow:0 0 8px rgba(0,0,0,.15);margin-bottom:8mm;}' +
    '}';

  let html = '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<title>Surat Dispensasi</title><style>' + css + '</style></head><body>';

  /* ====================== HALAMAN SURAT ====================== */
  html +=
    '<section class="page surat-page">' +
      '<div class="kop-wrap"><img class="kop-img" src="' + KOP_SURAT_SRC + '" alt="Kop Surat"></div>' +
      '<table class="meta">' +
        '<tr><td class="label">Lamp.</td><td class="colon">:</td><td class="value">1 (Satu)</td></tr>' +
        '<tr><td class="label">Hal</td><td class="colon">:</td><td class="value"><b>DISPENSASI</b></td></tr>' +
      '</table>' +
      '<div class="kepada"><div class="title">Kepada :</div><div>Yth. Bapak/Ibu Pengajar</div><div>Di</div><div>Tempat</div></div>' +
      '<div class="dasar"><div class="title">Dasar surat :</div><div class="dasar-value">' + escapeHtmlDispensasi_(data.dasarSurat) + '</div></div>' +
      '<div class="body-text">Memberikan dispensasi kepada beberapa murid (nama terlampir). Untuk mengikuti “' + escapeHtmlDispensasi_(data.kegiatan) + '” pada.</div>' +
      '<table class="meta detail">' +
        '<tr><td class="label">Hari</td><td class="colon">:</td><td class="value">' + escapeHtmlDispensasi_(data.hari) + '</td></tr>' +
        '<tr><td class="label">Tanggal</td><td class="colon">:</td><td class="value">' + escapeHtmlDispensasi_(data.tanggal) + '</td></tr>' +
        '<tr><td class="label">Waktu</td><td class="colon">:</td><td class="value">' + escapeHtmlDispensasi_(data.waktu) + '</td></tr>' +
        '<tr><td class="label">Tempat</td><td class="colon">:</td><td class="value">' + escapeHtmlDispensasi_(data.tempat) + '</td></tr>' +
      '</table>' +
      '<div class="closing">Pada tanggal tersebut, mohon presensi murid yang mewakili dinyatakan nihil.</div>' +
      '<div class="closing" style="margin-top:1mm;">Demikian atas kerjasamanya disampaikan terima kasih.</div>' +
      '<div class="signature"><div>Ditetapkan di : Kediri</div><div>Pada tanggal : ' + escapeHtmlDispensasi_(data.tanggal) + '</div><div>A.n Kepala SMK Negeri 1 Purwoasri,</div><div>Waka Bidang Kesiswaan</div><div class="space"></div><div class="name">HARIYONO, S.T</div><div>NIP. 19800714 2022211008</div></div>' +
    '</section>';

  /* ====================== LAMPIRAN / TABEL ======================
     Halaman pertama tabel mempunyai identitas lampiran. Halaman berikutnya
     langsung meneruskan tabel. Tinggi baris dihitung ulang per halaman agar
     tabel mengisi area cetak secara optimal sampai batas bawah yang aman.
  */
  let offset = 0;
  chunks.forEach(function(chunk, pageIndex) {
    const isFirst = pageIndex === 0;
    const isLast = pageIndex === chunks.length - 1;
    const available = (isFirst && isLast) ? lastAvailableMm : (isFirst ? firstAvailableMm : (isLast ? lastAvailableMm : continuationAvailableMm));
    const rowCount = Math.max(1, chunk.length);
    // TIDAK ADA STRETCHING BARIS. Baris nama harus rapat dan mengikuti
    // tinggi teks secara natural. rowHeightMm hanya untuk pembagian halaman.
    const actualRowHeight = rowHeightMm;

    html += '<section class="page lampiran-page">';
    if (isFirst) {
      html += '<table class="lampiran-head">' +
        '<tr><td class="label">Lampiran</td><td class="colon">:</td><td class="value">1 (Satu)</td></tr>' +
        '<tr><td class="label">Tanggal</td><td class="colon">:</td><td class="value">' + escapeHtmlDispensasi_(data.tanggal) + '</td></tr>' +
        '<tr><td class="label">Perihal</td><td class="colon">:</td><td class="value">' + escapeHtmlDispensasi_(data.perihal) + '</td></tr>' +
        '</table>' +
        '<div class="lampiran-title">DAFTAR NAMA SISWA</div>';
    }

    html += '<div class="table-wrap"><table class="daftar">' +
      '<colgroup><col style="width:10%"><col style="width:70%"><col style="width:20%"></colgroup>' +
      '<thead><tr style="height:' + headerHeightMm + 'mm"><th class="no">NO</th><th>NAMA</th><th class="kelas">KELAS</th></tr></thead>' +
      '<tbody>' + makeRows_(chunk, offset, actualRowHeight) + '</tbody></table></div>';

    if (isLast) {
      html += '<div class="footer-sign">' +
        '<div>Ditetapkan di : Kediri</div>' +
        '<div>Pada tanggal : ' + escapeHtmlDispensasi_(data.tanggal) + '</div>' +
        '<div>A.n Kepala SMK Negeri 1 Purwoasri,</div>' +
        '<div>Waka Bidang Kesiswaan</div>' +
        '<div class="space"></div>' +
        '<div class="name">HARIYONO, S.T</div>' +
        '<div>NIP. 19800714 2022211008</div>' +
        '</div>';
    }
    html += '</section>';
    offset += chunk.length;
  });

  html += '</body></html>';
  return html;
}

/**
 * Word dibuat sebagai HTML .doc sehingga Microsoft Word dapat membukanya
 * tanpa Google Docs/DocumentApp.
 */
function buildDispensasiWordHtml_(data) {
  // Word/Google Docs sering mengabaikan sebagian CSS modern seperti
  // break-inside, min-height:0, object-fit, serta ukuran mm pada <div>.
  // Karena itu versi Word memakai override khusus yang mempertahankan
  // struktur surat/tabel tetapi menggunakan CSS yang lebih kompatibel.
  const html = buildDispensasiDocumentHtml_(data);
  const wordCss = '<style>' +
    '@page{size:21.5cm 33cm;margin:1cm 2.54cm 2.54cm 2.54cm;mso-page-orientation:portrait;}' +
    'html,body{width:auto!important;height:auto!important;margin:0!important;padding:0!important;background:#fff!important;color:#000!important;}' +
    'body{font-family:"Times New Roman",Times,serif;font-size:11pt;line-height:1.24;mso-fareast-font-family:"Times New Roman";}' +
    '.page{width:auto!important;height:auto!important;min-height:0!important;position:relative!important;margin:0!important;padding:0!important;background:#fff!important;overflow:visible!important;page-break-after:always!important;break-after:auto!important;}' +
    '.page:last-child{page-break-after:auto!important;}' +
    '.kop-wrap{width:100%!important;height:auto!important;overflow:visible!important;margin:0 0 4mm 0!important;text-align:center!important;}' +
    '.kop-img{display:block!important;width:100%!important;height:auto!important;max-height:none!important;object-fit:fill!important;margin:0!important;}' +
    'table{mso-table-lspace:0pt;mso-table-rspace:0pt;border-collapse:collapse;}' +
    'table.meta,table.lampiran-head{width:100%!important;table-layout:fixed!important;}' +
    'table.meta td,table.lampiran-head td{padding:.75mm 0!important;vertical-align:top!important;}' +
    '.lampiran-title{margin:4mm 0 3mm!important;}' +
    '.table-wrap{width:100%!important;height:auto!important;}' +
    'table.daftar{width:100%!important;table-layout:fixed!important;border-collapse:collapse!important;font-size:9.2pt;}' +
    'table.daftar th,table.daftar td{border:1px solid #444!important;padding:.35mm 1.2mm!important;vertical-align:middle!important;line-height:1.0!important;height:auto!important;min-height:0!important;}' +
    'table.daftar tr{height:auto!important;min-height:0!important;page-break-inside:avoid!important;}' +
    'table.daftar th{height:6mm!important;font-weight:700!important;text-align:center!important;padding:.6mm 1.2mm!important;}' +
    'table.daftar .no{width:10%!important;text-align:center!important;}' +
    'table.daftar .nama{width:70%!important;text-align:left!important;}' +
    'table.daftar .kelas{width:20%!important;text-align:center!important;}' +
    '.footer-sign{width:44%!important;margin-left:56%!important;margin-top:5mm!important;line-height:1.25!important;}' +
    '.footer-sign .space{height:10mm!important;}' +
    '.no-print{display:none!important;}' +
    '</style>';
  return html.replace('</head>', wordCss + '</head>');
}

function createDispensasiWord_(data, fileName) {
  const html = buildDispensasiWordHtml_(data);
  const blob = Utilities.newBlob(html, 'application/msword', fileName + '.doc');
  const file = DriveApp.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return file;
}

function buatDispensasi(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    payload = payload || {};
    const data = {
      dasarSurat: String(payload.dasarSurat || '').trim(),
      kegiatan: String(payload.kegiatan || '').trim(),
      hari: formatDispensasiHari_(payload.hari, payload.tanggal),
      tanggal: formatDispensasiTanggal_(payload.tanggal),
      waktu: String(payload.waktu || '').trim(),
      tempat: String(payload.tempat || '').trim(),
      perihal: String(payload.perihal || '').trim(),
      siswa: normalizeDispensasiSiswa_(payload.siswa)
    };

    if (!data.dasarSurat || !data.kegiatan || !data.hari || !data.tanggal ||
        !data.waktu || !data.tempat || !data.perihal) {
      return { success: false, message: 'Dasar surat, Kegiatan, Hari, Tanggal, Waktu, Tempat, dan Perihal wajib diisi.' };
    }
    if (!data.siswa.length) return { success: false, message: 'Minimal satu siswa harus dipilih.' };

    // Sinkronisasi ulang nama + kelas dari Pengurus B/H.
    const sumber = getUsersForDispensasi();
    const map = {};
    sumber.forEach(x => map[x.nama.toLowerCase()] = x);
    data.siswa = data.siswa.map(x => map[x.nama.toLowerCase()] || null).filter(Boolean);
    if (!data.siswa.length) {
      return { success: false, message: 'Siswa yang dipilih tidak ditemukan pada Pengurus kolom B.' };
    }

    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyyMMdd-HHmmss');
    const safeKegiatan = data.kegiatan.replace(/[\\/:*?"<>|]/g, '-').slice(0, 80);
    const namaFile = 'Surat Dispensasi - ' + safeKegiatan + ' - ' + stamp;

    // Hanya membuat file Word mandiri. Tidak ada DocumentApp.openById().
    const wordFile = createDispensasiWord_(data, namaFile);

    const sheet = getDispensasiSheet_();
    const now = new Date();
    const id = 'DSP-' + now.getTime();
    sheet.appendRow([
      id, now, data.dasarSurat, data.kegiatan, data.hari, data.tanggal,
      data.waktu, data.tempat, data.perihal,
      data.siswa.map(x => x.nama).join(', '),
      data.siswa.map(x => x.kelas || '-').join(', '),
      String(payload.dibuatOleh || ''), wordFile.getUrl()
    ]);
    SpreadsheetApp.flush();

    return {
      success: true,
      id: id,
      wordUrl: wordFile.getUrl(),
      printHtml: buildDispensasiDocumentHtml_(data),
      data: data,
      jumlahSiswa: data.siswa.length
    };
  } catch (err) {
    return { success: false, message: 'Gagal membuat dispensasi: ' + (err && err.message ? err.message : err) };
  } finally {
    lock.releaseLock();
  }
}

function getRiwayatDispensasi() {
  const sheet = getDispensasiSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, DISPENSASI_HEADERS.length).getValues().map(r => ({
    id: String(r[0] || ''),
    tanggal: r[1] instanceof Date
      ? Utilities.formatDate(r[1], Session.getScriptTimeZone() || 'Asia/Jakarta', 'dd/MM/yyyy HH:mm')
      : String(r[1] || ''),
    dasarSurat: String(r[2] || ''),
    kegiatan: String(r[3] || ''),
    hari: String(r[4] || ''),
    tanggalKegiatan: String(r[5] || ''),
    waktu: String(r[6] || ''),
    tempat: String(r[7] || ''),
    perihal: String(r[8] || ''),
    namaSiswa: String(r[9] || ''),
    kelas: String(r[10] || ''),
    dibuatOleh: String(r[11] || ''),
    wordUrl: String(r[12] || '')
  })).reverse();
}

