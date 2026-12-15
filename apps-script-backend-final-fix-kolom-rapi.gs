/*
FORM TROUBLE IT - TANPA TELEGRAM

URUTAN KOLOM:
A NAMA LENGKAP
B EMAIL STAFF
C TANGGAL
D ERROR ISSUE
E Departement / Divisi
F TIMESTAMP
G KETERANGAN
H NOMER WHATSAPP
I STATUS
J NO ANTRIAN
K REQUEST ID

PENTING:
- Jalankan fungsi rapikanSheetSekarang() SATU KALI setelah memasang script ini.
- Data request yang sudah ada tidak dihapus.
*/

const SPREADSHEET_URL = 'https://docs.google.com/spreadsheets/d/1hacpKFo1J9fnB2-q17YPybrrbftTASsrgR7HcUwPoL8/edit?usp=sharing';
const SHEET_NAME = 'Sheet1';
const NOTIFICATION_EMAIL = '';

// KONFIGURASI WHATSAPP FONNTE (isi Token & 2 Nomor WA Admin di bawah ini)
const FONNTE_TOKEN = 'qkhMK4BzNh93y2aa9aua';
const ADMIN_WA_NUMBERS = [
  '6287797741817', // Nomor WA Admin 1
  '6285726433211'  // Nomor WA Admin 2
];


/* =========================================================
   GOOGLE SHEET
========================================================= */

function getSheet_() {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL);

  if (SHEET_NAME) {
    const sh = ss.getSheetByName(SHEET_NAME);
    if (sh) return sh;
  }

  return ss.getActiveSheet();
}


/* =========================================================
   RAPIIKAN SHEET
========================================================= */

function splitLegacyIssue_(rawIssue) {
  const text = clean_(rawIssue);
  if (!text) return { category: '', desc: '' };
  const sepIdx = text.indexOf(' - ');
  if (sepIdx > 0 && sepIdx <= 35) {
    return {
      category: clean_(text.slice(0, sepIdx)),
      desc: clean_(text.slice(sepIdx + 3))
    };
  }
  // Jika tidak ada pemisah "Kategori - Rincian", pertahankan data asli di ERROR ISSUE agar tidak hilang
  return { category: text, desc: '' };
}


function rapikanSheetSekarang() {
  const sh = getSheet_();
  const targetHeaders = [
    'NAMA LENGKAP',
    'EMAIL STAFF',
    'TANGGAL',
    'ERROR ISSUE',
    'Departement / Divisi',
    'TIMESTAMP',
    'KETERANGAN',
    'NOMER WHATSAPP',
    'STATUS',
    'NO ANTRIAN',
    'REQUEST ID'
  ];

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();

  if (lastRow >= 1 && lastCol >= 1) {
    const allValues = sh.getRange(1, 1, lastRow, lastCol).getValues();
    const rawHeaders = allValues[0].map(h => clean_(h).toUpperCase());

    // Kelompokkan indeks kolom berdasarkan nama header (case-insensitive)
    const colGroups = {};
    targetHeaders.forEach(h => {
      colGroups[h.toUpperCase()] = [];
    });

    rawHeaders.forEach((h, idx) => {
      if (colGroups[h]) {
        colGroups[h].push(idx);
      } else if (h === 'ERROR' || h.indexOf('ERROR ISSUE') === 0) {
        colGroups['ERROR ISSUE'].push(idx);
      } else if (
        h === 'DEPARTEMENT' ||
        h === 'DEPARTEMEN' ||
        h === 'DIVISI' ||
        h === 'DEPARTEMENT/DIVISI' ||
        h.indexOf('DEPARTEMENT / DIVISI') === 0
      ) {
        colGroups['DEPARTEMENT / DIVISI'].push(idx);
      } else if (
        h === 'NOMOR WHATSAPP' ||
        h === 'NO WHATSAPP' ||
        h === 'NO. WHATSAPP' ||
        h === 'WHATSAPP' ||
        h === 'NO WA' ||
        h === 'WA'
      ) {
        colGroups['NOMER WHATSAPP'].push(idx);
      } else if (h === 'NO. ANTRIAN' || h === 'NOMOR ANTRIAN') {
        colGroups['NO ANTRIAN'].push(idx);
      } else if (h === 'REQUEST_ID' || h === 'REQUESTID') {
        colGroups['REQUEST ID'].push(idx);
      }
    });

    const hasDeptCol = colGroups['DEPARTEMENT / DIVISI'].length > 0;

    // Bersihkan kolom berlebih dulu agar tidak bentrok dengan header Tabel Google Sheets
    if (lastCol > 11) {
      try {
        sh.getRange(1, 12, lastRow, lastCol - 11).clearContent();
      } catch (_) {}
      try {
        sh.deleteColumns(12, lastCol - 11);
      } catch (_) {}
    }

    // Susun ulang agar rapi A-K (ERROR ISSUE di D, Departement / Divisi di E sebelah kanannya)
    if (lastRow >= 2) {
      const cleanedRows = [];
      for (let r = 1; r < allValues.length; r++) {
        const row = allValues[r];
        const hasAnyValue = row.some(cell => clean_(cell) !== '');
        if (!hasAnyValue) continue;

        const firstFromGroup = headerKey => {
          const indices = colGroups[headerKey.toUpperCase()] || [];
          for (let k = 0; k < indices.length; k++) {
            const val = row[indices[k]];
            if (clean_(val) !== '') return val;
          }
          return '';
        };

        let legacySplit = null;
        if (!hasDeptCol) {
          legacySplit = splitLegacyIssue_(firstFromGroup('ERROR ISSUE'));
        }

        const newRow = targetHeaders.map((header, fallbackIdx) => {
          const key = header.toUpperCase();

          if (!hasDeptCol) {
            if (key === 'DEPARTEMENT / DIVISI') {
              return clean_(firstFromGroup('KETERANGAN'));
            }
            if (key === 'ERROR ISSUE') {
              return legacySplit.category;
            }
            if (key === 'KETERANGAN') {
              return legacySplit.desc;
            }
          }

          const indices = colGroups[key];
          if (indices && indices.length > 0) {
            if (key === 'STATUS') {
              for (let k = 0; k < indices.length; k++) {
                const norm = normalizeStatus_(row[indices[k]]);
                if (norm) return norm;
              }
              return 'Menunggu';
            }

            const val = firstFromGroup(key);
            if (clean_(val) !== '') {
              if (key === 'NOMER WHATSAPP') return clean_(val);
              if (key === 'TIMESTAMP') return formatTimeOnly_(val, Session.getScriptTimeZone() || 'Asia/Jakarta');
              return val;
            }
            return '';
          }

          if (key === 'NOMER WHATSAPP' || key === 'DEPARTEMENT / DIVISI') {
            return '';
          }

          const fallbackVal = fallbackIdx < row.length ? row[fallbackIdx] : '';
          if (key === 'STATUS') {
            return normalizeStatus_(fallbackVal) || 'Menunggu';
          }
          return fallbackVal;
        });

        cleanedRows.push(newRow);
      }

      sh.getRange(2, 1, lastRow - 1, Math.min(lastCol, 11)).clearContent();
      sh.getRange(1, 1, 1, 11).setValues([targetHeaders]);
      if (cleanedRows.length > 0) {
        sh.getRange(2, 1, cleanedRows.length, 11).setValues(cleanedRows);
      }
    } else {
      sh.getRange(1, 1, 1, 11).setValues([targetHeaders]);
    }
  } else {
    sh.getRange(1, 1, 1, 11).setValues([targetHeaders]);
  }

  // Format (lewati kolom bertipe khusus seperti Dropdown / Date agar tidak error)
  const formats = [
    ['C:C', 'yyyy-mm-dd'],
    ['F:F', '@'],
    ['H:H', '@'],
    ['I:I', '@'],
    ['J:J', '@'],
    ['K:K', '@']
  ];
  formats.forEach(([rangeA1, fmt]) => {
    try {
      sh.getRange(rangeA1).setNumberFormat(fmt);
    } catch (_) {}
  });

  try {
    sh.setFrozenRows(1);
  } catch (_) {}

  // Lebar kolom A-K
  sh.setColumnWidth(1, 180);
  sh.setColumnWidth(2, 210);
  sh.setColumnWidth(3, 120);
  sh.setColumnWidth(4, 190);
  sh.setColumnWidth(5, 180);
  sh.setColumnWidth(6, 170);
  sh.setColumnWidth(7, 420);
  sh.setColumnWidth(8, 160);
  sh.setColumnWidth(9, 120);
  sh.setColumnWidth(10, 160);
  sh.setColumnWidth(11, 270);

  return 'Selesai: kolom A-K dirapikan (STATUS di I kiri, NO ANTRIAN di J kanan STATUS).';
}


function pindahkanRequestIdKeNoAntrian() {
  const sh = getSheet_();
  const maxRow = Math.min(31, sh.getLastRow());
  if (maxRow < 2) {
    return 'Tidak ada data pada baris 2-31.';
  }

  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => clean_(h).toUpperCase());
  const colAntrian = headers.indexOf('NO ANTRIAN') + 1;
  const colReqId = headers.indexOf('REQUEST ID') + 1;

  if (!colAntrian || !colReqId) {
    throw new Error('Kolom NO ANTRIAN atau REQUEST ID tidak ditemukan.');
  }

  const rowCount = maxRow - 1;
  const antrianVals = sh.getRange(2, colAntrian, rowCount, 1).getValues();
  const reqIdVals = sh.getRange(2, colReqId, rowCount, 1).getValues();
  let moved = 0;

  for (let i = 0; i < rowCount; i++) {
    const noAntrian = clean_(antrianVals[i][0]);
    const requestId = clean_(reqIdVals[i][0]);

    if (!noAntrian && requestId) {
      antrianVals[i][0] = requestId;
      reqIdVals[i][0] = '';
      moved++;
    }
  }

  sh.getRange(2, colAntrian, rowCount, 1).setValues(antrianVals);
  sh.getRange(2, colReqId, rowCount, 1).setValues(reqIdVals);
  return 'Selesai: ' + moved + ' baris dipindahkan dari REQUEST ID ke NO ANTRIAN (baris 2-' + maxRow + ').';
}


function isiDepartementBaris2Sampai31() {
  const sh = getSheet_();
  const lastCol = Math.max(11, sh.getLastColumn());
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => clean_(h).toUpperCase());
  let colDept = headers.indexOf('DEPARTEMENT / DIVISI') + 1;

  if (!colDept) {
    colDept = 5; // Default kolom E
  }

  const dataBaris2Sampai31 = [
    ['IT'],                                // Baris 2
    ['MARKOM ( MARKETING KOMERSIAL )'],    // Baris 3
    ['KEUANGAN'],                          // Baris 4
    ['ADMIN FASILITAS GALANGAN'],          // Baris 5
    ['ADMIN FASILITAS GALANGAN'],          // Baris 6
    ['SECURITY'],                          // Baris 7
    ['PRODUKSI'],                          // Baris 8
    ['CREATIV'],                           // Baris 9
    ['DOCUMENT CONTROL ( DC )'],           // Baris 10
    ['MARKOM ( MARKETING KOMERSIAL )'],    // Baris 11
    ['HR'],                                // Baris 12
    ['IT'],                                // Baris 13
    ['HSSE'],                              // Baris 14
    ['DOCUMENT CONTROL ( DC )'],           // Baris 15
    ['HSSE'],                              // Baris 16
    ['DOCUMENT CONTROL ( DC )'],           // Baris 17
    ['HSSE'],                              // Baris 18
    ['KEUANGAN'],                          // Baris 19
    ['SCM'],                               // Baris 20
    ['ADMIN FASILITAS GALANGAN'],          // Baris 21
    ['KEUANGAN'],                          // Baris 22
    ['SECURITY'],                          // Baris 23
    ['HR'],                                // Baris 24
    ['KEUANGAN'],                          // Baris 25
    ['IT'],                                // Baris 26
    ['HSSE'],                              // Baris 27
    ['KEUANGAN'],                          // Baris 28
    ['IT'],                                // Baris 29
    ['HR'],                                // Baris 30
    ['HR']                                 // Baris 31
  ];

  const targetRange = sh.getRange(2, colDept, dataBaris2Sampai31.length, 1);
  targetRange.clearContent();
  targetRange.setValues(dataBaris2Sampai31);

  return 'Selesai: kolom Departement / Divisi baris 2-31 telah diganti (' + dataBaris2Sampai31.length + ' baris).';
}


/* =========================================================
   GET / TEST WEB APP
========================================================= */

function doGet(e) {

  const params = e && e.parameter ? e.parameter : {};
  const action = params.action || '';
  const callback = params.callback || '';

  // Test koneksi Google Sheet
  if (action === 'test') {

    try {

      const sh = getSheet_();

      return json_({
        result: 'success',
        message: 'Google Sheets terhubung',
        spreadsheet: sh.getParent().getName(),
        sheet: sh.getName()
      }, callback);

    } catch (err) {

      return json_({
        result: 'error',
        error: err.message
      }, callback);

    }
  }


  // Ambil semua data untuk halaman Admin
  if (action === 'list') {

    try {
      return json_(listRequests_(), callback);
    } catch (err) {
      return json_({
        result: 'error',
        error: err.message
      }, callback);
    }

  }


  // Update status via GET (mendukung JSONP / fallback)
  if (action === 'updateStatus') {

    try {
      return json_(
        updateRequestStatus_(
          params.requestId,
          params.rowNumber,
          params.status
        ),
        callback
      );
    } catch (err) {
      return json_({
        result: 'error',
        error: err.message
      }, callback);
    }

  }


  // Validasi nomor WhatsApp asli via Fonnte
  if (action === 'validateWa') {

    try {
      return json_(validateWhatsAppFonnte_(params.whatsapp), callback);
    } catch (err) {
      return json_({
        result: 'error',
        valid: false,
        registered: false,
        error: err.message
      }, callback);
    }

  }


  // Cek status request
  if (action === 'status') {

    const requestId = params.requestId;

    if (!requestId) {
      return json_({
        result: 'error',
        error: 'Request ID kosong'
      }, callback);
    }

    return json_(findRequest_(requestId), callback);
  }


  return ContentService
    .createTextOutput('FORM TROUBLE IT AKTIF')
    .setMimeType(ContentService.MimeType.TEXT);
}


/* =========================================================
   POST REQUEST TROUBLE IT
========================================================= */

function doPost(e) {

  const lock = LockService.getScriptLock();

  try {

    lock.waitLock(30000);

    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Data form kosong');
    }

    const data = JSON.parse(e.postData.contents);

    if (clean_(data.action) === 'updateStatus') {
      lock.releaseLock();
      return json_(
        updateRequestStatus_(
          data.requestId,
          data.rowNumber,
          data.status
        )
      );
    }


    // Ambil data
    const nama = clean_(data.nama);
    const email = clean_(data.email);

    const whatsapp = clean_(
      data.whatsapp ||
      data.nomerWhatsapp ||
      data.nomorWhatsapp ||
      data.noWa ||
      data.wa
    );

    const divisi = clean_(
      data.divisi ||
      data.departemen ||
      data.department
    );

    const kategori = clean_(
      data.kategori ||
      data.category
    );

    const deskripsi = clean_(
      data.deskripsi ||
      data.deskripsiKendala ||
      data.errorIssue
    );


    const tanggalInput = clean_(data.tanggal);

    // Validasi ketat seluruh input
    validateNama_(nama);
    validateEmailStrict_(email);
    if (tanggalInput) {
      validateTanggal_(tanggalInput);
    }
    validateWhatsAppFormat_(whatsapp);
    validateDivisi_(divisi);
    validateKategori_(kategori);
    validateDeskripsi_(deskripsi);

    const waCheck = validateWhatsAppFonnte_(whatsapp);
    if (!waCheck.valid) {
      throw new Error(waCheck.error || 'Nomer Whatsapp tidak terdaftar atau tidak aktif di WhatsApp.');
    }


    const sh = getSheet_();


    // Pastikan header tetap A-K jika sheet masih kosong
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, 11).setValues([[
        'NAMA LENGKAP',
        'EMAIL STAFF',
        'TANGGAL',
        'ERROR ISSUE',
        'Departement / Divisi',
        'TIMESTAMP',
        'KETERANGAN',
        'NOMER WHATSAPP',
        'STATUS',
        'NO ANTRIAN',
        'REQUEST ID'
      ]]);
    }


    // Data request
    const now = new Date();
    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const rawJamKirim = clean_(data.jamKirim);
    const jamTimestamp = /^([01]\d|2[0-3]):[0-5]\d:[0-5]\d$/.test(rawJamKirim)
      ? rawJamKirim
      : Utilities.formatDate(now, tz, 'HH:mm:ss');

    const nomorAntrian = buatNomorAntrian_();

    const requestId =
      clean_(data.requestId) ||
      Utilities.getUuid();


    // Simpan ke Spreadsheet
    sh.appendRow([
      nama,           // A: NAMA LENGKAP
      email,          // B: EMAIL STAFF
      now,            // C: TANGGAL (otomatis tanggal/bulan/tahun)
      kategori,       // D: ERROR ISSUE
      divisi,         // E: Departement / Divisi
      jamTimestamp,   // F: TIMESTAMP (jam saja HH:mm:ss)
      deskripsi,      // G: KETERANGAN (Rincian Kendala)
      whatsapp,       // H: NOMER WHATSAPP
      'Menunggu',     // I: STATUS
      nomorAntrian,   // J: NO ANTRIAN
      requestId       // K: REQUEST ID
    ]);

    try {
      const lastInsertedRow = sh.getLastRow();
      sh.getRange(lastInsertedRow, 6).setNumberFormat('@').setValue(jamTimestamp);
      sh.getRange(lastInsertedRow, 8).setNumberFormat('@').setValue(whatsapp);
    } catch (_) {}


    // Cache status
    CacheService
      .getScriptCache()
      .put(
        'request_' + requestId,
        JSON.stringify({
          queueNumber: nomorAntrian,
          status: 'Menunggu'
        }),
        21600
      );


    // Email staff
    try {

      sendStaffEmail_(
        email,
        nama,
        nomorAntrian,
        requestId,
        divisi,
        kategori,
        deskripsi
      );

    } catch (err) {

      console.error(
        'Email staff gagal: ' +
        err.message
      );

    }


    // Email admin jika diaktifkan
    if (NOTIFICATION_EMAIL) {

      try {

        sendAdminEmail_(
          NOTIFICATION_EMAIL,
          nama,
          email,
          nomorAntrian,
          requestId,
          divisi,
          kategori,
          deskripsi
        );

      } catch (err) {

        console.error(
          'Email admin gagal: ' +
          err.message
        );

      }
    }


    // Notifikasi WhatsApp ke Kedua Admin via Fonnte
    try {

      sendAdminWhatsAppFonnte_(
        nama,
        email,
        nomorAntrian,
        requestId,
        divisi,
        kategori,
        deskripsi,
        clean_(data.tanggal),
        whatsapp
      );

    } catch (err) {

      console.error(
        'WA Fonnte gagal: ' +
        err.message
      );

    }


    // Response
    return json_({

      result: 'success',

      requestId: requestId,

      queueNumber: nomorAntrian,

      status: 'Menunggu'

    });


  } catch (err) {

    return json_({

      result: 'error',

      error: err.message

    });


  } finally {

    try {
      lock.releaseLock();
    } catch (_) {}

  }
}


/* =========================================================
   NOMOR ANTRIAN
========================================================= */

function buatNomorAntrian_() {

  const props =
    PropertiesService.getScriptProperties();

  const tz =
    Session.getScriptTimeZone() ||
    'Asia/Jakarta';

  const tanggal =
    Utilities.formatDate(
      new Date(),
      tz,
      'yyyyMMdd'
    );

  const key =
    'ANTRIAN_' + tanggal;


  let nomor =
    Number(
      props.getProperty(key) || 0
    ) + 1;


  props.setProperty(
    key,
    String(nomor)
  );


  return (
    'IT-' +
    tanggal +
    '-' +
    String(nomor).padStart(3, '0')
  );
}


/* =========================================================
   EMAIL STAFF
========================================================= */

function sendStaffEmail_(
  email,
  nama,
  nomor,
  requestId,
  divisi,
  kategori,
  deskripsi
) {

  GmailApp.sendEmail(

    email,

    'Request IT berhasil diterima - ' +
    nomor,

    'Request IT diterima. No. Antrian: ' +
    nomor +
    '. Status: Menunggu.',

    {

      name: 'IT Support',

      htmlBody:

        '<h2>Request IT berhasil diterima</h2>' +

        '<p>Halo <b>' +
        escapeHtml_(nama) +
        '</b>,</p>' +

        '<p>Request Trouble IT kamu sudah berhasil diterima.</p>' +

        '<h2>NO ANTRIANMU<br>' +
        escapeHtml_(nomor) +
        '</h2>' +

        '<p><b>Status:</b> Menunggu</p>' +

        '<p><b>Departement:</b> ' +
        escapeHtml_(divisi || '-') +
        '</p>' +

        '<p><b>Kategori:</b> ' +
        escapeHtml_(kategori || '-') +
        '</p>' +

        '<p><b>Kendala:</b><br>' +
        escapeHtml_(deskripsi)
          .replace(/\n/g, '<br>') +
        '</p>' +

        '<p><b>Request ID:</b> ' +
        escapeHtml_(requestId) +
        '</p>'

    }

  );
}


/* =========================================================
   EMAIL ADMIN
========================================================= */

function sendAdminEmail_(
  to,
  nama,
  email,
  nomor,
  requestId,
  divisi,
  kategori,
  deskripsi
) {

  GmailApp.sendEmail(

    to,

    'Request IT Baru - ' +
    nomor,

    'Request IT baru: ' +
    nomor,

    {

      name: 'IT Support',

      htmlBody:

        '<h2>Request Trouble IT Baru</h2>' +

        '<p><b>No. Antrian:</b> ' +
        escapeHtml_(nomor) +
        '</p>' +

        '<p><b>Nama:</b> ' +
        escapeHtml_(nama) +
        '</p>' +

        '<p><b>Email:</b> ' +
        escapeHtml_(email) +
        '</p>' +

        '<p><b>Departement:</b> ' +
        escapeHtml_(divisi || '-') +
        '</p>' +

        '<p><b>Kategori:</b> ' +
        escapeHtml_(kategori || '-') +
        '</p>' +

        '<p><b>Kendala:</b><br>' +
        escapeHtml_(deskripsi)
          .replace(/\n/g, '<br>') +
        '</p>' +

        '<p><b>Request ID:</b> ' +
        escapeHtml_(requestId) +
        '</p>'

    }

  );
}


/* =========================================================
   WHATSAPP FONNTE ADMIN
========================================================= */

function normalizeWaNumber_(num) {

  let digits = clean_(num).replace(/[^\d]/g, '');
  if (!digits) return '';
  if (digits.startsWith('0')) {
    digits = '62' + digits.slice(1);
  }
  return digits;

}


function validateWhatsAppFormat_(rawWa) {

  const raw = clean_(rawWa);
  if (!raw) {
    throw new Error('Nomer Whatsapp belum diisi.');
  }

  if (/[^\d+\-\s]/.test(raw)) {
    throw new Error('Nomer Whatsapp hanya boleh berisi angka.');
  }

  const normalized = normalizeWaNumber_(raw);
  if (!normalized.startsWith('628')) {
    throw new Error('Nomer Whatsapp harus nomor HP Indonesia yang diawali 08 atau 628.');
  }

  if (normalized.length < 11 || normalized.length > 15) {
    throw new Error('Panjang Nomer Whatsapp harus 10-14 digit (format 08...).');
  }

  const validPrefix = /^628(1[1-9]|2[1-3]|3[1-8]|5[1-9]|7[7-8]|8[1-9]|9[5-9])/;
  if (!validPrefix.test(normalized)) {
    throw new Error('Prefix operator Nomer Whatsapp tidak valid.');
  }

  const localPart = normalized.slice(2); // 8xxxxxxxxx
  if (/(.)\1{5,}/.test(localPart)) {
    throw new Error('Nomer Whatsapp tidak valid (terlalu banyak angka berulang).');
  }

  const seqPatterns = ['0123456', '1234567', '2345678', '3456789', '9876543', '8765432', '7654321', '6543210'];
  for (let i = 0; i < seqPatterns.length; i++) {
    if (localPart.indexOf(seqPatterns[i]) !== -1) {
      throw new Error('Nomer Whatsapp tidak valid (pola angka berurutan).');
    }
  }

  return normalized;

}


function validateWhatsAppFonnte_(rawWa) {

  const normalized = validateWhatsAppFormat_(rawWa);
  const cfg = getFonnteConfig_();

  if (!cfg.token) {
    return {
      result: 'success',
      valid: false,
      registered: false,
      checked: false,
      normalized: normalized,
      error: 'Token Fonnte belum dikonfigurasi di backend.'
    };
  }

  const response = UrlFetchApp.fetch('https://api.fonnte.com/validate', {
    method: 'post',
    headers: {
      Authorization: cfg.token
    },
    payload: {
      target: normalized,
      countryCode: '62'
    },
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  const body = response.getContentText();

  if (code >= 400) {
    return {
      result: 'success',
      valid: false,
      registered: false,
      checked: false,
      normalized: normalized,
      error: 'Gagal menghubungi server validasi WhatsApp (HTTP ' + code + ').'
    };
  }

  let parsed;
  try {
    parsed = JSON.parse(body);
  } catch (_) {
    return {
      result: 'success',
      valid: false,
      registered: false,
      checked: false,
      normalized: normalized,
      error: 'Respon validasi WhatsApp dari Fonnte tidak valid.'
    };
  }

  if (!parsed || parsed.status === false) {
    return {
      result: 'success',
      valid: false,
      registered: false,
      checked: false,
      normalized: normalized,
      error: (parsed && parsed.reason) ? parsed.reason : 'Device Fonnte tidak aktif untuk validasi WhatsApp.'
    };
  }

  const regList = Array.isArray(parsed.registered)
    ? parsed.registered.map(item => normalizeWaNumber_(item))
    : [];

  const isRegistered = regList.indexOf(normalized) !== -1;

  return {
    result: 'success',
    valid: isRegistered,
    registered: isRegistered,
    checked: true,
    normalized: normalized,
    error: isRegistered ? '' : 'Nomor tidak terdaftar / tidak aktif di WhatsApp. Gunakan nomor WA asli.'
  };

}


function getFonnteConfig_() {

  const props = PropertiesService.getScriptProperties();
  const token = clean_(FONNTE_TOKEN) || clean_(props.getProperty('FONNTE_TOKEN'));

  let rawNumbers = Array.isArray(ADMIN_WA_NUMBERS) ? ADMIN_WA_NUMBERS.slice() : [];
  const propNumbers = clean_(props.getProperty('ADMIN_WA_NUMBERS'));
  if (propNumbers) {
    rawNumbers = rawNumbers.concat(propNumbers.split(','));
  }

  const targets = [];
  rawNumbers.forEach(num => {
    const normalized = normalizeWaNumber_(num);
    if (normalized && targets.indexOf(normalized) === -1) {
      targets.push(normalized);
    }
  });

  return { token, targets };

}


function shortenUrl_(longUrl) {

  try {
    const res = UrlFetchApp.fetch(
      'https://tinyurl.com/api-create.php?url=' + encodeURIComponent(longUrl),
      { muteHttpExceptions: true }
    );
    if (res.getResponseCode() === 200) {
      const shortUrl = clean_(res.getContentText());
      if (shortUrl.indexOf('https://tinyurl.com/') === 0 || shortUrl.indexOf('http://tinyurl.com/') === 0) {
        return shortUrl.replace(/^http:\/\//, 'https://');
      }
    }
  } catch (err) {
    console.warn('Shorten URL gagal, pakai URL asli: ' + err.message);
  }

  return longUrl;

}


function sendAdminWhatsAppFonnte_(
  nama,
  email,
  nomor,
  requestId,
  divisi,
  kategori,
  deskripsi,
  tanggal,
  whatsapp
) {

  const cfg = getFonnteConfig_();
  if (!cfg.token || !cfg.targets.length) {
    return null;
  }

  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const tgl = tanggal || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const waktu = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss');
  const waNormalized = normalizeWaNumber_(whatsapp);
  const replyTemplate =
    'Halo ' + nama + ', dari Tim IT Support menindaklanjuti tiket ' + nomor +
    (kategori ? ' (' + kategori + ')' : '') +
    '. Apakah kendalanya masih terjadi dan bisa kami bantu cek sekarang?';
  const waLongLink = waNormalized
    ? 'https://wa.me/' + waNormalized + '?text=' + encodeURIComponent(replyTemplate)
    : '';
  const waLink = waLongLink ? shortenUrl_(waLongLink) : '-';

  const message =
    '🛠️ *REQUEST TROUBLE IT BARU*\n\n' +
    '*No. Antrian:* ' + nomor + '\n' +
    '*Status:* Menunggu\n' +
    '*Nama:* ' + nama + '\n' +
    '*Email:* ' + email + '\n' +
    '*Nomer Whatsapp:* ' + (whatsapp || '-') + '\n' +
    '*Balas WA User:* ' + waLink + '\n' +
    '*Tanggal:* ' + tgl + '\n' +
    '*Waktu:* ' + waktu + '\n' +
    '*Departement:* ' + (divisi || '-') + '\n' +
    '*Kategori:* ' + (kategori || '-') + '\n' +
    '*Kendala:*\n' + deskripsi + '\n\n' +
    '*Request ID:* ' + requestId;

  const response = UrlFetchApp.fetch('https://api.fonnte.com/send', {
    method: 'post',
    headers: {
      Authorization: cfg.token
    },
    payload: {
      target: cfg.targets.join(','),
      message: message,
      countryCode: '62'
    },
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  const body = response.getContentText();

  if (code >= 400) {
    throw new Error('HTTP ' + code + ': ' + body);
  }

  try {
    const parsed = JSON.parse(body);
    if (parsed && parsed.status === false) {
      throw new Error(parsed.reason || body);
    }
  } catch (e) {
    if (e instanceof SyntaxError) {
      return body;
    }
    throw e;
  }

  return body;

}


function testFonnteWA() {

  const cfg = getFonnteConfig_();
  if (!cfg.token) {
    throw new Error('FONNTE_TOKEN belum diisi.');
  }
  if (!cfg.targets.length) {
    throw new Error('ADMIN_WA_NUMBERS belum diisi.');
  }

  const res = sendAdminWhatsAppFonnte_(
    'Tes Admin',
    'tes@perusahaan.com',
    'IT-TEST-001',
    'TEST-REQ-ID',
    'IT',
    'Testing',
    'Ini pesan uji coba notifikasi WhatsApp Fonnte ke 2 Admin.',
    '',
    '081234567890'
  );

  Logger.log('Respon Fonnte: ' + res);
  return res;

}


/* =========================================================
   TEST EMAIL
========================================================= */

function authorizeAndTestEmail() {

  const to =
    Session.getEffectiveUser().getEmail();


  GmailApp.sendEmail(

    to,

    'TEST - Email Trouble IT',

    'Tes email berhasil.',

    {

      name: 'IT Support',

      htmlBody:
        '<h2>TEST - Email Trouble IT</h2>' +
        '<p>Apps Script memiliki izin email.</p>'

    }

  );
}


/* =========================================================
   CEK STATUS REQUEST
========================================================= */

function findRequest_(requestId) {

  const cache =
    CacheService
      .getScriptCache()
      .get('request_' + requestId);


  if (cache) {

    const d =
      JSON.parse(cache);


    return {

      result: 'success',

      found: true,

      requestId: requestId,

      queueNumber: d.queueNumber,

      status: d.status

    };

  }


  const values =
    getSheet_()
      .getDataRange()
      .getValues();


  for (
    let i = values.length - 1;
    i >= 1;
    i--
  ) {

    if (
      String(values[i][10]) ===
      String(requestId)
    ) {

      return {

        result: 'success',

        found: true,

        requestId: requestId,

        queueNumber: values[i][9],

        status:
          values[i][8] ||
          'Menunggu'

      };

    }

  }


  return {

    result: 'success',

    found: false

  };
}


/* =========================================================
   ADMIN: AMBIL SEMUA DATA & UPDATE STATUS
========================================================= */

function listRequests_() {

  const sh = getSheet_();
  const values = sh.getDataRange().getValues();
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const hasContent = row.some(cell => clean_(cell) !== '');
    if (!hasContent) continue;

    rows.push({
      rowNumber: i + 1,
      nama: clean_(row[0]),
      email: clean_(row[1]),
      tanggal: formatCellDate_(row[2], tz, 'yyyy-MM-dd'),
      errorIssue: clean_(row[3]),
      divisi: clean_(row[4]),
      timestamp: formatTimeOnly_(row[5], tz),
      keterangan: clean_(row[6]),
      whatsapp: clean_(row[7]),
      status: normalizeStatus_(row[8]) || 'Menunggu',
      noAntrian: clean_(row[9]),
      requestId: clean_(row[10])
    });
  }

  rows.reverse();

  return {
    result: 'success',
    total: rows.length,
    data: rows
  };
}


function updateRequestStatus_(requestId, rowNumber, status) {

  const canonicalStatus = normalizeStatus_(status);
  if (!canonicalStatus) {
    throw new Error('Status tidak valid. Gunakan "Menunggu" atau "Done".');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sh = getSheet_();
    const lastRow = sh.getLastRow();
    if (lastRow < 2) {
      throw new Error('Belum ada data request.');
    }

    let targetRow = 0;
    const cleanReqId = clean_(requestId);

    if (cleanReqId) {
      const ids = sh.getRange(2, 11, lastRow - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (clean_(ids[i][0]) === cleanReqId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (!targetRow && rowNumber) {
      const parsedRow = Number(rowNumber);
      if (parsedRow >= 2 && parsedRow <= lastRow) {
        targetRow = parsedRow;
      }
    }

    if (!targetRow) {
      throw new Error('Data request tidak ditemukan.');
    }

    sh.getRange(targetRow, 9).setValue(canonicalStatus);

    const rowQueueNumber = clean_(sh.getRange(targetRow, 10).getValue());
    const rowRequestId = clean_(sh.getRange(targetRow, 11).getValue());

    if (rowRequestId) {
      CacheService.getScriptCache().put(
        'request_' + rowRequestId,
        JSON.stringify({
          queueNumber: rowQueueNumber,
          status: canonicalStatus
        }),
        21600
      );
    }

    return {
      result: 'success',
      rowNumber: targetRow,
      requestId: rowRequestId,
      status: canonicalStatus
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}


function normalizeStatus_(v) {

  const s = clean_(v).toLowerCase();
  if (s === 'done') return 'Done';
  if (s === 'menunggu') return 'Menunggu';
  return '';

}


function formatCellDate_(value, tz, pattern) {

  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, tz, pattern);
  }
  return clean_(value);

}


function formatTimeOnly_(value, tz) {

  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, tz, 'HH:mm:ss');
  }
  const s = clean_(value);
  const match = s.match(/([01]\d|2[0-3]):[0-5]\d:[0-5]\d/);
  return match ? match[0] : s;

}


/* =========================================================
   HELPER
========================================================= */

function isGibberishText_(text) {

  const s = clean_(text).toLowerCase();
  if (!s) return true;
  if (/(.)\1{3,}/i.test(s)) return true;

  const banned = [
    'tes', 'test', 'testing', 'coba', 'percobaan', 'asdf', 'asdfg', 'asdfgh',
    'qwerty', 'qwert', 'zxcv', 'zxcvb', 'qaz', 'wsx', 'abc', 'abcd',
    'xxx', 'xxxx', 'dummy', 'fake', 'ngasal', 'bebas', 'kosong', 'none', 'null'
  ];
  if (banned.indexOf(s) !== -1) return true;

  const tokens = s.split(/\s+/).filter(Boolean);
  if (tokens.length > 0 && tokens.every(t => banned.indexOf(t) !== -1)) {
    return true;
  }

  const lettersOnly = s.replace(/[^a-zà-ÿ]/gi, '');
  if (lettersOnly.length >= 4 && !/[aiueo]/i.test(lettersOnly)) {
    return true;
  }

  return false;

}


function validateNama_(nama) {

  const v = clean_(nama);
  if (!v) throw new Error('Nama lengkap wajib diisi.');
  if (v.length < 3 || v.length > 80) {
    throw new Error('Nama lengkap harus 3-80 karakter.');
  }
  if (/[^a-zA-ZÀ-ÿ\s'.,-]/.test(v)) {
    throw new Error('Nama lengkap hanya boleh berisi huruf, spasi, titik, koma, atau tanda petik.');
  }
  const letters = v.replace(/[^a-zA-ZÀ-ÿ]/g, '');
  if (letters.length < 3) {
    throw new Error('Nama lengkap minimal mengandung 3 huruf.');
  }
  if (isGibberishText_(v)) {
    throw new Error('Masukkan nama lengkap asli yang valid.');
  }

}


function validateEmailStrict_(email) {

  const v = clean_(email).toLowerCase();
  if (!v) throw new Error('Email staff wajib diisi.');
  if (v.length > 120 || !isValidEmail_(v)) {
    throw new Error('Format email tidak valid.');
  }

  const parts = v.split('@');
  const localPart = parts[0];
  const domain = parts[1];

  if (localPart.length < 2 || /(.)\1{4,}/.test(localPart)) {
    throw new Error('Nama akun email tidak valid.');
  }

  const blockedDomains = [
    'example.com', 'test.com', 'fake.com', 'dummy.com', 'mailinator.com',
    'tempmail.com', 'yopmail.com', '10minutemail.com', 'guerrillamail.com',
    'sharklasers.com', 'trashmail.com'
  ];
  if (blockedDomains.indexOf(domain) !== -1) {
    throw new Error('Gunakan email asli, bukan email sementara atau dummy.');
  }

  const typos = {
    'gmial.com': 'gmail.com',
    'gmal.com': 'gmail.com',
    'gamil.com': 'gmail.com',
    'yaho.com': 'yahoo.com',
    'yahooo.com': 'yahoo.com',
    'outlok.com': 'outlook.com'
  };
  if (typos[domain]) {
    throw new Error('Domain email sepertinya salah ketik. Maksud Anda @' + typos[domain] + '?');
  }

}


function validateTanggal_(tanggalStr) {

  if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggalStr)) {
    throw new Error('Format tanggal tidak valid.');
  }

  const parts = tanggalStr.split('-').map(Number);
  const dt = new Date(parts[0], parts[1] - 1, parts[2]);
  if (
    dt.getFullYear() !== parts[0] ||
    dt.getMonth() !== parts[1] - 1 ||
    dt.getDate() !== parts[2]
  ) {
    throw new Error('Tanggal tidak valid.');
  }

  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  if (tanggalStr > todayStr) {
    throw new Error('Tanggal tidak boleh melebihi hari ini.');
  }

  const minDate = new Date();
  minDate.setDate(minDate.getDate() - 30);
  const minStr = Utilities.formatDate(minDate, tz, 'yyyy-MM-dd');
  if (tanggalStr < minStr) {
    throw new Error('Tanggal maksimal 30 hari terakhir.');
  }

}


function validateDivisi_(divisi) {

  const v = clean_(divisi);
  if (!v) throw new Error('Departement / Divisi wajib dipilih atau diisi.');
  if (v.length < 2 || v.length > 50) {
    throw new Error('Departement / Divisi harus 2-50 karakter.');
  }
  if (/[^a-zA-ZÀ-ÿ0-9\s&/.\-()]/.test(v)) {
    throw new Error('Departement / Divisi mengandung karakter yang tidak diizinkan.');
  }
  const letters = v.replace(/[^a-zA-ZÀ-ÿ]/g, '');
  if (letters.length < 2 || isGibberishText_(v)) {
    throw new Error('Masukkan nama Departement / Divisi yang valid.');
  }

}


function validateKategori_(kategori) {

  const v = clean_(kategori);
  if (!v) throw new Error('Kategori Issue wajib dipilih atau diisi.');
  if (v.length < 3 || v.length > 50) {
    throw new Error('Kategori Issue harus 3-50 karakter.');
  }
  if (/[^a-zA-ZÀ-ÿ0-9\s&/.\-()]/.test(v)) {
    throw new Error('Kategori Issue mengandung karakter yang tidak diizinkan.');
  }
  const letters = v.replace(/[^a-zA-ZÀ-ÿ]/g, '');
  if (letters.length < 3 || isGibberishText_(v)) {
    throw new Error('Masukkan Kategori Issue yang valid.');
  }

}


function validateDeskripsi_(deskripsi) {

  const v = clean_(deskripsi);
  if (!v) throw new Error('Rincian kendala wajib diisi.');
  if (v.length < 15 || v.length > 1000) {
    throw new Error('Rincian kendala harus 15-1000 karakter.');
  }
  const words = v.split(/\s+/).filter(w => w.length >= 2);
  if (words.length < 3) {
    throw new Error('Rincian kendala minimal berisi 3 kata agar tim IT mudah memahami masalahnya.');
  }
  const letters = v.replace(/[^a-zA-ZÀ-ÿ]/g, '');
  if (letters.length < 10 || isGibberishText_(v)) {
    throw new Error('Jelaskan rincian kendala dengan kalimat yang jelas dan bukan teks acak.');
  }

}


function clean_(v) {

  return v == null
    ? ''
    : String(v).trim();

}


function isValidEmail_(v) {

  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/
    .test(v);

}


function escapeHtml_(v) {

  return String(
    v == null ? '' : v
  )

    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');

}


function json_(data, callback) {

  const payload = JSON.stringify(data);
  const cb = clean_(callback);

  if (cb && /^[a-zA-Z0-9_.$]+$/.test(cb)) {
    return ContentService
      .createTextOutput(cb + '(' + payload + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(payload)
    .setMimeType(ContentService.MimeType.JSON);

}

