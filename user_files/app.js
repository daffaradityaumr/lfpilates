// LOVE FLOW PILATES - Apps Script FINAL
// doGet handles all requests from website (GET)

var SH_RESERVATIONS = 'Reservations';
var SH_JAM_SLOTS    = 'JamSlots';
var SH_CLOSED_DATES = 'ClosedDates';
var SH_SESSIONS     = 'Sessions';
var SH_MEMBERS      = 'Members';
var SH_PRICING      = 'Pricing';

// Telegram Config - isi sebelum deploy
var TELEGRAM_BOT_TOKEN = '8668082486:AAG1R4qpihvohu01N8nxy8QO8i--QcQG9Tc';
var TELEGRAM_CHAT_ID   = '-1003907530949';

// Helper: normalize tanggal ke format yyyy-MM-dd
function _normTgl(val) {
  if (!val) return '';
  try {
    if (val instanceof Date) {
      return Utilities.formatDate(val, 'Asia/Makassar', 'yyyy-MM-dd');
    }
    var s = String(val).trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    // Handle dd/MM/yyyy format
    var dmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (dmy) return dmy[3] + '-' + String(dmy[2]).padStart(2,'0') + '-' + String(dmy[1]).padStart(2,'0');
    var d = new Date(s);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, 'Asia/Makassar', 'yyyy-MM-dd');
    return s;
  } catch(e) { return String(val); }
}

// Helper: normalize jam ke HH:MM format
// Google Sheets bisa konversi "9:00" jadi Date/Time object
function _normJam(val) {
  if (!val && val !== 0) return '';
  // Kalau Date object (Sheets konversi time), format manual
  if (val instanceof Date) {
    var h = val.getHours();
    var m = val.getMinutes();
    return String(h).padStart(2,'0') + ':' + String(m).padStart(2,'0');
  }
  var s = String(val).trim();
  // Buang bagian tanggal kalau ada (misal "Sat Jan 01 2000 09:00:00")
  var match = s.match(/(\d{1,2}):(\d{2})/);
  if (match) {
    return String(match[1]).padStart(2,'0') + ':' + match[2];
  }
  return s;
}

function doGet(e) {
  var action = (e.parameter && e.parameter.action) || '';
  var result;
  try {
    if      (action === 'ping')               result = { ok: true, msg: 'Love Flow Pilates API aktif!' };
    else if (action === 'getOccupancy')       result = getOccupancy(e.parameter);
    else if (action === 'getSessions')        result = getSessions();
    else if (action === 'getClosedDates')     result = getClosedDates();
    else if (action === 'getReservations')    result = getReservations(e.parameter);
    else if (action === 'createReservation')  result = createReservation(e.parameter);
    else if (action === 'updateReservation')  result = updateReservation(e.parameter);
    else if (action === 'addClosedDate')      result = addClosedDate(e.parameter);
    else if (action === 'removeClosedDate')   result = removeClosedDate(e.parameter);
    else if (action === 'checkTrialHP')       result = checkTrialHP(e.parameter);
    else if (action === 'updateJamSlot')      result = updateJamSlot(e.parameter);
    else if (action === 'addJamSlot')         result = addJamSlot(e.parameter);
    else if (action === 'toggleSlotAktif')    result = toggleSlotAktif(e.parameter);
    else if (action === 'getPricing')         result = getPricing();
    else if (action === 'addPricing')         result = addPricing(e.parameter);
    else if (action === 'updatePricing')      result = updatePricing(e.parameter);
    else if (action === 'getMembers')         result = getMembers(e.parameter);
    else if (action === 'addMember')          result = addMember(e.parameter);
    else if (action === 'updateMember')       result = updateMember(e.parameter);
    else if (action === 'deletePricing')      result = deletePricing(e.parameter);
    else result = { ok: false, msg: 'Unknown action: ' + action };
  } catch(err) {
    result = { ok: false, msg: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch(err) { return ContentService.createTextOutput(JSON.stringify({ ok: false, msg: 'Invalid JSON' })).setMimeType(ContentService.MimeType.JSON); }
  var result;
  try {
    if      (body.action === 'createReservation') result = createReservation(body);
    else if (body.action === 'updateReservation') result = updateReservation(body);
    else result = { ok: false, msg: 'Unknown action: ' + body.action };
  } catch(err) {
    result = { ok: false, msg: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function getOccupancy(params) {
  var ss     = SpreadsheetApp.getActiveSpreadsheet();
  var sh     = ss.getSheetByName(SH_RESERVATIONS);
  var slotSh = ss.getSheetByName(SH_JAM_SLOTS);
  var from   = params.from || '';
  var to     = params.to   || '';

  var slotMap = {};
  _toObjects(slotSh).forEach(function(s) {
    slotMap[_normJam(s.Jam)] = String(s.TipeKelas || 'reformer').toLowerCase();
  });

  var rows = _toObjects(sh).filter(function(r) {
    var s = String(r.Status||'');
    return s === 'Confirmed' || s === 'Pending' || s === 'Lunas';
  });

  var result = {};
  rows.forEach(function(r) {
    var tgl = _normTgl(r['Tanggal Kelas']);
    if (!tgl) return;
    if (from && tgl < from) return;
    if (to   && tgl > to)   return;
    var jam  = _normJam(r.Jam);
    var tipe = slotMap[jam] || 'reformer';
    var key  = jam + '_' + tipe + '_' + tgl;
    var pax = Number(r['Jml Peserta'] || r['Jumlah Peserta'] || r['JmlPeserta'] || 1);
    result[key] = (result[key] || 0) + pax;
  });
  return result;
}

function getSessions() {
  var ss     = SpreadsheetApp.getActiveSpreadsheet();
  var sesSh  = ss.getSheetByName(SH_SESSIONS);
  var slotSh = ss.getSheetByName(SH_JAM_SLOTS);
  var sessions = _toObjects(sesSh).filter(function(s) { return s.Aktif === true || s.Aktif === 'TRUE'; });
  var slots    = _toObjects(slotSh).filter(function(j) { return j.Aktif === true || j.Aktif === 'TRUE'; });
  var result = sessions.sort(function(a,b) { return Number(a.Urutan) - Number(b.Urutan); }).map(function(s) {
    return {
      id: s.ID, nama: s.Nama,
      jamSlot: slots.filter(function(j) { return j.SessionID === s.ID; })
        .sort(function(a,b) { return String(a.Jam).localeCompare(String(b.Jam)); })
        .map(function(j) { return {
          id: Number(j.ID), sessionID: j.SessionID,
          jam: _normJam(j.Jam), jamSelesai: _normJam(j.JamSelesai),
          tipeKelas: String(j.TipeKelas||'reformer').toLowerCase(),
          kapasitas: Number(j.Kapasitas),
          namaKelas: String(j.NamaKelas||''),
          coach: String(j.Coach||''),
          deskripsi: String(j.Deskripsi||''),
          aktif: j.Aktif
        }; })
    };
  });
  return { ok: true, data: result };
}

function getClosedDates() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_CLOSED_DATES);
  var dates = _toObjects(sh).map(function(r) {
    return _normTgl(r.Tanggal);
  }).filter(Boolean);
  return { ok: true, data: dates };
}

function getReservations(params) {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_RESERVATIONS);
  var rows = _toObjects(sh);
  if (params && params.tanggal) {
    rows = rows.filter(function(r) { return _normTgl(r['Tanggal Kelas']) === params.tanggal; });
  }
  if (params && params.status) {
    rows = rows.filter(function(r) { return r.Status === params.status; });
  }
  if (params && params.bookingCode) {
    rows = rows.filter(function(r) { return String(r['Booking Code']||'').toUpperCase() === String(params.bookingCode).toUpperCase(); });
  }
  if (params && params.noHP) {
    var hpQ = String(params.noHP).replace(/[^0-9]/g,'').replace(/^(62|0)/,'');
    rows = rows.filter(function(r) { return String(r['No HP']||'').replace(/[^0-9]/g,'').replace(/^(62|0)/,'') === hpQ; });
  }
  // Normalize tanggal and jam for consistent display
  rows = rows.map(function(r) {
    var obj = {};
    Object.keys(r).forEach(function(k) { obj[k] = r[k]; });
    obj['Tanggal Kelas'] = _normTgl(r['Tanggal Kelas']);
    obj['Jam'] = _normJam(r['Jam']);
    return obj;
  });
  return { ok: true, data: rows.reverse() };
}

function createReservation(body) {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var sh  = ss.getSheetByName(SH_RESERVATIONS);
  var now = Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd/MM/yyyy HH:mm');

  var jam     = _normJam(body.jam);
  var tanggal = String(body.tanggal || '').trim();
  var nama    = String(body.nama    || '').trim();
  var noHP    = String(body.noHP    || '').replace(/[^0-9]/g, '');
  // Simpan dengan 0 di depan (format lokal Indonesia)
  if (noHP.length >= 9 && noHP[0] !== '0') noHP = '0' + noHP;
  var jumlah  = Math.min(Math.max(Number(body.jumlahPeserta || 1), 1), 5);
  // jumlahPax = actual people for display, jumlah = used for slot blocking
  var jumlahPax = Number(body.jumlahPax || jumlah);

  if (!jam || !tanggal || !nama || noHP.length < 8) {
    return { ok: false, msg: 'Data tidak lengkap.' };
  }

  // GUARD SERVER-SIDE: blokir paket Trial jika HP sudah pernah trial
  var namaKelasLower = String(body.namaKelas || '').toLowerCase();
  if (namaKelasLower.indexOf('trial') >= 0) {
    var trialCheck = checkTrialHP({ noHP: noHP });
    if (trialCheck.pernah) {
      return { ok: false, msg: 'Nomor HP ini sudah pernah mengambil paket Trial. Silakan pilih paket Member.' };
    }
  }

  // GUARD: cek booking duplikat (HP + jam + tanggal yang sama)
  var allRows = _toObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_RESERVATIONS));
  var isDuplicate = allRows.some(function(r) {
    var rHP  = String(r['No HP']||'').replace(/[^0-9]/g,'').replace(/^(62|0)/,'');
    var hpN  = noHP.replace(/[^0-9]/g,'').replace(/^(62|0)/,'');
    var rJam = _normJam(r.Jam);
    var rTgl = _normTgl(r['Tanggal Kelas']);
    var rSts = String(r.Status||'');
    return rHP === hpN && rJam === jam && rTgl === tanggal && rSts !== 'Cancelled';
  });
  if (isDuplicate) {
    return { ok: false, msg: 'Nomor HP ini sudah memiliki reservasi untuk slot ' + jam + ' tanggal ' + tanggal + '. Silakan pilih slot lain.' };
  }

  // LOCK - cegah race condition
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch(e) { return { ok: false, msg: 'Server sibuk, coba lagi.' }; }

  try {
    // Ambil kapasitas dari JamSlots
    var slotSh   = ss.getSheetByName(SH_JAM_SLOTS);
    var slotData = _toObjects(slotSh).find(function(s) {
      return _normJam(s.Jam) === jam && (s.Aktif === true || s.Aktif === 'TRUE');
    });
    var kapasitas = slotData ? Number(slotData.Kapasitas) : 5;

    // Hitung total booking di slot jam+tanggal ini (FRESH READ setelah lock)
    var existingRows = _toObjects(sh).filter(function(r) {
      return _normJam(r.Jam) === jam &&
             _normTgl(r['Tanggal Kelas']) === tanggal &&
             (r.Status === 'Confirmed' || r.Status === 'Pending');
    });

    var totalBooked = existingRows.reduce(function(sum, r) {
      return sum + Number(r['Jml Peserta'] || 1);
    }, 0);

    // DEBUG LOG
    Logger.log('jam=' + jam + ' tanggal=' + tanggal + ' kapasitas=' + kapasitas + ' totalBooked=' + totalBooked + ' jumlah=' + jumlah);
    Logger.log('existingRows count=' + existingRows.length);
    existingRows.forEach(function(r, i) {
      Logger.log('row' + i + ': jam=' + r.Jam + ' normJam=' + _normJam(r.Jam) + ' tgl=' + _normTgl(r['Tanggal Kelas']) + ' status=' + r.Status);
    });

    // Untuk Semi-Private: slot harus benar-benar kosong
    var isSemiPrivate = String(body.namaKelas || '').toLowerCase().indexOf('semi') >= 0;
    if (isSemiPrivate) {
      // Cek apakah slot ini memang Reformer (bukan Tower)
      var tipeSlot = slotData ? String(slotData.TipeKelas || '').toLowerCase() : 'reformer';
      if (tipeSlot === 'tower') {
        return { ok: false, msg: 'Semi-Private tidak tersedia untuk slot Tower. Pilih slot Reformer.' };
      }
      if (totalBooked > 0) {
        return {
          ok: false, full: true, sisa: 0,
          msg: 'Semi-Private hanya bisa di slot yang benar-benar kosong. Slot ini sudah terisi ' + totalBooked + ' orang.'
        };
      }
      // Block entire slot by using kapasitas for occupancy
      jumlah = kapasitas;
    } else {
      // CEK KAPASITAS normal
      if (totalBooked + jumlah > kapasitas) {
        return {
          ok: false, full: true,
          sisa: Math.max(0, kapasitas - totalBooked),
          msg: 'Maaf, slot ' + jam + ' tanggal ' + tanggal + ' sudah penuh (terisi ' + totalBooked + '/' + kapasitas + ').'
        };
      }
    }

    // SIMPAN
    var bookingCode = String(body.bookingCode || ('LF-' + new Date().getTime()));
    var lastRow = sh.getLastRow() + 1;
    // Store actual pax count in catatan for semi-private
    var catatanFinal = String(body.catatan || '').slice(0, 300);
    if (isSemiPrivate) {
      var paxNote = '[' + jumlahPax + ' peserta semi-private] ';
      catatanFinal = (paxNote + catatanFinal).slice(0, 300);
    }

    var viaFinal    = String(body.via || 'Website');
    var statusFinal = (viaFinal === 'Website-Credit') ? 'Confirmed' : 'Pending';

    sh.appendRow([
      bookingCode,
      now,
      String(body.namaKelas || ''),
      jumlah,
      tanggal,
      String(body.hariNama || ''),
      jam,
      nama,
      noHP,
      String(body.email   || ''),
      catatanFinal,
      statusFinal,
      viaFinal
    ]);
    // Force jam column (G=7) as plain text to prevent auto time conversion
    sh.getRange(lastRow, 7).setNumberFormat('@');

    // Jika booking credit, langsung potong sesi tanpa perlu updateReservation terpisah
    if (viaFinal === 'Website-Credit' && body.memberId) {
      _deductCreditSesi(ss, noHP, bookingCode);
    }

    // Kirim notif Telegram
    _logNotif({
      bookingCode: bookingCode,
      namaKelas:   String(body.namaKelas || ''),
      nama:        nama,
      noHP:        noHP,
      hariNama:    String(body.hariNama || tanggal),
      jam:         jam,
      jumlahPeserta: jumlah,
      via:         viaFinal,
    });

    return { ok: true, bookingCode: bookingCode };

  } finally {
    lock.releaseLock();
  }
}

function updateReservation(body) {
  var ss   = SpreadsheetApp.getActiveSpreadsheet();
  var sh   = ss.getSheetByName(SH_RESERVATIONS);
  var data = sh.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === body.bookingCode) {
      if (body.status)  sh.getRange(i+1, 12).setValue(body.status);
      if (body.catatan) sh.getRange(i+1, 11).setValue(body.catatan);

      // Auto-create/update member saat status jadi Confirmed atau Lunas
      var newStatus = body.status || '';
      if (newStatus === 'Confirmed' || newStatus === 'Lunas') {
        var rowData   = data[i];
        var namaKelas = String(rowData[2] || ''); // Nama Kelas (col C)
        var jmlPeserta= Number(rowData[3] || 1);  // Jml Peserta (col D)
        var tglKelas  = _normTgl(rowData[4]);      // Tanggal Kelas (col E) - pakai tgl booking sbg basis expired
        var nama      = String(rowData[7] || ''); // Nama customer (col H)
        var noHP      = String(rowData[8] || ''); // No HP (col I)
        var viaCol    = String(rowData[12] || ''); // Via (col M, index 12)

        // Jika booking via credit (drop-in pakai credit), potong 1 sesi
        if (viaCol === 'Website-Credit') {
          _deductCreditSesi(ss, noHP, body.bookingCode);
        } else {
          // Booking trial/member: tambah sesi & hitung expired dari tgl kelas
          _autoCreateMember(ss, namaKelas, nama, noHP, body.bookingCode, tglKelas);
        }
      }

      return { ok: true };
    }
  }
  return { ok: false, msg: 'Booking tidak ditemukan.' };
}

// Helper: buat Date object dari string yyyy-MM-dd secara timezone-safe (WITA UTC+8)
function _dateFromISO(isoStr) {
  var parts = String(isoStr).split('-');
  if (parts.length === 3) {
    // jam 04:00 UTC = 12:00 WITA, aman dari geseran timezone
    return new Date(Date.UTC(Number(parts[0]), Number(parts[1])-1, Number(parts[2]), 4, 0, 0));
  }
  return new Date(isoStr);
}

// Helper: parse expStr dari sheet Pricing -> {num, unit}
// Handles: "1 minggu", "2 minggu", "1 bulan", "7 hari", "14", dsb
// Juga handles bila Sheets konversi jadi Date object (ambil angka saja)
function _parseExpStr(expRaw) {
  // Bila Sheets konversi jadi Date object
  if (expRaw instanceof Date) {
    // Tidak bisa dipakai, return default
    Logger.log('WARN: expStr adalah Date object, kemungkinan kolom Exp di sheet diformat sbg Date. Gunakan teks biasa.');
    return { num: 7, unit: 'hari' }; // fallback 7 hari
  }
  var s = String(expRaw || '').trim().toLowerCase();
  Logger.log('_parseExpStr input: [' + s + ']');
  if (!s) return { num: 7, unit: 'hari' }; // default 7 hari kalau kosong

  var num = parseInt(s) || 1;

  if (s.indexOf('minggu') >= 0) return { num: num, unit: 'minggu' };
  if (s.indexOf('bulan')  >= 0) return { num: num, unit: 'bulan'  };
  if (s.indexOf('hari')   >= 0) return { num: num, unit: 'hari'   };
  if (s.indexOf('week')   >= 0) return { num: num, unit: 'minggu' };
  if (s.indexOf('month')  >= 0) return { num: num, unit: 'bulan'  };
  if (s.indexOf('day')    >= 0) return { num: num, unit: 'hari'   };

  // Angka saja tanpa unit - anggap hari
  return { num: num, unit: 'hari' };
}

// Helper: hitung expired dari tglBase (yyyy-MM-dd) + expRaw (dari sheet)
// PATOKAN: 1 minggu = 7 hari, 2 minggu = 14 hari, 1 bulan = 30 hari
function _hitungExpiredDate(tglBase, expRaw) {
  var isoBase;
  if (tglBase instanceof Date) {
    isoBase = Utilities.formatDate(tglBase, 'Asia/Makassar', 'yyyy-MM-dd');
  } else {
    isoBase = String(tglBase || '').trim();
  }
  if (!isoBase || isoBase === 'NaN-NaN-NaN') {
    isoBase = Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd');
  }

  var baseDate = _dateFromISO(isoBase);
  var parsed   = _parseExpStr(expRaw);

  Logger.log('_hitungExpiredDate: base=' + isoBase + ' exp=' + JSON.stringify(parsed));

  if (parsed.unit === 'minggu') {
    baseDate.setDate(baseDate.getDate() + parsed.num * 7);
  } else if (parsed.unit === 'bulan') {
    baseDate.setDate(baseDate.getDate() + parsed.num * 30);
  } else {
    baseDate.setDate(baseDate.getDate() + parsed.num);
  }
  return baseDate;
}

// DEBUG: fungsi untuk cek isi sheet Pricing kolom Exp dari menu admin
function debugPricingExp() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_PRICING);
  if (!sh) { SpreadsheetApp.getUi().alert('Sheet Pricing tidak ditemukan!'); return; }
  var data = sh.getDataRange().getValues();
  var headers = data[0];
  var colExp = headers.indexOf('Exp');
  var colNama = headers.indexOf('Nama');
  var msg = 'Isi kolom Exp di sheet Pricing:\n';
  for (var i = 1; i < data.length; i++) {
    var nama = data[i][colNama];
    var exp  = data[i][colExp];
    var tipe = typeof exp;
    var parsed = _parseExpStr(exp);
    msg += '- ' + nama + ': [' + exp + '] (tipe: ' + tipe + ') -> ' + parsed.num + ' ' + parsed.unit + '\n';
  }
  SpreadsheetApp.getUi().alert(msg);
}

// Auto-create / update member saat booking trial/credit dikonfirmasi (Lunas)
//
// LOGIKA SESI:
//   - Beli Trial 2x: dapat 2 sesi, tapi 1 sesi LANGSUNG dipakai hari ini saat booking
//     -> sisa disimpan = sesiCount - 1
//   - Beli Member 4x via WA (admin input manual tanpa pilih kelas): dapat 4 sesi, tidak ada yg dipakai
//     -> sisa disimpan = sesiCount
//   - Cara bedakannya: booking trial/member via WEBSITE selalu sudah milih jam kelas
//     -> potong 1 sesi. Admin manual input credit (via WA) tidak potong.
//
// tglKelas: string yyyy-MM-dd tanggal kelas yang di-booking (basis hitung expired)
function _autoCreateMember(ss, namaKelas, nama, noHP, bookingCode, tglKelas) {
  if (!nama || !noHP) return;

  // Cari paket di sheet Pricing
  var pricingSh   = ss.getSheetByName(SH_PRICING);
  var pricingData = pricingSh ? pricingSh.getDataRange().getValues() : [];
  var pH = pricingData[0] || [];
  var colNama = pH.indexOf('Nama'), colTipe = pH.indexOf('Tipe');
  var colPer  = pH.indexOf('Per'),  colExp  = pH.indexOf('Exp');

  var matchedPaket = null;
  for (var p = 1; p < pricingData.length; p++) {
    var pNama = String(pricingData[p][colNama]||'').toLowerCase();
    var kNama = namaKelas.toLowerCase();
    if (kNama === pNama || kNama.indexOf(pNama) >= 0 || pNama.indexOf(kNama) >= 0) {
      matchedPaket = {
        nama: String(pricingData[p][colNama]||''),
        tipe: String(pricingData[p][colTipe]||''),
        per:  String(pricingData[p][colPer] ||''),
        exp:  String(pricingData[p][colExp] ||''),
      };
      break;
    }
  }

  if (!matchedPaket || (matchedPaket.tipe !== 'trial' && matchedPaket.tipe !== 'credit')) return;

  // sesiCount = total sesi yang dibeli dari paket (misal Trial 2x = 2)
  var sesiCount = parseInt(String(matchedPaket.per).replace(/[^0-9]/g,'')) || 1;
  var expStr    = matchedPaket.exp || '';

  // Basis tanggal untuk hitung expired:
  // Gunakan tglKelas (tanggal kelas yang dipilih), fallback ke hari ini
  var today = Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd');
  var baseTgl = (tglKelas && /^\d{4}-\d{2}-\d{2}$/.test(tglKelas)) ? tglKelas : today;

  // Expired = tglKelas + durasi paket
  var expDate      = _hitungExpiredDate(baseTgl, expStr);
  var expFormatted = Utilities.formatDate(expDate, 'Asia/Makassar', 'yyyy-MM-dd');

  // Sesi yang langsung terpakai: booking trial/member via website berarti
  // 1 sesi sudah dipakai (kelas hari ini). Sisa = sesiCount - 1.
  // Minimum sisa = 0.
  var sesiTerpakai = 1; // 1 sesi sudah dipakai untuk kelas yang di-booking
  var sesiAwal     = Math.max(0, sesiCount - sesiTerpakai);

  var memberSh   = ss.getSheetByName(SH_MEMBERS);
  if (!memberSh) return;
  var memberData = memberSh.getDataRange().getValues();
  var hpNorm     = noHP.replace(/[^0-9]/g,'').replace(/^(62|0)/,'');

  // Cari member existing
  for (var m = 1; m < memberData.length; m++) {
    var mHP = String(memberData[m][2]||'').replace(/[^0-9]/g,'').replace(/^(62|0)/,'');
    if (mHP === hpNorm) {
      var catatanLama = String(memberData[m][10]||'');
      if (bookingCode && catatanLama.indexOf(bookingCode) >= 0) {
        Logger.log('Booking ' + bookingCode + ' sudah pernah diproses, skip.');
        return;
      }

      var sisaLama  = Number(memberData[m][5]||0);
      var totalLama = Number(memberData[m][6]||0);

      // Tambah sesi beli, lalu kurangi yg sudah dipakai
      var newSisa  = sisaLama + sesiAwal;
      var newTotal = totalLama + sesiCount; // total = semua yg pernah dibeli

      memberSh.getRange(m+1, 5).setValue(matchedPaket.nama);
      memberSh.getRange(m+1, 6).setValue(newSisa);
      memberSh.getRange(m+1, 7).setValue(newTotal);
      memberSh.getRange(m+1, 9).setValue(expFormatted);
      memberSh.getRange(m+1, 10).setValue(newSisa > 0 ? 'Aktif' : 'Habis');
      memberSh.getRange(m+1, 11).setValue(catatanLama + ' [' + (bookingCode||'') + ']');
      Logger.log('Member updated: ' + nama + ' beli ' + sesiCount + ' sesi, pakai 1, sisa ' + newSisa + ', exp: ' + expFormatted + ' (base: ' + baseTgl + ' + ' + expStr + ')');
      return;
    }
  }

  // Buat member baru
  var lastId = memberData.length > 1
    ? Math.max.apply(null, memberData.slice(1).map(function(r){ return Number(r[0]||0); })) + 1
    : 1;
  memberSh.appendRow([
    lastId, nama,
    noHP.replace(/[^0-9]/g,''),
    '',
    matchedPaket.nama,
    sesiAwal,    // sisa sesi (sudah dikurangi 1 yg dipakai hari ini)
    sesiCount,   // total sesi yg dibeli
    baseTgl,     // tgl mulai = tgl kelas
    expFormatted,
    sesiAwal > 0 ? 'Aktif' : 'Habis',
    'Auto booking: ' + (bookingCode||namaKelas)
  ]);
  Logger.log('Member baru: ' + nama + ' beli ' + sesiCount + ' sesi, pakai 1, sisa ' + sesiAwal + ', exp: ' + expFormatted + ' (base: ' + baseTgl + ' + ' + expStr + ')');
}

// Potong 1 sesi credit saat booking drop-in menggunakan credit
function _deductCreditSesi(ss, noHP, bookingCode) {
  var memberSh = ss.getSheetByName(SH_MEMBERS);
  if (!memberSh) return;
  var memberData = memberSh.getDataRange().getValues();
  var hpNorm = noHP.replace(/[^0-9]/g,'').replace(/^(62|0)/,'');

  for (var m = 1; m < memberData.length; m++) {
    var mHP = String(memberData[m][2]||'').replace(/[^0-9]/g,'').replace(/^(62|0)/,'');
    if (mHP === hpNorm) {
      var catatanLama = String(memberData[m][10]||'');
      var deductKey = '[CREDIT-USED:' + bookingCode + ']';
      if (catatanLama.indexOf(deductKey) >= 0) {
        Logger.log('Credit sudah dipotong untuk ' + bookingCode + ', skip.');
        return;
      }
      var sisaLama = Number(memberData[m][5]||0);
      var newSisa  = Math.max(0, sisaLama - 1);
      memberSh.getRange(m+1, 6).setValue(newSisa);
      memberSh.getRange(m+1, 10).setValue(newSisa > 0 ? 'Aktif' : 'Habis');
      memberSh.getRange(m+1, 11).setValue(catatanLama + ' ' + deductKey);
      Logger.log('Credit dipotong: ' + noHP + ' sisa ' + sisaLama + ' -> ' + newSisa);
      return;
    }
  }
}


function onOpen() {
  SpreadsheetApp.getUi().createMenu('Love Flow Pilates')
    .addItem('Reservasi Hari Ini', 'showTodayReservations')
    .addItem('Reservasi Pending', 'showPendingReservations')
    .addItem('Konfirmasi Semua Pending', 'confirmAllPending')
    .addSeparator()
    .addItem('Debug: Cek Kolom Exp Pricing', 'debugPricingExp')
    .addItem('Fix: Format Kolom Exp ke Teks', 'fixPricingExpColumn')
    .addToUi();
}

// Fix kolom Exp di sheet Pricing agar tidak dikonversi jadi Date oleh Sheets
function fixPricingExpColumn() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_PRICING);
  if (!sh) { SpreadsheetApp.getUi().alert('Sheet Pricing tidak ditemukan!'); return; }
  var data = sh.getDataRange().getValues();
  var headers = data[0];
  var colExp  = headers.indexOf('Exp');
  var colNama = headers.indexOf('Nama');
  if (colExp < 0) { SpreadsheetApp.getUi().alert('Kolom Exp tidak ditemukan!'); return; }

  // Map nilai yang benar berdasarkan nama paket
  var expMap = {
    'trial 2x':   '1 minggu',
    'trial 4x':   '2 minggu',
    'member 2x':  '1 minggu',
    'member 4x':  '2 minggu',
    'member 6x':  '3 minggu',
    'member 8x':  '1 bulan',
    'credit 2':   '1 minggu',
    'credit 4':   '2 minggu',
    'credit 6':   '3 minggu',
    'credit 8':   '1 bulan',
  };

  var fixed = 0;
  for (var i = 1; i < data.length; i++) {
    var nama    = String(data[i][colNama] || '').toLowerCase().trim();
    var expRaw  = data[i][colExp];
    var expStr  = String(expRaw || '').trim();
    var cell    = sh.getRange(i+1, colExp+1);

    // Set format kolom sebagai plain text dulu
    cell.setNumberFormat('@');

    // Cek apakah isi sudah benar (ada kata minggu/bulan/hari)
    var sudahBenar = expStr && (expStr.indexOf('minggu') >= 0 || expStr.indexOf('bulan') >= 0 || expStr.indexOf('hari') >= 0);
    if (sudahBenar) continue;

    // Coba cari dari map
    var newVal = null;
    for (var key in expMap) {
      if (nama.indexOf(key) >= 0 || key.indexOf(nama) >= 0) {
        newVal = expMap[key];
        break;
      }
    }

    if (newVal) {
      cell.setValue(newVal);
      Logger.log('Fix Exp: ' + data[i][colNama] + ': [' + expRaw + '] -> ' + newVal);
      fixed++;
    } else if (expRaw instanceof Date) {
      // Fallback: set 1 minggu
      cell.setValue('1 minggu');
      fixed++;
      Logger.log('Fix Exp (Date fallback): ' + data[i][colNama] + ' -> 1 minggu');
    }
  }
  SpreadsheetApp.getUi().alert('Selesai! ' + fixed + ' baris diperbaiki. Refresh halaman Pricing di admin.');
}

function showTodayReservations() {
  var sh    = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_RESERVATIONS);
  var today = Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd');
  var rows  = _toObjects(sh).filter(function(r) { return _normTgl(r['Tanggal Kelas']) === today; });
  if (!rows.length) { SpreadsheetApp.getUi().alert('Tidak ada reservasi hari ini.'); return; }
  var msg = rows.map(function(r) { return r['Nama'] + ' - ' + r['Jam'] + ' [' + r['Status'] + ']'; }).join(', ');
  SpreadsheetApp.getUi().alert('Reservasi Hari Ini: ' + msg);
}

function showPendingReservations() {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_RESERVATIONS);
  var rows = _toObjects(sh).filter(function(r) { return r['Status'] === 'Pending'; });
  if (!rows.length) { SpreadsheetApp.getUi().alert('Tidak ada reservasi pending.'); return; }
  var msg = rows.map(function(r) { return '[' + r['Booking Code'] + '] ' + r['Nama'] + ' - ' + _normTgl(r['Tanggal Kelas']) + ' ' + r['Jam']; }).join(', ');
  SpreadsheetApp.getUi().alert('Pending: ' + msg);
}

function confirmAllPending() {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_RESERVATIONS);
  var data = sh.getDataRange().getValues();
  var count = 0;
  for (var i = 1; i < data.length; i++) {
    if (data[i][11] === 'Pending') { sh.getRange(i+1, 12).setValue('Confirmed'); count++; }
  }
  SpreadsheetApp.getUi().alert('Dikonfirmasi: ' + count + ' reservasi.');
}

function addClosedDate(body) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_CLOSED_DATES);
  // Support both full date (2026-05-10) and specific slot (2026-05-10_09:00)
  sh.appendRow([body.tanggal, body.keterangan || '']);
  return { ok: true, msg: 'Tanggal ' + body.tanggal + ' ditutup.' };
}

function updateJamSlot(body) {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_JAM_SLOTS);
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(body.id)) {
      if (body.jam) {
        sh.getRange(i+1, 3).setNumberFormat('@').setValue(String(body.jam));
      }
      if (body.jamSelesai) {
        sh.getRange(i+1, 4).setNumberFormat('@').setValue(String(body.jamSelesai));
      }
      if (body.tipeKelas) sh.getRange(i+1, 5).setValue(String(body.tipeKelas));
      if (body.kapasitas) sh.getRange(i+1, 6).setValue(Number(body.kapasitas));
      if (body.aktif !== undefined) {
        sh.getRange(i+1, 7).setValue(body.aktif === 'true' || body.aktif === true);
      }
      if (body.level) sh.getRange(i+1, 8).setValue(String(body.level));
      if (body.namaKelas !== undefined) sh.getRange(i+1, 9).setValue(String(body.namaKelas||''));
      if (body.coach !== undefined) sh.getRange(i+1, 10).setValue(String(body.coach||''));
      if (body.deskripsi !== undefined) sh.getRange(i+1, 11).setValue(String(body.deskripsi||''));
      return { ok: true, msg: 'Slot ' + (body.jam||'') + ' diperbarui.' };
    }
  }
  return { ok: false, msg: 'Slot tidak ditemukan.' };
}

function addJamSlot(body) {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_JAM_SLOTS);
  var data = sh.getDataRange().getValues();
  // Get next ID
  var maxId = 0;
  for (var i = 1; i < data.length; i++) {
    if (Number(data[i][0]) > maxId) maxId = Number(data[i][0]);
  }
  var newId = maxId + 1;
  // Normalize jam format HH:MM
  var jam       = String(body.jam || '').trim();
  var jamSel    = String(body.jamSelesai || '').trim();
  sh.appendRow([newId, body.sessionID || 'SESI-PAGI', jam, jamSel, body.tipeKelas || 'reformer', Number(body.kapasitas || 5), true, body.level || 'All Level', String(body.namaKelas||''), String(body.coach||''), String(body.deskripsi||'')]);
  // Force plain text for jam column (col 3)
  var lastRow = sh.getLastRow();
  sh.getRange(lastRow, 3).setNumberFormat('@');
  sh.getRange(lastRow, 4).setNumberFormat('@');
  return { ok: true, id: newId, msg: 'Slot ' + jam + ' ditambahkan.' };
}

// Toggle aktif/nonaktif slot jam (kolom 7 = Aktif)
function toggleSlotAktif(body) {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_JAM_SLOTS);
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(body.id)) {
      var newVal = body.aktif === 'true' || body.aktif === true;
      sh.getRange(i+1, 7).setValue(newVal);
      return { ok: true, aktif: newVal };
    }
  }
  return { ok: false, msg: 'Slot tidak ditemukan.' };
}

function removeClosedDate(body) {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_CLOSED_DATES);
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var tgl = _normTgl(data[i][0]);
    if (tgl === body.tanggal) {
      sh.deleteRow(i + 1);
      return { ok: true, msg: 'Tanggal ' + body.tanggal + ' dibuka.' };
    }
  }
  return { ok: false, msg: 'Tanggal tidak ditemukan.' };
}

function checkTrialHP(params) {
  var noHP = String(params.noHP || '').replace(/[^0-9]/g, '');
  if (noHP.length < 8) return { ok: true, pernah: false };
  // Normalisasi ke format tanpa prefix (8xx...)
  var hpNorm = noHP.replace(/^(62|0)/, '');

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Cek 1: sheet Reservations — pernah booking trial apapun
  var resSh = ss.getSheetByName(SH_RESERVATIONS);
  var resRows = _toObjects(resSh);
  var pernahRes = resRows.some(function(r) {
    var rHP    = String(r['No HP'] || '').replace(/[^0-9]/g, '').replace(/^(62|0)/, '');
    var kelas  = String(r['Nama Kelas'] || '').toLowerCase();
    var status = String(r['Status'] || '');
    return rHP === hpNorm && kelas.indexOf('trial') >= 0 && status !== 'Cancelled';
  });

  // Cek 2: sheet Members — pernah punya paket trial (meski reservasinya sudah dihapus)
  var memberSh = ss.getSheetByName(SH_MEMBERS);
  var pernahMember = false;
  if (memberSh) {
    var memberRows = _toObjects(memberSh);
    pernahMember = memberRows.some(function(m) {
      var mHP   = String(m['No HP'] || '').replace(/[^0-9]/g, '').replace(/^(62|0)/, '');
      var paket = String(m['Tipe Paket'] || '').toLowerCase();
      return mHP === hpNorm && paket.indexOf('trial') >= 0;
    });
  }

  return { ok: true, pernah: pernahRes || pernahMember };
}

// Jalankan sekali untuk fix format kolom Jam yang sudah ada
function fixJamFormat() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Fix JamSlots - kolom C (Jam) dan D (JamSelesai)
  var slotSh = ss.getSheetByName(SH_JAM_SLOTS);
  var slotData = slotSh.getDataRange().getValues();
  for (var i = 1; i < slotData.length; i++) {
    var jam    = slotData[i][2];
    var jamSel = slotData[i][3];
    // Normalize to string HH:MM
    var jamStr    = _normJam(jam);
    var jamSelStr = _normJam(jamSel);
    if (jamStr)    slotSh.getRange(i+1, 3).setNumberFormat('@').setValue(jamStr);
    if (jamSelStr) slotSh.getRange(i+1, 4).setNumberFormat('@').setValue(jamSelStr);
  }

  // Fix Reservations - kolom G (Jam)
  var resSh   = ss.getSheetByName(SH_RESERVATIONS);
  var resData = resSh.getDataRange().getValues();
  for (var j = 1; j < resData.length; j++) {
    var rJam    = resData[j][6];
    var rJamStr = _normJam(rJam);
    if (rJamStr) resSh.getRange(j+1, 7).setNumberFormat('@').setValue(rJamStr);
  }

  SpreadsheetApp.getUi().alert('Selesai! Format jam sudah diperbaiki.');
}

function _ensurePricingSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SH_PRICING);
  if (!sh) {
    sh = ss.insertSheet(SH_PRICING);
    var headers = ['ID','Nama','Harga','HargaCoret','Per','Deskripsi','Tipe','Badge','Exp','Urutan','Aktif'];
    sh.getRange(1,1,1,headers.length).setValues([headers])
      .setBackground('#2C3E50').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    // Seed default pricing
    var defaults = [
      [1, 'Drop In',         200000, '', 'sesi',   'Kelas reguler, bayar per sesi. Maks. 5 orang.',         'regular', 'DROP-IN',       '',          1,  true],
      [2, 'Trial 2x',        360000, '', '2 sesi',  'First timer only. S&K berlaku.',                        'trial',   'TRIAL',         '1 minggu',  2,  true],
      [3, 'Trial 4x',        680000, '', '4 sesi',  'First timer only. S&K berlaku.',                        'trial',   'TRIAL',         '2 minggu',  3,  true],
      [4, 'Member 2x',       350000, '', '2 sesi',  'Paket member credit 2 sesi.',                           'credit',  'MEMBER',        '1 minggu',  4,  true],
      [5, 'Member 4x',       640000, '', '4 sesi',  'Paket member credit 4 sesi.',                           'credit',  'MEMBER',        '2 minggu',  5,  true],
      [6, 'Member 6x',       900000, '', '6 sesi',  'Paket member credit 6 sesi.',                           'credit',  'MEMBER',        '3 minggu',  6,  true],
      [7, 'Member 8x',      1120000, '', '8 sesi',  'Paket member credit 8 sesi.',                           'credit',  'TERPOPULER',    '1 bulan',   7,  true],
      [8, 'Private 1-on-1',  500000, '', 'sesi',    'Sesi personal eksklusif bersama instruktur (Tower).',   'private', 'PRIVATE',       '',          8,  true],
    ];
    sh.getRange(2,1,defaults.length,defaults[0].length).setValues(defaults);
  }
  return sh;
}

function getPricing() {
  var sh   = _ensurePricingSheet();
  var rows = _toObjects(sh);
  return { ok: true, data: rows };
}

function addPricing(body) {
  var sh   = _ensurePricingSheet();
  var rows = _toObjects(sh);
  var maxId = rows.reduce(function(m,r){ return Math.max(m, Number(r.ID||0)); }, 0);
  sh.appendRow([
    maxId+1,
    body.nama||'', Number(body.harga||0), Number(body.hargaCoret||0), body.per||'sesi',
    body.deskripsi||'', body.tipe||'regular', body.badge||'',
    body.exp||'', Number(body.urutan||99),
    body.aktif==='true'||body.aktif===true
  ]);
  return { ok: true, msg: 'Harga ditambahkan.' };
}

function updatePricing(body) {
  var sh   = _ensurePricingSheet();
  var data = sh.getDataRange().getValues();
  var headers = data[0];
  var idCol = headers.indexOf('ID');
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(body.id)) {
      var colMap = {};
      headers.forEach(function(h,j){ colMap[h]=j; });
      if (body.nama)      sh.getRange(i+1, colMap['Nama']+1).setValue(body.nama);
      if (body.harga)     sh.getRange(i+1, colMap['Harga']+1).setValue(Number(body.harga));
      if (body.hargaCoret !== undefined) sh.getRange(i+1, colMap['HargaCoret']+1).setValue(Number(body.hargaCoret)||0);
      if (body.per)       sh.getRange(i+1, colMap['Per']+1).setValue(body.per);
      if (body.deskripsi !== undefined) sh.getRange(i+1, colMap['Deskripsi']+1).setValue(body.deskripsi);
      if (body.tipe)      sh.getRange(i+1, colMap['Tipe']+1).setValue(body.tipe);
      if (body.badge !== undefined) sh.getRange(i+1, colMap['Badge']+1).setValue(body.badge);
      if (body.exp !== undefined)   sh.getRange(i+1, colMap['Exp']+1).setValue(body.exp);
      if (body.urutan)    sh.getRange(i+1, colMap['Urutan']+1).setValue(Number(body.urutan));
      if (body.aktif !== undefined) sh.getRange(i+1, colMap['Aktif']+1).setValue(body.aktif==='true'||body.aktif===true);
      return { ok: true, msg: 'Harga diperbarui.' };
    }
  }
  return { ok: false, msg: 'Data tidak ditemukan.' };
}

function getMembers(params) {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MEMBERS);
  var rows = _toObjects(sh);
  if (params && params.noHP) {
    var hp = String(params.noHP).replace(/[^0-9]/g,'');
    // Match 08xx = 628xx = 8xx
    var hp_norm = hp.replace(/^(62|0)/, '');
    rows = rows.filter(function(r){
      var rHp = String(r['No HP']||'').replace(/[^0-9]/g,'').replace(/^(62|0)/,'');
      return rHp === hp_norm;
    });
    // Normalize Tgl Expired in response
    rows = rows.map(function(r) {
      var obj = {}; Object.keys(r).forEach(function(k){ obj[k] = r[k]; });
      if (obj['Tgl Expired']) {
        try {
          var d = new Date(obj['Tgl Expired']);
          if (!isNaN(d.getTime())) {
            obj['Tgl Expired'] = Utilities.formatDate(d, 'Asia/Makassar', 'yyyy-MM-dd');
          }
        } catch(e) {}
      }
      return obj;
    });
  }
  return { ok: true, data: rows };
}

function addMember(body) {
  var sh     = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MEMBERS);
  var rows   = _toObjects(sh);
  var lastId = rows.length > 0 ? Math.max.apply(null, rows.map(function(r){ return Number(r['ID']||0); })) + 1 : 1;
  var now    = Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd');
  sh.appendRow([
    lastId,
    String(body.nama || ''),
    String(body.noHP || '').replace(/[^0-9]/g,''),
    String(body.email || ''),
    String(body.tipePaket || ''),
    Number(body.sisaSesi || 0),
    Number(body.sisaSesi || 0),
    body.tglMulai || now,
    body.tglExpired || '',
    body.status || 'Aktif',
    String(body.catatan || '')
  ]);
  return { ok: true, memberId: lastId };
}

function updateMember(body) {
  var sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MEMBERS);
  var data = sh.getDataRange().getValues();
  // Headers: ID,Nama,No HP,Email,Tipe Paket,Sisa Sesi,Total Sesi,Tgl Mulai,Tgl Expired,Status,Catatan
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(body.id)) {
      if (body.nama)       sh.getRange(i+1, 2).setValue(body.nama);
      if (body.noHP)       sh.getRange(i+1, 3).setValue(String(body.noHP).replace(/[^0-9]/g,''));
      if (body.email)      sh.getRange(i+1, 4).setValue(body.email);
      if (body.tipePaket)  sh.getRange(i+1, 5).setValue(body.tipePaket);
      if (body.sisaSesi !== undefined) sh.getRange(i+1, 6).setValue(Number(body.sisaSesi));
      if (body.tglMulai)   sh.getRange(i+1, 8).setValue(body.tglMulai);
      if (body.tglExpired) sh.getRange(i+1, 9).setValue(body.tglExpired);
      if (body.status)     sh.getRange(i+1, 10).setValue(body.status);
      if (body.catatan !== undefined) sh.getRange(i+1, 11).setValue(body.catatan);
      return { ok: true };
    }
  }
  return { ok: false, msg: 'Member tidak ditemukan.' };
}

function sendTelegram(msg) {
  if (!TELEGRAM_BOT_TOKEN || TELEGRAM_BOT_TOKEN === 'ISI_TOKEN_BOT_TELEGRAM') return;
  try {
    UrlFetchApp.fetch('https://api.telegram.org/bot' + TELEGRAM_BOT_TOKEN + '/sendMessage', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        chat_id: TELEGRAM_CHAT_ID,
        text: msg,
        parse_mode: 'Markdown'
      })
    });
  } catch(e) { Logger.log('Telegram error: ' + e.message); }
}

function _logNotif(body) {
  var now = Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd/MM/yyyy HH:mm');
  var msg = '*Reservasi Baru - Love Flow Pilates*'
    + '\nKode: `' + (body.bookingCode||'-') + '`'
    + '\nKelas: ' + (body.namaKelas||'-')
    + '\nNama: ' + (body.nama||'-')
    + '\nHP: ' + (body.noHP||'-')
    + '\nTanggal: ' + (body.hariNama||body.tanggal||'-')
    + '\nJam: ' + (body.jam||'-')
    + '\nPeserta: ' + (body.jumlahPeserta||1) + ' orang'
    + '\nVia: ' + (body.via||'Website')
    + '\nWaktu: ' + now + ' WITA';
  sendTelegram(msg);
}

function deletePricing(params) {
  var sh   = _ensurePricingSheet();
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(params.id)) {
      sh.deleteRow(i + 1);
      return { ok: true, msg: 'Item dihapus.' };
    }
  }
  return { ok: false, msg: 'Item tidak ditemukan.' };
}

function _toObjects(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  var headers = data[0];
  return data.slice(1).map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) { obj[h] = row[i]; });
    return obj;
  });
}


// ── Reminder Expired Credit H-3 ─────────────────────────────────────────────
// Jalankan via Time-driven trigger: setiap hari jam 08.00 WITA
// Setup: Apps Script > Triggers > Add trigger > reminderExpiredCredit > Time-driven > Day timer > 8am-9am
function reminderExpiredCredit() {
  var ss       = SpreadsheetApp.getActiveSpreadsheet();
  var memberSh = ss.getSheetByName(SH_MEMBERS);
  if (!memberSh) return;

  var today    = new Date();
  var todayStr = Utilities.formatDate(today, 'Asia/Makassar', 'yyyy-MM-dd');

  // Hitung tanggal H+3 dari sekarang
  var h3 = new Date(today);
  h3.setDate(h3.getDate() + 3);
  var h3Str = Utilities.formatDate(h3, 'Asia/Makassar', 'yyyy-MM-dd');

  var members = _toObjects(memberSh);
  var notified = 0;

  members.forEach(function(m) {
    var status = String(m['Status']||'').toLowerCase();
    if (status !== 'aktif') return;

    var sisaSesi = Number(m['Sisa Sesi']||0);
    if (sisaSesi <= 0) return;

    var expRaw = m['Tgl Expired'];
    var expStr = '';
    try {
      if (expRaw instanceof Date) {
        expStr = Utilities.formatDate(expRaw, 'Asia/Makassar', 'yyyy-MM-dd');
      } else {
        expStr = String(expRaw||'').trim();
      }
    } catch(e) { return; }

    if (!expStr || expStr === '') return;

    // Kirim reminder jika expired = H+3 dari hari ini
    if (expStr === h3Str) {
      var nama  = String(m['Nama']||'-');
      var noHP  = String(m['No HP']||'-');
      var paket = String(m['Tipe Paket']||'-');

      var msg = '⚠️ *Reminder Credit Hampir Expired*\n\nMember: *' + nama + '*\nHP: ' + noHP + '\nPaket: ' + paket + '\nSisa Sesi: *' + sisaSesi + ' sesi*\nExpired: *' + expStr + '* (3 hari lagi)\n\n_Silakan hubungi member untuk perpanjangan atau reminder booking._';

      sendTelegram(msg);
      notified++;
      Logger.log('Reminder dikirim ke ' + nama + ' (' + noHP + ') — exp: ' + expStr);
    }
  });

  Logger.log('reminderExpiredCredit selesai. ' + notified + ' reminder terkirim. Tanggal cek: H+3 = ' + h3Str);
}

function testTelegram() {
  sendTelegram('Test notif Love Flow Pilates ✅');
}