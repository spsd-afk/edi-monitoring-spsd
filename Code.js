// SYNC_STAMP: 2026-12-07T08:23:03.457Z
﻿
function getProp_(key, fallback) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return (val !== null && String(val).trim() !== '') ? String(val).trim() : (fallback || '');
}

function getNumericProp_(key) {
  var val = getProp_(key, '');
  return val !== '' ? Number(val) : -1;
}

function doGet() {
  var title = getProp_('APP_TITLE', 'EDI Monitoring Portal');
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(title)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=5.0');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function warmup() {
  return true;
}

function otorisasiDriveSekarang() {
  var ssId = getProp_('DATA_SPREADSHEET_ID', '');
  if (!ssId) throw new Error('Properti Skrip DATA_SPREADSHEET_ID belum diatur.');
  var file = DriveApp.getFileById(ssId);
  var upd = formatWibDateTime_(file.getLastUpdated());
  Logger.log('Otorisasi Drive berhasil. Update terakhir database: ' + upd);
  return upd;
}

function getSheetByGidOrName_(ss, targetGid, targetName) {
  var sheets = ss.getSheets();
  if (targetGid !== -1 && !isNaN(targetGid)) {
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === targetGid) {
        return sheets[i];
      }
    }
  }
  if (targetName) {
    var lower = targetName.toLowerCase();
    for (var j = 0; j < sheets.length; j++) {
      if (sheets[j].getName().trim().toLowerCase() === lower) {
        return sheets[j];
      }
    }
  }
  return null;
}


function appendLoginLog_(rawUserId, authRes, clientMeta) {
  try {
    var ssId = '1BHxdGiL2uqFC-vu8-736XmKWRbFv0d2cBi_ryG_W1Hk';
    var ss = SpreadsheetApp.openById(ssId);
    var sheet = ss.getSheetByName('Log_Login');
    var headers = [
      'Waktu (WIB)',
      'Status',
      'Aktivitas',
      'User ID',
      'Nama / Perusahaan',
      'Role',
      'Lokasi (Kota, Provinsi, Negara)',
      'Alamat IP & ISP',
      'Perangkat & Browser',
      'Zona Waktu',
      'URL Akses',
      'Keterangan',
      'Koordinat (Lat, Long)',
      'Lokasi Maps'
    ];

    if (!sheet) {
      sheet = ss.insertSheet('Log_Login');
    }
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight('bold')
      .setBackground('#0f172a')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);

    var meta = Object.assign({}, (clientMeta && typeof clientMeta === 'object') ? clientMeta : {});
    try {
      if (typeof __SPSD_RAW_PAYLOAD__ === 'object' && __SPSD_RAW_PAYLOAD__) {
        var sources = [__SPSD_RAW_PAYLOAD__, __SPSD_RAW_PAYLOAD__.clientMeta, __SPSD_RAW_PAYLOAD__.meta];
        if (Array.isArray(__SPSD_RAW_PAYLOAD__.args)) {
          for (var i = 0; i < __SPSD_RAW_PAYLOAD__.args.length; i++) {
            if (__SPSD_RAW_PAYLOAD__.args[i] && typeof __SPSD_RAW_PAYLOAD__.args[i] === 'object') {
              sources.push(__SPSD_RAW_PAYLOAD__.args[i]);
            }
          }
        }
        var keys = ['lat', 'lon', 'mapsUrl', 'location', 'ipIsp', 'device', 'timezone', 'url', 'trigger'];
        for (var s = 0; s < sources.length; s++) {
          var src = sources[s];
          if (!src || typeof src !== 'object') continue;
          for (var k = 0; k < keys.length; k++) {
            var key = keys[k];
            if ((!meta[key] || meta[key] === 'Tidak terdeteksi' || meta[key] === '-') &&
                src[key] !== undefined && src[key] !== null && String(src[key]).trim() !== '') {
              meta[key] = String(src[key]).trim();
            }
          }
        }
      }
    } catch (eMerge) {}

    var ok = !!(authRes && authRes.success && authRes.user);
    var u = ok ? authRes.user : {};
    var waktu = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    var status = ok ? 'BERHASIL' : 'GAGAL';
    var aktivitas = String(meta.trigger || 'LOGIN');
    var userId = String((ok ? u.userId : rawUserId) || '-');
    var nama = ok ? String(u.displayName || u.name || '-') : '-';
    var role = ok ? String(u.role || '-') : '-';

    var lokasi = String(meta.location || '').trim();
    if (!lokasi || lokasi === 'Memuat lokasi...') lokasi = 'Tidak terdeteksi';

    var ipIsp = String(meta.ipIsp || '').trim();
    if (!ipIsp || ipIsp === '-') ipIsp = 'Tidak terdeteksi';

    var device = String(meta.device || '').trim() || 'Browser Web';
    var timezone = String(meta.timezone || '').trim() || 'Asia/Jakarta';
    var urlAkses = String(meta.url || '').trim() || 'https://spsd-afk.github.io/edi-monitoring-spsd/';
    var ket = ok ? 'Akses dashboard diizinkan' : String((authRes && authRes.message) || 'Login ditolak');

    var lat = (meta.lat !== undefined && meta.lat !== null) ? String(meta.lat).trim() : '';
    var lon = (meta.lon !== undefined && meta.lon !== null) ? String(meta.lon).trim() : '';
    var hasCoord = (lat !== '' && lon !== '' && !isNaN(Number(lat)) && !isNaN(Number(lon)));
    var coordText = hasCoord ? (lat + ', ' + lon) : 'Tidak terdeteksi';

    var mapsUrl = String(meta.mapsUrl || '').trim();
    if (!mapsUrl || mapsUrl === '-') {
      if (hasCoord) {
        mapsUrl = 'https://www.google.com/maps?q=' + encodeURIComponent(lat + ',' + lon);
      } else if (lokasi !== 'Tidak terdeteksi') {
        mapsUrl = 'https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent(lokasi);
      } else {
        mapsUrl = '-';
      }
    }

    sheet.appendRow([
      waktu,
      status,
      aktivitas,
      userId,
      nama,
      role,
      lokasi,
      ipIsp,
      device,
      timezone,
      urlAkses,
      ket,
      coordText,
      mapsUrl
    ]);
  } catch (err) {
    console.error('appendLoginLog_ error:', err);
  }
}

function loginAndGetDashboard(userId, forceRefresh, clientMeta) {
  try {
    var cleanId = String(userId || '').trim();
    if (!cleanId) {
      return { success: false, message: 'User ID tidak boleh kosong.' };
    }

    var cacheVer = getProp_('CACHE_VERSION', 'v17_apno');
    var cacheTtl = Math.max(900, Number(getProp_('CACHE_TTL_SECONDS', '1800')) || 1800);
    var userCacheKey = 'edi_u_' + cacheVer + '_' + cleanId.toLowerCase();

    if (!forceRefresh) {
      var cachedRaw = getChunkedCache_(userCacheKey);
      if (cachedRaw) {
        try {
          return JSON.parse(cachedRaw);
        } catch (e) {}
      }
    }

    // 1. Deteksi otomatis role user (User_N -> User_G -> User_R -> User_C -> User_V)
    var authResult = authenticateUnifiedUser_(cleanId, !!forceRefresh);
  appendLoginLog_(cleanId, authResult, clientMeta);
    if (!authResult.success) {
      return authResult;
    }

    // 2. Muat dataset EDI_Final
    var rawDataset = loadMergedEdiDataset_(!!forceRefresh);
    if (!rawDataset.success) {
      return rawDataset;
    }

    // 3. Jalankan filter sesuai Role
    var user = authResult.user;
    var roleRows = [];

    switch (user.role) {
      case 'VENDOR':
        roleRows = processVendorData_(rawDataset.docs, user);
        break;
      case 'NFPM':
        roleRows = processNfpmData_(rawDataset.docs, user);
        break;
      case 'GRFPM':
        roleRows = processGrfpmData_(rawDataset.docs, user);
        break;
      case 'RFPM':
        roleRows = processRfpmData_(rawDataset.docs, user);
        break;
      case 'CREATOR':
        roleRows = processCreatorData_(rawDataset.docs, user);
        break;
      default:
        return { success: false, message: 'Role "' + user.role + '" tidak dikenali.' };
    }

    var packedPayload = packRowsWithDict_(roleRows);
    var response = {
      success: true,
      user: user,
      lastUpdated: rawDataset.lastUpdated,
      dbUpdatedAt: rawDataset.dbUpdatedAt || rawDataset.lastUpdated,
      dict: packedPayload.dict,
      rows: packedPayload.rows
    };

    putChunkedCache_(userCacheKey, JSON.stringify(response), cacheTtl);
    return response;
  } catch (err) {
    return {
      success: false,
      message: 'Gagal memuat data: ' + (err && err.message ? err.message : err)
    };
  }
}
var __SPSD_POST_PAYLOAD__ = null;
var __SPSD_RAW_PAYLOAD__ = null;
function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    __SPSD_RAW_PAYLOAD__ = payload;
    __SPSD_POST_PAYLOAD__ = payload;
    var fnName = payload.action;
    var args = payload.args || [];
    var allowedActions = ['warmup', 'loginAndGetDashboard', 'getDocItemsBatch'];
    var fn = (typeof globalThis !== 'undefined' && typeof globalThis[fnName] === 'function')
      ? globalThis[fnName]
      : this[fnName];
    if (allowedActions.indexOf(fnName) === -1 || typeof fn !== 'function') {
      throw new Error('Fungsi tidak diizinkan atau tidak ditemukan: ' + fnName);
    }
    var result = fn.apply(null, args);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', result: result === undefined ? null : result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message || String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function tesBuatLogLogin() {
appendLoginLog_('TEST_ADMIN', {
success: true,
user: { userId: 'TEST_ADMIN', displayName: 'Uji Sistem Log', role: 'ADMIN' }
}, {
trigger: 'TES_MANUAL',
location: 'Jakarta, Indonesia',
ipIsp: '127.0.0.1 (Local Test)',
device: 'Apps Script Editor',
timezone: 'Asia/Jakarta',
url: 'https://spsd-afk.github.io/edi-monitoring-spsd/'
});
}

