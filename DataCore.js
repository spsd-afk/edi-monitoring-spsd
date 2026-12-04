function formatWibDateTime_(dateObj) {
  var months = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var wib = new Date(dateObj.getTime() + (7 * 3600000));
  var day = wib.getUTCDate();
  var mon = months[wib.getUTCMonth()];
  var year = wib.getUTCFullYear();
  var hh = wib.getUTCHours();
  var mm = wib.getUTCMinutes();
  return (day < 10 ? '0' + day : day) + ' ' + mon + ' ' + year + ', ' +
         (hh < 10 ? '0' + hh : hh) + ':' + (mm < 10 ? '0' + mm : mm) + ' WIB';
}

function getDatabaseLastUpdatedStr_(dataSsId) {
  var cacheVer = getProp_('CACHE_VERSION', 'v17_apno');
  var cacheKey = 'edi_db_last_upd_' + cacheVer;
  var cache = CacheService.getScriptCache();
  var cached = cache.get(cacheKey);
  if (cached) return cached;

  var str = '';
  try {
    var file = DriveApp.getFileById(dataSsId);
    var lastUpd = file.getLastUpdated();
    if (lastUpd) {
      str = formatWibDateTime_(lastUpd);
    }
  } catch (e) {
    try {
      var token = ScriptApp.getOAuthToken();
      var resp = UrlFetchApp.fetch(
        'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(dataSsId) + '?fields=modifiedTime&supportsAllDrives=true',
        {
          headers: { Authorization: 'Bearer ' + token },
          muteHttpExceptions: true
        }
      );
      if (resp.getResponseCode() === 200) {
        var meta = JSON.parse(resp.getContentText());
        if (meta && meta.modifiedTime) {
          str = formatWibDateTime_(new Date(meta.modifiedTime));
        }
      }
    } catch (e2) {}
  }

  if (str) {
    cache.put(cacheKey, str, 600);
    return str;
  }
  var fallbackStr = 'Perlu otorisasi Drive (Run otorisasiDriveSekarang)';
  cache.put(cacheKey, fallbackStr, 600);
  return fallbackStr;
}

function putChunkedCache_(cacheKey, jsonStr, ttlSec) {
  try {
    var cache = CacheService.getScriptCache();
    var blob = Utilities.newBlob(jsonStr, 'application/json', 'data.json');
    var gzBlob = Utilities.gzip(blob);
    var encoded = 'GZ:' + Utilities.base64Encode(gzBlob.getBytes());

    var chunkSize = 85000;
    var totalChunks = Math.ceil(encoded.length / chunkSize);
    if (totalChunks > 25) return false;
    var payload = {};
    payload[cacheKey + '_meta'] = String(totalChunks);
    for (var i = 0; i < totalChunks; i++) {
      payload[cacheKey + '_' + i] = encoded.slice(i * chunkSize, (i + 1) * chunkSize);
    }
    cache.putAll(payload, ttlSec || 1800);
    return true;
  } catch (e) {
    return false;
  }
}

function getChunkedCache_(cacheKey) {
  try {
    var cache = CacheService.getScriptCache();
    var meta = cache.get(cacheKey + '_meta');
    if (!meta) return null;
    var totalChunks = Number(meta);
    if (!totalChunks || totalChunks < 1) return null;
    var keys = [];
    for (var i = 0; i < totalChunks; i++) keys.push(cacheKey + '_' + i);
    var map = cache.getAll(keys);
    var parts = [];
    for (var j = 0; j < totalChunks; j++) {
      var part = map[cacheKey + '_' + j];
      if (!part) return null;
      parts.push(part);
    }
    var joined = parts.join('');
    if (joined.indexOf('GZ:') === 0) {
      var bytes = Utilities.base64Decode(joined.slice(3));
      var gzBlob = Utilities.newBlob(bytes, 'application/x-gzip');
      return Utilities.ungzip(gzBlob).getDataAsString('UTF-8');
    }
    return joined;
  } catch (e) {
    return null;
  }
}

function loadMergedEdiDataset_(forceRefresh) {
  var cacheVer = getProp_('CACHE_VERSION', 'v17_apno');
  var ttlSec = Math.max(900, Number(getProp_('CACHE_TTL_SECONDS', '1800')) || 1800);
  var cacheKey = 'edi_fast_final_' + cacheVer;

  if (forceRefresh) {
    try { CacheService.getScriptCache().remove('edi_db_last_upd_' + cacheVer); } catch (e) {}
  } else {
    var cachedRaw = getChunkedCache_(cacheKey);
    if (cachedRaw) {
      try {
        return JSON.parse(cachedRaw);
      } catch (e) {}
    }
  }

  var dataSsId = getProp_('DATA_SPREADSHEET_ID', '');
  if (!dataSsId) {
    return { success: false, message: 'Properti Skrip DATA_SPREADSHEET_ID belum diatur.' };
  }

  var dbUpdatedAt = getDatabaseLastUpdatedStr_(dataSsId);
  var ss = SpreadsheetApp.openById(dataSsId);
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var finalSheet = getSheetByGidOrName_(ss, getNumericProp_('FINAL_SHEET_GID'), 'EDI_Final');

  if (!finalSheet) {
    return { success: false, message: 'Tab EDI_Final tidak ditemukan.' };
  }

  var fVals = finalSheet.getDataRange().getValues();
  if (fVals.length <= 1) {
    return { success: false, message: 'Tab EDI_Final kosong.' };
  }

  var fh = fVals[0].map(normalizeHeader_);
  var fDoc = findColIndex_(fh, ['docno', 'doc_no', 'no_dokumen']);
  var fApno = findColIndex_(fh, ['apno', 'ap_no', 'no_ap']);
  var fKetAp = findColIndex_(fh, ['keterangan_ap', 'ket_ap']);
  var fApStart = findColIndex_(fh, ['ap_start']);
  var fApFinish = findColIndex_(fh, ['ap_finish']);
  var fValueAp = findColIndex_(fh, ['value_ap']);
  var fBrand = findColIndex_(fh, ['brand']);
  var fStatus = findColIndex_(fh, ['status', 'ket_dokumen', 'status_dokumen']);
  var fTgl = findColIndex_(fh, ['tgl_visit', 'tanggal_visit', 'visit_date']);
  var fBln = findColIndex_(fh, ['bulan', 'month']);
  var fThn = findColIndex_(fh, ['tahun', 'year']);
  var fUser = findColIndex_(fh, ['user_create', 'created_by', 'user']);
  var fNsm = findColIndex_(fh, ['list_nsm', 'nsm_area', 'nsm']);
  var fGrsm = findColIndex_(fh, ['list_grsm', 'grsm_area', 'grsm']);
  var fRsm = findColIndex_(fh, ['list_rsm', 'rsm_area', 'rsm']);
  var fSs = findColIndex_(fh, ['list_ss', 'ss_area', 'ss']);
  var fOut = findColIndex_(fh, ['outlet', 'nama_outlet']);
  var fVid = findColIndex_(fh, ['vendor_id', 'user_id', 'kode_vendor', 'id_vendor']);
  var fVname = findColIndex_(fh, ['vendor_name', 'vendor', 'nama_vendor']);
  var fStart = findColIndex_(fh, ['kontrak_starvalt', 'kontrak_start', 'start_date']);
  var fFinish = findColIndex_(fh, ['kontrak_finish', 'finish_date', 'end_date']);
  var fItemCnt = findColIndex_(fh, ['jml_item', 'item_count', 'total_item', 'count_item']);

  var fPvtMap = findColIndex_(fh, ['pvt_mapping']);
  var fPvtExc = findColIndex_(fh, ['pvt_execution']);
  var fPvtConf = findColIndex_(fh, ['pvt_confirmation']);
  var fMap = findColIndex_(fh, ['st_mapping', 'status_mapping']);
  var fExc = findColIndex_(fh, ['st_execution', 'status_execution']);
  var fConf = findColIndex_(fh, ['st_confirmation', 'status_confirmation']);
  var fFin = findColIndex_(fh, ['status_final', 'st_final', 'final_status']);

  var allDocs = [];

  for (var f = 1; f < fVals.length; f++) {
    var rowF = fVals[f];
    var dNo = fDoc !== -1 ? String(rowF[fDoc] || '').trim() : '';
    if (!dNo) continue;

    var stDoc = fStatus !== -1 ? String(rowF[fStatus] || '').trim().toUpperCase() : 'APPROVED';
    if (stDoc !== 'APPROVED') continue;

    var stMapVal = '-';
    if (fPvtMap !== -1 && rowF[fPvtMap] !== '' && rowF[fPvtMap] !== null) {
      stMapVal = parseNumberCell_(rowF[fPvtMap]) >= 1 ? 'Selesai' : 'Pending';
    } else if (fMap !== -1) {
      stMapVal = normalizeStageStatus_(rowF[fMap]);
    }

    var stExcVal = '-';
    if (fPvtExc !== -1 && rowF[fPvtExc] !== '' && rowF[fPvtExc] !== null) {
      stExcVal = parseNumberCell_(rowF[fPvtExc]) >= 1 ? 'Selesai' : 'Pending';
    } else if (fExc !== -1) {
      stExcVal = normalizeStageStatus_(rowF[fExc]);
    }

    var stConfVal = '-';
    if (fPvtConf !== -1 && rowF[fPvtConf] !== '' && rowF[fPvtConf] !== null) {
      stConfVal = parseNumberCell_(rowF[fPvtConf]) >= 1 ? 'Selesai' : 'Pending';
    } else if (fConf !== -1) {
      stConfVal = normalizeStageStatus_(rowF[fConf]);
    }

    var stFinVal = fFin !== -1 ? normalizeStageStatus_(rowF[fFin]) : '-';
    if (stFinVal === '-' && stMapVal !== '-' && stExcVal !== '-' && stConfVal !== '-') {
      stFinVal = (stMapVal === 'Selesai' && stExcVal === 'Selesai' && stConfVal === 'Selesai') ? 'Selesai' : 'Pending';
    }

    var tglVisit = fTgl !== -1 ? formatDateCell_(rowF[fTgl], tz) : '-';
    var bulan = fBln !== -1 ? String(rowF[fBln] || '-').trim() : '-';
    var tahun = fThn !== -1 ? String(rowF[fThn] || '-').trim() : '-';
    var userCreate = fUser !== -1 ? String(rowF[fUser] || '-').trim() : '-';
    var ssArea = fSs !== -1 ? String(rowF[fSs] || '').trim() : '';
    var rsmArea = fRsm !== -1 ? String(rowF[fRsm] || '').trim() : '';
    var grsmArea = fGrsm !== -1 ? String(rowF[fGrsm] || '').trim() : '';
    var nsmArea = fNsm !== -1 ? String(rowF[fNsm] || '').trim() : '';
    var outlet = fOut !== -1 ? String(rowF[fOut] || '-').trim() : '-';
    var vendorId = fVid !== -1 ? String(rowF[fVid] || '').trim() : '';
    var vendorName = fVname !== -1 ? String(rowF[fVname] || '-').trim() : '-';
    var kStart = fStart !== -1 ? formatDateCell_(rowF[fStart], tz) : '-';
    var kFinish = fFinish !== -1 ? formatDateCell_(rowF[fFinish], tz) : '-';
    var itemCnt = fItemCnt !== -1 ? parseNumberCell_(rowF[fItemCnt]) : 0;
    var apno = fApno !== -1 ? String(rowF[fApno] || '').trim() : '';
    var ketAp = fKetAp !== -1 ? String(rowF[fKetAp] || '').trim() : '';
    var apStart = fApStart !== -1 ? formatDateCell_(rowF[fApStart], tz) : '-';
    var apFinish = fApFinish !== -1 ? formatDateCell_(rowF[fApFinish], tz) : '-';
    var valueAp = fValueAp !== -1 ? parseNumberCell_(rowF[fValueAp]) : 0;
    var brand = fBrand !== -1 ? String(rowF[fBrand] || '').trim() : '';

    allDocs.push({
      docNo: dNo,
      tglVisit: tglVisit,
      bulan: bulan,
      tahun: tahun,
      ketDokumen: stDoc,
      userCreate: userCreate,
      ssArea: ssArea,
      rsmArea: rsmArea,
      grsmArea: grsmArea,
      nsmArea: nsmArea,
      outlet: outlet,
      vendorId: vendorId,
      vendorName: vendorName,
      kontrakStart: kStart,
      kontrakFinish: kFinish,
      packedRow: [
        dNo, tglVisit, bulan, tahun, stDoc,
        userCreate, ssArea, rsmArea, grsmArea, outlet,
        vendorName, kStart, kFinish, itemCnt,
        stMapVal, stExcVal, stConfVal, stFinVal, [], apno, ketAp, apStart, apFinish, valueAp, brand
      ]
    });
  }

  var nowWib = new Date(Date.now() + (7 * 3600000));
  var hh = nowWib.getUTCHours();
  var mm = nowWib.getUTCMinutes();
  var ssSec = nowWib.getUTCSeconds();
  var timeStr = (hh < 10 ? '0' + hh : hh) + ':' + (mm < 10 ? '0' + mm : mm) + ':' + (ssSec < 10 ? '0' + ssSec : ssSec);

  var fastResult = {
    success: true,
    lastUpdated: timeStr,
    dbUpdatedAt: dbUpdatedAt || timeStr,
    docs: allDocs
  };

  putChunkedCache_(cacheKey, JSON.stringify(fastResult), ttlSec);
  return fastResult;
}

function getDetailIndexMap_() {
  var cacheVer = getProp_('CACHE_VERSION', 'v17_apno');
  var ttlSec = Math.max(900, Number(getProp_('CACHE_TTL_SECONDS', '1800')) || 1800);
  var cacheKey = 'edi_detail_idx_' + cacheVer;

  var cachedRaw = getChunkedCache_(cacheKey);
  if (cachedRaw) {
    try {
      return JSON.parse(cachedRaw);
    } catch (e) {}
  }

  var dataSsId = getProp_('DATA_SPREADSHEET_ID', '');
  if (!dataSsId) return {};
  var ss = SpreadsheetApp.openById(dataSsId);
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var detailSheet = getSheetByGidOrName_(ss, getNumericProp_('DETAIL_SHEET_GID'), 'EDI_Detail');
  if (!detailSheet) return {};

  var dVals = detailSheet.getDataRange().getValues();
  var indexMap = {};
  if (dVals.length <= 1) return indexMap;

  var dh = dVals[0].map(normalizeHeader_);
  var cDoc = findColIndex_(dh, ['docno', 'doc_no', 'no_dokumen']);
  var cAct = findColIndex_(dh, ['type_act', 'typeact']);
  var cDeal = findColIndex_(dh, ['type_deal', 'typedeal']);
  var cQty = findColIndex_(dh, ['qty_deal', 'qtydeal']);
  var cEqty = findColIndex_(dh, ['execution_qty', 'exec_qty']);
  var cEdate = findColIndex_(dh, ['execution_date', 'exec_date']);
  var cCqty = findColIndex_(dh, ['confirmation_qty', 'conf_qty']);
  var cCdate = findColIndex_(dh, ['confirmation_date', 'conf_date']);
  var cSmap = findColIndex_(dh, ['st_mapping', 'status_mapping']);
  var cSexc = findColIndex_(dh, ['st_execution', 'status_execution']);
  var cSconf = findColIndex_(dh, ['st_confirmation', 'status_confirmation']);

  for (var i = 1; i < dVals.length; i++) {
    var r = dVals[i];
    var docNo = cDoc !== -1 ? String(r[cDoc] || '').trim() : '';
    if (!docNo) continue;

    if (!indexMap[docNo]) indexMap[docNo] = [];
    var typeDeal = cDeal !== -1 ? String(r[cDeal] || '-').trim() : '-';
    var rawMap = cSmap !== -1 ? String(r[cSmap] || '').trim() : '';
    var rawExc = cSexc !== -1 ? String(r[cSexc] || '').trim() : '';
    var rawConf = cSconf !== -1 ? String(r[cSconf] || '').trim() : '';
    var isNonStage = typeDeal.toUpperCase() === 'PKS' || (!rawMap && !rawExc && !rawConf);

    indexMap[docNo].push([
      cAct !== -1 ? String(r[cAct] || '-').trim() : '-',
      typeDeal,
      cQty !== -1 ? parseNumberCell_(r[cQty]) : 0,
      cEqty !== -1 ? parseNumberCell_(r[cEqty]) : 0,
      cEdate !== -1 ? formatDateCell_(r[cEdate], tz) : '-',
      cCqty !== -1 ? parseNumberCell_(r[cCqty]) : 0,
      cCdate !== -1 ? formatDateCell_(r[cCdate], tz) : '-',
      isNonStage ? '-' : normalizeStageStatus_(rawMap),
      isNonStage ? '-' : normalizeStageStatus_(rawExc),
      isNonStage ? '-' : normalizeStageStatus_(rawConf)
    ]);
  }

  putChunkedCache_(cacheKey, JSON.stringify(indexMap), ttlSec);
  return indexMap;
}

function getDocItemsBatch(docNos, userId) {
  if (!docNos || !docNos.length) return {};
  var cleanUserId = String(userId || '').trim();
  if (!cleanUserId) return {};

  var auth = authenticateUnifiedUser_(cleanUserId, false);
  if (!auth || !auth.success || !auth.user) return {};

  var allowedSet = null;
  if (auth.user.role !== 'NFPM') {
    var ds = loadMergedEdiDataset_(false);
    if (!ds || !ds.success) return {};
    var scopedRows = [];
    switch (auth.user.role) {
      case 'VENDOR':  scopedRows = processVendorData_(ds.docs, auth.user); break;
      case 'GRFPM':   scopedRows = processGrfpmData_(ds.docs, auth.user); break;
      case 'RFPM':    scopedRows = processRfpmData_(ds.docs, auth.user); break;
      case 'CREATOR': scopedRows = processCreatorData_(ds.docs, auth.user); break;
      default: return {};
    }
    allowedSet = {};
    for (var s = 0; s < scopedRows.length; s++) {
      var rItem = scopedRows[s];
      var dNo = Array.isArray(rItem) ? rItem[0] : (rItem && rItem.docNo);
      if (dNo) {
        allowedSet[String(dNo).trim()] = true;
      }
    }
  }

  var indexMap = getDetailIndexMap_();
  var result = {};
  var limit = Math.min(docNos.length, 100);
  for (var t = 0; t < limit; t++) {
    var key = String(docNos[t] || '').trim();
    if (!key) continue;
    if (allowedSet && !allowedSet[key]) continue;
    result[key] = indexMap[key] || [];
  }
  return result;
}

function matchesAnyScope_(docVal, filterList) {
  if (!filterList || filterList.length === 0) return false;
  var target = String(docVal || '').trim().toLowerCase();
  if (!target) return false;

  for (var i = 0; i < filterList.length; i++) {
    var f = String(filterList[i] || '').trim().toLowerCase();
    if (!f) continue;
    if (f === 'all' || f === 'semua' || target === f) return true;
  }
  return false;
}

function normalizeHeader_(v) {
  return String(v || '').trim().toLowerCase().replace(/\s+/g, '_');
}

function normalizeCompanyName_(v) {
  return String(v || '').toLowerCase().replace(/\b(pt|cv|ud|pd|tbk)\b\.?/g, ' ').replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
}

function findColIndex_(h, c) {
  for (var i = 0; i < c.length; i++) {
    var idx = h.indexOf(c[i]);
    if (idx !== -1) return idx;
  }
  return -1;
}

function normalizeStageStatus_(v) {
  var s = String(v || '').trim().toLowerCase();
  return (!s || s === '-') ? '-' : (s === 'selesai' ? 'Selesai' : 'Pending');
}

function formatDateCell_(v, tz) {
  if (!v) return '-';
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    var d = new Date(v.getTime() + (7 * 3600000));
    var y = d.getUTCFullYear();
    var m = d.getUTCMonth() + 1;
    var day = d.getUTCDate();
    return y + '-' + (m < 10 ? '0' + m : m) + '-' + (day < 10 ? '0' + day : day);
  }
  return String(v).trim() || '-';
}

function parseNumberCell_(v) {
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  var n = Number(String(v || '').trim().replace(/\./g, '').replace(/,/g, '.'));
  return isNaN(n) ? 0 : n;
}

function encodeStageFlag_(v) {
  if (v === 'Selesai') return 1;
  if (v === 'Pending') return 0;
  return -1;
}

function packRowsWithDict_(rows) {
  var dict = [];
  var map = Object.create(null);
  function intern(val) {
    var s = (val === null || val === undefined) ? '' : String(val);
    var idx = map[s];
    if (idx === undefined) {
      idx = dict.length;
      dict.push(s);
      map[s] = idx;
    }
    return idx;
  }
  var compact = new Array(rows.length);
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    compact[i] = [
      r[0],
      intern(r[1]), intern(r[2]), intern(r[3]), intern(r[4]),
      intern(r[5]), intern(r[6]), intern(r[7]), intern(r[8]),
      intern(r[9]), intern(r[10]), intern(r[11]), intern(r[12]),
      r[13],
      encodeStageFlag_(r[14]), encodeStageFlag_(r[15]),
      encodeStageFlag_(r[16]), encodeStageFlag_(r[17]),
      intern(r[19] || ''), intern(r[20] || ''), intern(r[21] || ''), intern(r[22] || ''), r[23] || 0, intern(r[24] || '')
    ];
  }
  return { dict: dict, rows: compact };
}
