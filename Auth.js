function detectRoleFromGidOrSheet_(sheetGid, sheetName, headers) {
  var nfpmGid = getNumericProp_('USER_NFPM_GID');
  var grfpmGid = getNumericProp_('USER_GRFPM_GID');
  var rfpmGid = getNumericProp_('USER_RFPM_GID');
  var creatorGid = getNumericProp_('USER_CREATOR_GID');
  var vendorGid = getNumericProp_('USER_VENDOR_GID');

  if (nfpmGid !== -1 && sheetGid === nfpmGid) return 'NFPM';
  if (grfpmGid !== -1 && sheetGid === grfpmGid) return 'GRFPM';
  if (rfpmGid !== -1 && sheetGid === rfpmGid) return 'RFPM';
  if (creatorGid !== -1 && sheetGid === creatorGid) return 'CREATOR';
  if (vendorGid !== -1 && sheetGid === vendorGid) return 'VENDOR';

  var sLow = String(sheetName || '').trim().toLowerCase();
  if (sLow === 'user_n' || sLow === 'nfpm' || sLow === 'nsm') return 'NFPM';
  if (sLow === 'user_g' || sLow === 'grfpm' || sLow === 'grsm') return 'GRFPM';
  if (sLow === 'user_r' || sLow === 'rfpm' || sLow === 'rsm') return 'RFPM';
  if (sLow === 'user_c' || sLow === 'creator' || sLow === 'ss') return 'CREATOR';
  if (sLow === 'user_v' || sLow === 'vendor') return 'VENDOR';

  if (headers.indexOf('list_nsm') !== -1) return 'NFPM';
  if (headers.indexOf('list_grsm') !== -1) return 'GRFPM';
  if (headers.indexOf('list_rsm') !== -1) return 'RFPM';
  if (headers.indexOf('user_create') !== -1 || headers.indexOf('list_ss') !== -1) return 'CREATOR';
  if (headers.indexOf('vendor_name') !== -1) return 'VENDOR';
  return '';
}

function normalizeRoleCode_(raw) {
  var r = String(raw || '').trim().toUpperCase();
  if (r === 'NSM') return 'NFPM';
  if (r === 'GRSM') return 'GRFPM';
  if (r === 'RSM') return 'RFPM';
  if (r === 'SS') return 'CREATOR';
  return r;
}

function authenticateUnifiedUser_(cleanId, forceRefresh) {
  var cache = CacheService.getScriptCache();
  var rawLow = String(cleanId || '').trim().toLowerCase();
  var normKey = rawLow.replace(/^0+/, '') || rawLow;
  var failKey = 'edi_login_fail_' + normKey;
  var failCount = parseInt(cache.get(failKey) || '0', 10);
  if (failCount >= 6) {
    return { success: false, message: 'Terlalu banyak percobaan gagal. Silakan coba lagi dalam 5 menit.' };
  }
  var cacheVer = getProp_('CACHE_VERSION', 'v15_final');
  var authKey = 'edi_auth_' + cacheVer + '_' + normKey;
  if (!forceRefresh) {
    var cachedAuth = cache.get(authKey);
    if (cachedAuth) {
      try { return JSON.parse(cachedAuth); } catch (e) {}
    }
  }
  var res = authenticateUnifiedUserUncached_(cleanId);
  if (res && res.success) {
    try { cache.remove(failKey); cache.put(authKey, JSON.stringify(res), 1800); } catch (e) {}
  } else {
    try { cache.put(failKey, String(failCount + 1), 300); } catch (e) {}
  }
  return res;
}

function authenticateUnifiedUserUncached_(cleanId) {
  var userSsId = getProp_('USER_SPREADSHEET_ID', '') || getProp_('DATA_SPREADSHEET_ID', '');
  if (!userSsId) {
    return { success: false, message: 'Properti Skrip USER_SPREADSHEET_ID belum diatur.' };
  }

  var ss = SpreadsheetApp.openById(userSsId);
  var allSheets = ss.getSheets();
  var target = String(cleanId).trim().toLowerCase();
  var targetNumeric = target.replace(/^0+/, '');

  var roleGids = [
    getNumericProp_('USER_NFPM_GID'),
    getNumericProp_('USER_GRFPM_GID'),
    getNumericProp_('USER_RFPM_GID'),
    getNumericProp_('USER_CREATOR_GID'),
    getNumericProp_('USER_VENDOR_GID')
  ];

  var orderedSheets = [];
  var addedGids = {};

  for (var g = 0; g < roleGids.length; g++) {
    if (roleGids[g] === -1 || isNaN(roleGids[g])) continue;
    for (var k = 0; k < allSheets.length; k++) {
      if (allSheets[k].getSheetId() === roleGids[g] && !addedGids[roleGids[g]]) {
        orderedSheets.push(allSheets[k]);
        addedGids[roleGids[g]] = true;
      }
    }
  }

  for (var s = 0; s < allSheets.length; s++) {
    var sh = allSheets[s];
    if (addedGids[sh.getSheetId()]) continue;
    var shNameLow = sh.getName().trim().toLowerCase();
    var validUserSheets = ['user_n', 'nfpm', 'nsm', 'user_g', 'grfpm', 'grsm', 'user_r', 'rfpm', 'rsm', 'user_c', 'creator', 'ss', 'user_v', 'vendor'];
    if (validUserSheets.indexOf(shNameLow) === -1) continue;
    orderedSheets.push(sh);
  }

  for (var idx = 0; idx < orderedSheets.length; idx++) {
    var sheet = orderedSheets[idx];
    var shId = sheet.getSheetId();
    var shName = sheet.getName();

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow <= 1 || lastCol < 1) continue;

    var vals = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    var h = vals[0].map(normalizeHeader_);

    var cId = findColIndex_(h, ['user_id', 'userid', 'id_user', 'id', 'kode', 'nik', 'nip']);
    if (cId === -1) continue;

    var cRole = findColIndex_(h, ['role', 'jabatan', 'level', 'posisi', 'akses']);
    var sheetInferredRole = detectRoleFromGidOrSheet_(shId, shName, h);
    if (cRole === -1 && !sheetInferredRole) continue;

    var cNsmCol = findColIndex_(h, ['list_nsm']);
    var cGrsmCol = findColIndex_(h, ['list_grsm']);
    var cRsmCol = findColIndex_(h, ['list_rsm']);
    var cCreatorCol = findColIndex_(h, ['user_create', 'list_ss']);
    var cVendorCol = findColIndex_(h, ['vendor_name']);
    var cGenericFilter = findColIndex_(h, ['filter_value', 'filter', 'area', 'scope', 'wilayah']);
    var cName = findColIndex_(h, ['nama', 'name', 'display_name', 'area_name', 'nama_user']);
    var cActive = findColIndex_(h, ['status', 'active', 'aktif', 'status_user']);

    var collectedFilters = [];
    var collectedSelfNames = [];
    var foundIdExact = '';
    var foundRole = '';
    var foundDispName = '';

    for (var i = 1; i < vals.length; i++) {
      var row = vals[i];
      var idVal = String(row[cId] || '').trim();
      if (!idVal) continue;

      var idLow = idVal.toLowerCase();
      var idNum = idLow.replace(/^0+/, '');
      if (idLow !== target && (!targetNumeric || idNum !== targetNumeric)) continue;

      if (cActive !== -1) {
        var st = String(row[cActive] || '').trim().toLowerCase();
        if (st === 'nonaktif' || st === 'non aktif' || st === 'inactive' || st === 'false' || st === '0' || st === 'tidak aktif') {
          continue;
        }
      }

      if (!foundIdExact) foundIdExact = idVal;

      var rRole = cRole !== -1 ? normalizeRoleCode_(row[cRole]) : sheetInferredRole;
      if (!foundRole) foundRole = rRole;

      var selfCol = -1;
      var scopeCols = [];

      if (rRole === 'NFPM') {
        selfCol = cNsmCol;
        if (cGrsmCol !== -1) scopeCols.push(cGrsmCol);
        if (cNsmCol !== -1) scopeCols.push(cNsmCol);
      } else if (rRole === 'GRFPM') {
        selfCol = cGrsmCol;
        if (cRsmCol !== -1) scopeCols.push(cRsmCol);
        if (cGrsmCol !== -1) scopeCols.push(cGrsmCol);
      } else if (rRole === 'RFPM') {
        selfCol = cRsmCol;
        if (cCreatorCol !== -1) scopeCols.push(cCreatorCol);
        if (cRsmCol !== -1) scopeCols.push(cRsmCol);
      } else if (rRole === 'CREATOR') {
        selfCol = cCreatorCol !== -1 ? cCreatorCol : cName;
        if (cCreatorCol !== -1) scopeCols.push(cCreatorCol);
        if (cVendorCol !== -1) scopeCols.push(cVendorCol);
      } else if (rRole === 'VENDOR') {
        selfCol = cVendorCol !== -1 ? cVendorCol : cCreatorCol;
        if (cVendorCol !== -1) scopeCols.push(cVendorCol);
        if (cCreatorCol !== -1) scopeCols.push(cCreatorCol);
      }

      if (selfCol !== -1) {
        var sVal = String(row[selfCol] || '').trim();
        if (sVal && collectedSelfNames.indexOf(sVal) === -1) {
          collectedSelfNames.push(sVal);
        }
      }

      var extractedVals = [];
      for (var sc = 0; sc < scopeCols.length; sc++) {
        var vCell = String(row[scopeCols[sc]] || '').trim();
        if (vCell) extractedVals.push(vCell);
      }
      if (extractedVals.length === 0 && cGenericFilter !== -1) {
        var gCell = String(row[cGenericFilter] || '').trim();
        if (gCell) extractedVals.push(gCell);
      }
      if (extractedVals.length === 0 && lastCol >= 2 && cId === 0) {
        var fCell = String(row[1] || '').trim();
        if (fCell) extractedVals.push(fCell);
      }

      for (var ev = 0; ev < extractedVals.length; ev++) {
        var parts = extractedVals[ev].split(/[;,|]+/).map(function(x) { return x.trim(); }).filter(Boolean);
        for (var p = 0; p < parts.length; p++) {
          if (collectedFilters.indexOf(parts[p]) === -1) {
            collectedFilters.push(parts[p]);
          }
        }
      }

      if (!foundDispName && cName !== -1) {
        foundDispName = String(row[cName] || '').trim();
      }
    }

    if (foundIdExact && foundRole) {
      var primarySelf = collectedSelfNames.length > 0
        ? collectedSelfNames.join(' · ')
        : (foundDispName || (collectedFilters.length > 0 ? collectedFilters.join(' · ') : foundIdExact));

      return {
        success: true,
        user: {
          userId: foundIdExact,
          displayName: primarySelf,
          primarySelfName: primarySelf,
          role: foundRole,
          filterList: collectedFilters
        }
      };
    }
  }

  return {
    success: false,
    message: 'User ID "' + cleanId + '" tidak terdaftar atau status tidak aktif.'
  };
}