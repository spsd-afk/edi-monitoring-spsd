function processVendorData_(docs, user) {
  var filterList = (user && user.filterList) || [];
  var uidLow = String((user && user.userId) || '').trim().toLowerCase();
  var rows = [];
  var selfNames = {};

  for (var i = 0; i < docs.length; i++) {
    var doc = docs[i];
    var allowed = false;

    var docVid = String(doc.vendorId || '').trim().toLowerCase();
    if (docVid && uidLow && docVid === uidLow) {
      allowed = true;
    } else if (matchesAnyScope_(doc.userCreate, filterList) || matchesAnyScope_(doc.ssArea, filterList)) {
      allowed = true;
    } else {
      var docVnameNorm = normalizeCompanyName_(doc.vendorName);
      for (var v = 0; v < filterList.length; v++) {
        var fRaw = String(filterList[v] || '').trim().toLowerCase();
        if (fRaw === 'all' || fRaw === 'semua') {
          allowed = true;
          break;
        }
        var fNorm = normalizeCompanyName_(filterList[v]);
        if (fNorm && docVnameNorm && (docVnameNorm === fNorm || docVnameNorm.indexOf(fNorm) !== -1 || fNorm.indexOf(docVnameNorm) !== -1)) {
          allowed = true;
          break;
        }
      }
    }

    if (allowed) {
      rows.push(doc.packedRow);
      if (doc.vendorName && doc.vendorName !== '-') {
        selfNames[doc.vendorName] = true;
      } else if (doc.userCreate && doc.userCreate !== '-') {
        selfNames[doc.userCreate] = true;
      }
    }
  }

  var keys = Object.keys(selfNames);
  if (keys.length > 0) user.displayName = keys.join(' · ');
  return rows;
}