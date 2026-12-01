function processCreatorData_(docs, user) {
  var filterList = (user && user.filterList) || [];
  var uidLow = String((user && user.userId) || '').trim().toLowerCase();
  var rows = [];
  var creatorNames = {};

  for (var i = 0; i < docs.length; i++) {
    var doc = docs[i];
    var allowed = false;

    var docCreatorLow = String(doc.userCreate || '').trim().toLowerCase();
    var docSsLow = String(doc.ssArea || '').trim().toLowerCase();

    if (uidLow && (docCreatorLow.indexOf(uidLow) !== -1 || docSsLow.indexOf(uidLow) !== -1)) {
      allowed = true;
    } else if (matchesAnyScope_(doc.userCreate, filterList) || matchesAnyScope_(doc.ssArea, filterList)) {
      allowed = true;
    }

    if (allowed) {
      rows.push(doc.packedRow);
      if (doc.userCreate && doc.userCreate !== '-') {
        creatorNames[doc.userCreate] = true;
      } else if (doc.ssArea && doc.ssArea !== '-') {
        creatorNames[doc.ssArea] = true;
      }
    }
  }

  var keys = Object.keys(creatorNames);
  if (keys.length > 0) {
    user.displayName = keys.join(' · ');
  } else if (user && user.primarySelfName) {
    user.displayName = user.primarySelfName;
  }

  return rows;
}