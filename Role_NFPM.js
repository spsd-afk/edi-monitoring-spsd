function processNfpmData_(docs, user) {
  var filterList = (user && user.filterList) || [];
  var rows = [];
  var selfNames = {};

  for (var i = 0; i < docs.length; i++) {
    var doc = docs[i];
    var allowed = filterList.length === 0
      ? true
      : (matchesAnyScope_(doc.nsmArea, filterList) || matchesAnyScope_(doc.grsmArea, filterList));
    if (allowed) {
      rows.push(doc.packedRow);
      if (doc.nsmArea) selfNames[doc.nsmArea] = true;
    }
  }

  var keys = Object.keys(selfNames);
  if (keys.length > 0) user.displayName = keys.join(' · ');
  return rows;
}