function processGrfpmData_(docs, user) {
  var filterList = (user && user.filterList) || [];
  var rows = [];
  var selfNames = {};

  for (var i = 0; i < docs.length; i++) {
    var doc = docs[i];
    var allowed = matchesAnyScope_(doc.grsmArea, filterList) || matchesAnyScope_(doc.rsmArea, filterList);
    if (allowed) {
      rows.push(doc.packedRow);
      if (doc.grsmArea) selfNames[doc.grsmArea] = true;
    }
  }

  var keys = Object.keys(selfNames);
  if (keys.length > 0) user.displayName = keys.join(' · ');
  return rows;
}