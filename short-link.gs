// ===== اللينك القصير =====
// 1) ضيف السطرين دول جوه doPost، بعد سطر JSON.parse على طول:
//    if (d.action === 'save') return reply({id: saveGift(d.g)});
//    if (d.action === 'load') return reply({g: loadGift(d.id)});
// 2) الصق الدالتين دول في آخر السكريبت:

function linksSheet() {
  const ss = SpreadsheetApp.openByUrl(SHEET);
  return ss.getSheetByName('links') || ss.insertSheet('links', ss.getNumSheets());
}

function saveGift(g) {
  if (typeof g !== 'string' || g.length > 20000 || !/^[A-Za-z0-9_-]+$/.test(g)) return '';
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const id = Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    linksSheet().appendRow(["'" + id, "'" + g, new Date()]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function loadGift(id) {
  if (!/^[a-z0-9]{8}$/.test(String(id))) return '';
  const cell = linksSheet().getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
  return cell ? String(cell.offset(0, 1).getValue()) : '';
}
