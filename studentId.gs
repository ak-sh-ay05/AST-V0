/**
 * StudentIds.gs - gives new students a permanent ID such as MUM-2026-0056.
 *
 * Format: <centre code>-<year joined TEACH>-<4-digit number>
 *   - The centre code is the first 3 letters of the CentreName (Mumbai -> MUM, Pune -> PUN).
 *   - The year is the academic year the student joins (June to May, e.g. Dec 2026 -> 2026).
 *   - The ID never changes when the student moves from PY to FYJC, SYJC or TYBCOM,
 *     and an ID is never reused.
 *
 * How to use: add the new students to the Students tab with the StudentID cell left BLANK,
 * then choose fillMissingStudentIds in the function dropdown and click Run.
 */
function fillMissingStudentIds() {
  requireOwnerContext_();
  const sh = getSheet_('Students');
  const width = APP.SHEETS.Students.length;
  const values = readRows_(sh, width); // StudentID, StudentName, CentreID, ...
  const code = centreCodes_();
  const year = academicYearFor_(todayStr_()).slice(0, 4);

  // Highest number already used for each centre code and year.
  const highest = {};
  values.forEach(function (r) {
    const m = /^([A-Z]+)-(\d{4})-(\d{4})$/.exec(str_(r[0]).trim());
    if (!m) return;
    const k = m[1] + '-' + m[2];
    highest[k] = Math.max(highest[k] || 0, Number(m[3]));
  });

  const report = [], problems = [];
  values.forEach(function (r, i) {
    if (str_(r[0]).trim() || !str_(r[1]).trim()) return; // already has an ID, or an empty row
    const c = code[str_(r[2]).trim()];
    if (!c) { problems.push('Row ' + (i + 2) + ' (' + r[1] + '): unknown CentreID "' + r[2] + '"'); return; }
    const k = c + '-' + year;
    highest[k] = (highest[k] || 0) + 1;
    const id = k + '-' + ('000' + highest[k]).slice(-4);
    sh.getRange(i + 2, 1).setValue(id);
    report.push(id + '  ' + r[1]);
  });

  clearMasterCache_();
  if (!report.length && !problems.length) return 'No students with a blank StudentID were found.';
  return 'Assigned ' + report.length + ' new ID(s):\n' + report.join('\n') +
    (problems.length ? '\n\nNot assigned:\n' + problems.join('\n') : '');
}

/** CentreID -> 3-letter code from the centre name, e.g. CTR001 (Mumbai) -> MUM. */
function centreCodes_() {
  const out = {};
  getSheetData_('Centres').forEach(function (c) {
    const letters = str_(c.CentreName).toUpperCase().replace(/[^A-Z]/g, '');
    if (letters) out[str_(c.CentreID).trim()] = letters.slice(0, 3);
  });
  return out;
}
