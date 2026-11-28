/**
 * =====================================================================
 *  Grade 6 Circuits & Arduino — Quiz score saver (Google Apps Script)
 * =====================================================================
 *  This script receives quiz scores from the webpage and saves them in a
 *  Google Sheet. It also sends back a leaderboard for the quiz screen.
 *
 *  SETUP (about 5 minutes, one time only)
 *  ---------------------------------------------------------------------
 *  1. Create a new Google Sheet (e.g. "G6 Arduino Quiz Scores").
 *  2. In the sheet: Extensions ▸ Apps Script.
 *  3. Delete everything in Code.gs and paste ALL of this file in. Save (💾).
 *  4. In the toolbar choose the function "setup" and press ▶ Run.
 *     Google will ask for permission → choose your school account →
 *     Advanced → "Go to … (unsafe)" → Allow.  (It is your own script.)
 *     This creates the "Scores" and "Summary" tabs.
 *  5. Deploy ▸ New deployment ▸ ⚙️ Select type ▸ Web app
 *        Description:     Quiz scores
 *        Execute as:      Me
 *        Who has access:  Anyone
 *     Press Deploy and COPY the "Web app URL" (ends in /exec).
 *  6. Open arduino-basics.html, find  CONFIG  near the top, and paste the
 *     URL into  SHEET_URL: '...'  — keep the quotes. Upload to GitHub.
 *  7. Test: play a quiz on the page → a new row appears in "Scores". 🎉
 *
 *  IF YOU EDIT THIS SCRIPT LATER: Deploy ▸ Manage deployments ▸ ✏️ Edit ▸
 *  Version: "New version" ▸ Deploy. (The URL stays the same.)
 *
 *  SHARED_KEY below must match SHARED_KEY in the webpage CONFIG. It stops
 *  random internet traffic from adding rows to your sheet.
 * =====================================================================
 */

const SHARED_KEY = 'g6-arduino-2026';   // must match CONFIG.SHARED_KEY in the webpage
const SCORES_SHEET = 'Scores';
const HEADERS = ['Timestamp', 'Name', 'Class', 'Quiz ID', 'Quiz', 'Score', 'Correct', 'Total', 'Percent', 'Seconds', 'Answers', 'Report ID'];

/** Run once from the editor to create and format the tabs. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SCORES_SHEET) || ss.insertSheet(SCORES_SHEET);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#1D2433').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, HEADERS.length, 120);
  sh.setColumnWidth(11, 260);
  sh.setColumnWidth(12, 110);
  sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  sh.getRange('I:I').setNumberFormat('0"%"');

  // Summary: best score per student for every quiz (updates automatically)
  let sum = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  sum.clear();
  sum.getRange('A1').setValue('Best score per student per quiz (updates automatically)').setFontWeight('bold');
  sum.getRange('A3').setFormula(
    '=IFERROR(QUERY(' + SCORES_SHEET + '!A:K,"select C, B, max(F) where B is not null group by C, B pivot E order by C, B label C \'Class\', B \'Name\'",1),"No scores yet")'
  );
  sum.getRange('3:3').setFontWeight('bold').setBackground('#FFF1C9');
  sum.setFrozenRows(3);
  SpreadsheetApp.getUi().alert('✅ Setup done! Now: Deploy ▸ New deployment ▸ Web app.');
}

/** Receives a score from the webpage. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.key !== SHARED_KEY) return json_({ ok: false, error: 'bad key' });

    const sh = getScoresSheet_();
    sh.appendRow([
      new Date(),
      clean_(d.name, 40),
      clean_(d.cls, 20),
      clean_(d.quizId, 20),
      clean_(d.quizTitle, 60),
      num_(d.score),
      num_(d.correct),
      num_(d.total),
      num_(d.percent),
      num_(d.seconds),
      clean_(d.answers, 300),
      clean_(d.reportId, 20)
    ]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** Sends the leaderboard: ?action=leaderboard&quiz=q1&cls=6A&key=... */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action !== 'leaderboard') return json_({ ok: true, message: 'Quiz score saver is running ✅' });
  if (p.key !== SHARED_KEY) return json_({ ok: false, error: 'bad key' });

  const values = getScoresSheet_().getDataRange().getValues().slice(1);
  const best = {};
  values.forEach(r => {
    const [ts, name, cls, quizId, quiz, score, , , percent] = r;
    if (String(quizId) !== String(p.quiz)) return;
    if (p.cls && String(cls) !== String(p.cls)) return;
    const k = String(name).toLowerCase() + '|' + cls;
    if (!best[k] || score > best[k].score) best[k] = { name: String(name), cls: String(cls), score: Number(score), percent: Number(percent) };
  });
  const rows = Object.values(best).sort((a, b) => b.score - a.score).slice(0, 10);
  return json_({ ok: true, rows });
}

/* ---------- helpers ---------- */
function getScoresSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SCORES_SHEET);
  if (!sh) { sh = ss.insertSheet(SCORES_SHEET); sh.appendRow(HEADERS); sh.setFrozenRows(1); }
  return sh;
}
function clean_(v, max) {
  // trims, limits length and blocks spreadsheet formulas (=, +, -, @)
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
