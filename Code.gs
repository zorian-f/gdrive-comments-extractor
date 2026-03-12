// Keeps required OAuth scopes active — do not remove
const _SCOPE = 'https://www.googleapis.com/auth/drive.readonly';

const SHEET_NAME = 'Comments';
const HEADERS = ['Quoted Text', 'Comment / Reply', 'Author', 'Created', 'Doc URL', 'Doc ID'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Comments Extractor')
    .addItem('Extract from URL…', 'showDialog')
    .addSeparator()
    .addItem('Schedule daily refresh', 'scheduleDailyRefresh')
    .addItem('Remove schedule', 'removeSchedule')
    .addToUi();
}

// ─── Main extraction ──────────────────────────────────────────────────────────

function extractComments(docUrl) {
  const docId = parseDocId(docUrl);
  if (!docId) throw new Error(`Could not parse a doc ID from: ${docUrl}`);

  const rows = [];
  let pageToken;

  do {
    let res;
    try {
      const params = [
        `fields=nextPageToken,items(createdDate,content,context/value,author/displayName,replies(createdDate,content,author/displayName))`,
        `maxResults=100`,
        `supportsAllDrives=true`,
        ...(pageToken ? [`pageToken=${pageToken}`] : []),
      ].join('&');

      const response = UrlFetchApp.fetch(
        `https://www.googleapis.com/drive/v2/files/${docId}/comments?${params}`,
        { headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` } }
      );
      res = JSON.parse(response.getContentText());
    } catch (e) {
      throw new Error(`Drive API error for ${docId}: ${e.message}`);
    }

    for (const c of res.items ?? []) {
      rows.push([
        c.context?.value ?? '',
        c.content,
        c.author?.displayName ?? 'Unknown',
        new Date(c.createdDate),
        docUrl,
        docId,
      ]);
      for (const r of c.replies ?? []) {
        rows.push([
          '',
          `    ↳ ${r.content}`,
          r.author?.displayName ?? 'Unknown',
          new Date(r.createdDate),
          docUrl,
          docId,
        ]);
      }
    }

    pageToken = res.nextPageToken;
  } while (pageToken);

  return rows;
}

function writeToSheet(rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  } else {
    sheet.clearContents();
  }

  sheet.appendRow(HEADERS);
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setFontWeight('bold')
    .setBackground('#4a86e8')
    .setFontColor('#ffffff');

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
  }

  sheet.autoResizeColumns(1, HEADERS.length);
  sheet.setFrozenRows(1);
  return rows.length;
}

// ─── UI ───────────────────────────────────────────────────────────────────────

function showDialog() {
  const html = HtmlService.createHtmlOutput(`
    <style>
      body { font-family: Arial, sans-serif; padding: 16px; }
      input { width: 100%; padding: 8px; margin: 8px 0; box-sizing: border-box; border: 1px solid #ccc; border-radius: 4px; }
      button { padding: 10px 20px; background: #4a86e8; color: white; border: none; border-radius: 4px; cursor: pointer; }
      button:hover { background: #2a66c8; }
      #status { margin-top: 12px; font-size: 13px; color: #555; }
    </style>
    <h3 style="margin-top:0">Extract Google Doc Comments</h3>
    <label>Google Doc URL or ID</label>
    <input id="url" type="text" placeholder="https://docs.google.com/document/d/…" autofocus />
    <button onclick="run()">Extract</button>
    <div id="status"></div>
    <script>
      function run() {
        const url = document.getElementById('url').value.trim();
        if (!url) return;
        document.getElementById('status').textContent = 'Extracting…';
        google.script.run
          .withSuccessHandler(n => {
            document.getElementById('status').textContent = n + ' rows written to the Comments sheet.';
          })
          .withFailureHandler(e => {
            document.getElementById('status').textContent = '❌ ' + e.message;
          })
          .runFromDialog(url);
      }
    </script>
  `)
    .setWidth(420)
    .setHeight(220);

  SpreadsheetApp.getUi().showModalDialog(html, 'Extract Comments');
}

function runFromDialog(docUrl) {
  const rows = extractComments(docUrl);
  return writeToSheet(rows);
}

// ─── Automation ───────────────────────────────────────────────────────────────

function scheduleDailyRefresh() {
  const ui = SpreadsheetApp.getUi();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    ui.alert('Extract at least one doc first so the scheduler knows which docs to refresh.');
    return;
  }

  const urlCol = sheet.getRange(2, 5, sheet.getLastRow() - 1, 1).getValues().flat();
  const urls = [...new Set(urlCol.filter(Boolean))];
  PropertiesService.getScriptProperties().setProperty('WATCHED_URLS', JSON.stringify(urls));

  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'dailyRefresh')
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('dailyRefresh').timeBased().everyDays(1).atHour(7).create();
  ui.alert(`Scheduled! ${urls.length} doc(s) will refresh every day at ~7 AM.`);
}

function dailyRefresh() {
  const raw = PropertiesService.getScriptProperties().getProperty('WATCHED_URLS');
  if (!raw) return;
  const urls = JSON.parse(raw);
  const allRows = urls.flatMap(url => {
    try { return extractComments(url); }
    catch (e) { console.error(url, e); return []; }
  });
  writeToSheet(allRows);
}

function removeSchedule() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'dailyRefresh')
    .forEach(t => ScriptApp.deleteTrigger(t));
  SpreadsheetApp.getUi().alert('Daily refresh removed.');
}

// ─── Helpers ──────────────────────────────────────────────────────────────────

function parseDocId(input) {
  const m = input.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{25,}$/.test(input.trim())) return input.trim();
  return null;
}
