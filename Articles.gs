// =================================================================
// 📝 記事の一覧（Articles.gs）
// スプレッドシートの「記事」タブを読み、articles.json として GitHub に送ります。
// Gallery.gs の GALLERY（GITHUB_OWNER など）と、スクリプト プロパティの GITHUB_TOKEN を使います。
// 「トップの文」タブの A 列に、1行に1つずつ書いた文が、サイトのトップの一文になります。ページを開くたびに、どれかがランダムに出ます。
// セルの中で改行するには Alt+Enter（Mac は Option+Enter）。B 列にチェックを入れると、その文は出ません。
// 「記事」タブの列：A=日付、B=題名、C=URL、D=ひとこと説明、E=非表示（チェックを入れるとサイトに出ない）
// =================================================================
const ARTICLES = {
  SHEET_NAME: '記事',
  FILE_NAME: 'articles.json',
  TEXT_SHEET: 'トップの文',
  TEXT_FILE: 'site.json',
  LEAD_INITIAL: [
    'クロッキー教室は、絵をうまく描くための実習ではありません。\n「よく見る」ことを身につけるための時間です。',
    '他者のプロダクトを解凍するために描こう',
    '毎日、他人の絵を見よう。\nそして何かを描こう。'
  ]
};

// 一度だけ手動で実行：「記事」タブを作り、毎日午前3時半の自動更新を設定する
function setupArticles() {
  ensureArticlesSheet_();
  ensureTextSheet_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'publishArticles') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('publishArticles').timeBased().everyDays(1).atHour(3).nearMinute(30).create();
  Logger.log('「記事」「トップの文」タブと、毎日午前3時半の自動更新を設定しました');
}

// 「記事」タブがなければ、見出しの行つきで作る
function ensureArticlesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ARTICLES.SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ARTICLES.SHEET_NAME);
    sh.getRange(1, 1, 1, 5).setValues([['日付', '題名', 'URL', 'ひとこと説明', '非表示']]);
    sh.getRange(2, 5, 500, 1).insertCheckboxes();
    sh.getRange(2, 1, 500, 1).setNumberFormat('yyyy.MM.dd');
    sh.setFrozenRows(1);
  }
  return sh;
}

// 「トップの文」タブがなければ、最初の3つを入れて作る
function ensureTextSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ARTICLES.TEXT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ARTICLES.TEXT_SHEET);
    sh.getRange(1, 1, 1, 2).setValues([['トップの文（1行に1つ。開くたびに、どれかがランダムに出ます）', '非表示']]);
    const rows = ARTICLES.LEAD_INITIAL.map(function (s) { return [s]; });
    sh.getRange(2, 1, rows.length, 1).setValues(rows);
    sh.getRange(2, 2, 100, 1).insertCheckboxes();
    sh.getRange(2, 1, 100, 1).setWrap(true);
    sh.setColumnWidth(1, 520);
    sh.setFrozenRows(1);
  }
  return sh;
}

// 「トップの文」タブの内容を site.json として送る。1つもなければ、サイトは初期の文を使う
function publishSiteText_() {
  const sh = ensureTextSheet_();
  const last = sh.getLastRow();
  const rows = last >= 2 ? sh.getRange(2, 1, last - 1, 2).getValues() : [];
  const leads = [];
  rows.forEach(function (r) {
    const s = String(r[0]).trim();
    if (s && r[1] !== true) leads.push(s);
  });
  putGitHubFile_(ARTICLES.TEXT_FILE, JSON.stringify({ leads: leads }));
  Logger.log('トップの文を ' + leads.length + ' 件、送りました');
}

// 今すぐ反映したいときは、この関数を手動で実行する（夜間にも自動で動く）
function publishArticles() {
  const sh = ensureArticlesSheet_();
  const last = sh.getLastRow();
  const rows = last >= 2 ? sh.getRange(2, 1, last - 1, 5).getValues() : [];
  const list = [];
  rows.forEach(function (r) {
    const title = String(r[1]).trim();
    const url = String(r[2]).trim();
    if (!title || !/^https?:\/\//.test(url)) return;
    if (r[4] === true) return;
    let d = r[0];
    if (d instanceof Date) d = Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy.MM.dd');
    else d = String(d).trim().replace(/[\/-]/g, '.');
    list.push({ d: d, t: title, u: url, x: String(r[3]).trim() });
  });
  list.sort(function (a, b) { return b.d.localeCompare(a.d); });
  const json = JSON.stringify({
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'),
    articles: list
  });
  putGitHubFile_(ARTICLES.FILE_NAME, json);
  publishSiteText_();
  Logger.log('記事を ' + list.length + ' 件、GitHub に送りました');
}

// GitHub の指定ファイルを新規作成、または上書きする
function putGitHubFile_(fileName, json) {
  const token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('スクリプト プロパティに GITHUB_TOKEN が設定されていません。');
  const url = 'https://api.github.com/repos/' + GALLERY.GITHUB_OWNER + '/' + GALLERY.GITHUB_REPO + '/contents/' + fileName;
  const headers = {
    'Authorization': 'Bearer ' + token,
    'Accept': 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28'
  };
  let sha = null;
  const getRes = UrlFetchApp.fetch(url + '?ref=' + encodeURIComponent(GALLERY.GITHUB_BRANCH), {
    method: 'get', headers: headers, muteHttpExceptions: true
  });
  if (getRes.getResponseCode() === 200) sha = JSON.parse(getRes.getContentText()).sha;
  else if (getRes.getResponseCode() !== 404) throw new Error('GitHub確認エラー (' + getRes.getResponseCode() + '): ' + getRes.getContentText());
  const body = {
    message: 'Update ' + fileName + ' ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'),
    content: Utilities.base64Encode(json, Utilities.Charset.UTF_8),
    branch: GALLERY.GITHUB_BRANCH
  };
  if (sha) body.sha = sha;
  const putRes = UrlFetchApp.fetch(url, {
    method: 'put', contentType: 'application/json', headers: headers,
    payload: JSON.stringify(body), muteHttpExceptions: true
  });
  const code = putRes.getResponseCode();
  if (code !== 200 && code !== 201) throw new Error('GitHub送信エラー (' + code + '): ' + putRes.getContentText());
}
