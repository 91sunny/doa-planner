/**
 * 도아의 쑥쑥 플래너 — 기록 저장 창구 (Google Apps Script)
 *
 * 1) 아래 FAMILY_KEY를 엄마만 아는 코드로 바꾸세요. (예: 'doa-hamster-0412')
 * 2) 배포 > 새 배포 > 유형: 웹 앱
 *    - 다음 사용자 인증 정보로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 3) 나온 웹 앱 URL(https://script.google.com/macros/s/.../exec)을 Claude에게 알려 주세요.
 * 4) (선택) 문제집 표지·목차 찾기: 알라딘 TTBKey를 아래 ALADIN_TTB_KEY에 넣고 다시 배포하세요.
 *
 * 기록은 이 스프레드시트의 'data' 시트(앱용)와 '날짜별 기록' 시트(엄마가 보기 편한 표)에 저장돼요.
 */
const FAMILY_KEY = '여기에-가족코드';
const ALADIN_TTB_KEY = ''; // 예: 'ttbxxxx1234001'

const COLS = ['days', 'books', 'workbooks', 'units', 'meta'];
const SUBJ = [['read', '독서'], ['kor', '국어'], ['math', '수학'], ['eng', '영어']];

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (FAMILY_KEY === '여기에-가족코드') return out({ ok: false, err: 'setup' });
    if (req.key !== FAMILY_KEY) return out({ ok: false, err: 'key' });
    if (req.a === 'load') return out({ ok: true, data: loadAll() });
    if (req.a === 'book') return out(bookSearch(String(req.q || '')));
    if (req.a === 'toc') return out(bookToc(String(req.isbn || '')));
    if (!COLS.includes(req.col) || !req.id || String(req.id).length > 80) return out({ ok: false, err: 'bad' });
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (req.a === 'put') {
        const json = JSON.stringify(req.data || {});
        if (json.length > 45000) return out({ ok: false, err: 'big' });
        upsert(req.col, String(req.id), json);
        if (req.col === 'days') writeDayRow(String(req.id), req.data || {});
        return out({ ok: true });
      }
      if (req.a === 'del') { remove(req.col, String(req.id)); return out({ ok: true }); }
    } finally { lock.releaseLock(); }
    return out({ ok: false, err: 'bad' });
  } catch (err) {
    return out({ ok: false, err: 'server', msg: String(err) });
  }
}

function doGet() {
  return out({ ok: true, hello: '도아의 쑥쑥 플래너 저장 창구가 잘 켜져 있어요' });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('data');
  if (!sh) { sh = ss.insertSheet('data'); sh.appendRow(['col', 'id', 'json', 'updated']); sh.setFrozenRows(1); }
  return sh;
}

function rows() {
  const sh = sheet();
  const n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, 3).getValues();
}

function loadAll() {
  const d = { days: {}, books: {}, workbooks: {}, units: {}, meta: {} };
  rows().forEach(r => { if (d[r[0]]) { try { d[r[0]][r[1]] = JSON.parse(r[2]); } catch (e) {} } });
  return d;
}

function upsert(col, id, json) {
  const sh = sheet();
  const all = rows();
  for (let i = 0; i < all.length; i++) {
    if (all[i][0] === col && String(all[i][1]) === id) {
      sh.getRange(i + 2, 3, 1, 2).setValues([[json, new Date()]]);
      return;
    }
  }
  sh.appendRow([col, id, json, new Date()]);
}

function remove(col, id) {
  const sh = sheet();
  const all = rows();
  for (let i = all.length - 1; i >= 0; i--) {
    if (all[i][0] === col && String(all[i][1]) === id) sh.deleteRow(i + 2);
  }
}

// 엄마가 보기 편한 표: 날짜 / 독서 / 국어 / 수학 / 영어 / 기분 / 한 줄
function writeDayRow(id, d) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('날짜별 기록');
  if (!sh) {
    sh = ss.insertSheet('날짜별 기록', 0);
    sh.appendRow(['날짜', '독서', '국어', '수학', '영어', '기분', '한 줄']);
    sh.setFrozenRows(1);
  }
  const s = d.s || {};
  const row = ["'" + id].concat(SUBJ.map(x => (s[x[0]] ? '✓' : ''))).concat([d.mood || '', d.note || '']);
  const n = sh.getLastRow();
  const ids = n < 2 ? [] : sh.getRange(2, 1, n - 1, 1).getDisplayValues().map(r => r[0]);
  const i = ids.indexOf(id);
  if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

// ---------- 알라딘: 문제집 찾기 / 목차 ----------
function aladin(path, params) {
  const q = Object.keys(params).map(k => k + '=' + encodeURIComponent(params[k])).join('&');
  const res = UrlFetchApp.fetch('https://www.aladin.co.kr/ttb/api/' + path + '?ttbkey=' + ALADIN_TTB_KEY + '&' + q, { muteHttpExceptions: true });
  const txt = res.getContentText().trim().replace(/;\s*$/, '');
  return JSON.parse(txt);
}
function httpsCover(u) { return String(u || '').replace(/^http:/, 'https:'); }

function bookSearch(q) {
  if (!ALADIN_TTB_KEY) return { ok: false, err: 'nokey' };
  if (!q) return { ok: true, items: [] };
  const j = aladin('ItemSearch.aspx', { Query: q, QueryType: 'Keyword', SearchTarget: 'Book', MaxResults: 8, start: 1, Cover: 'Big', output: 'js', Version: '20131101' });
  const items = (j.item || []).map(it => ({ title: it.title, author: it.author, publisher: it.publisher, cover: httpsCover(it.cover), isbn13: it.isbn13 || it.isbn }));
  return { ok: true, items: items };
}

function bookToc(isbn) {
  if (!ALADIN_TTB_KEY) return { ok: false, err: 'nokey' };
  if (!isbn) return { ok: true, toc: [] };
  const j = aladin('ItemLookUp.aspx', { ItemId: isbn, ItemIdType: isbn.length === 13 ? 'ISBN13' : 'ISBN', OptResult: 'Toc', Cover: 'Big', output: 'js', Version: '20131101' });
  const it = (j.item || [])[0] || {};
  const raw = (it.subInfo && it.subInfo.toc) || it.toc || '';
  const toc = String(raw)
    .replace(/<br\s*\/?>/gi, '\n').replace(/<\/p>/gi, '\n').replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .split('\n').map(x => x.trim()).filter(x => x && x.length < 80).slice(0, 120);
  return { ok: true, toc: toc };
}
