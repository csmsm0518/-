// 타자 방어전 리더보드 — Google 스프레드시트용 Apps Script
// 스프레드시트에서 확장 프로그램 → Apps Script 를 열고, 이 파일 내용을 통째로 붙여 넣은 뒤
// 배포 → 새 배포 → 유형: 웹 앱, 실행 사용자: 나, 액세스 권한: 모든 사용자 로 배포하세요.

const LB_SHEET = '순위표';
const LOG_SHEET = '기록';
const SEASON = 'f26_';
const DIFFS = [['easy', '쉬움'], ['normal', '보통'], ['hard', '어려움'], ['chrono', '연대기'], ['org', '단체·인물']];
const LB_HEAD = ['id', '닉네임'].concat(DIFFS.map(d => d[1] + ' 최고')).concat(['마지막 갱신', 'data']);
const LOG_HEAD = ['시각', '닉네임', '모드', '점수', '맞힌 문제', '최대 연속', '속도', '범위', 'id'];
const DATA_COL = LB_HEAD.length; // data(JSON)는 맨 끝 열

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(head);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold');
  }
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function safe_(v) { // 수식 주입 방지
  v = String(v == null ? '' : v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
function nick_(v) { return safe_(String(v || '').replace(/\s+/g, ' ').trim().slice(0, 12)) || '익명'; }

function doGet() {
  const s = sheet_(LB_SHEET, LB_HEAD);
  const n = s.getLastRow();
  const rows = n > 1 ? s.getRange(2, 1, n - 1, DATA_COL).getValues() : [];
  const docs = [];
  rows.forEach(r => {
    if (!r[0]) return;
    let data = {};
    try { data = JSON.parse(r[DATA_COL - 1] || '{}'); } catch (e) {}
    data.nick = String(r[1] || data.nick || '익명').replace(/^'/, '');
    docs.push({ id: String(r[0]), data: data });
  });
  return out_({ ok: true, docs: docs });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const b = JSON.parse(e.postData.contents);
    const id = String(b.id || '');
    if (!/^[a-z0-9]{6,40}$/.test(id)) return out_({ ok: false, error: 'bad id' });

    if (b.action === 'log') {
      const name = (DIFFS.find(d => d[0] === b.diff) || [b.diff, String(b.diff)])[1];
      sheet_(LOG_SHEET, LOG_HEAD).appendRow([
        new Date(), nick_(b.nick), safe_(name), Number(b.score) || 0, Number(b.cleared) || 0,
        Number(b.combo) || 0, safe_(b.speed), Number(b.secs) || 0, id
      ]);
      return out_({ ok: true });
    }

    if (b.action === 'set') {
      const json = JSON.stringify(b.data || {});
      if (json.length > 6000) return out_({ ok: false, error: 'too big' });
      const data = JSON.parse(json);
      const s = sheet_(LB_SHEET, LB_HEAD);
      const best = DIFFS.map(d => {
        const x = data[SEASON + d[0]];
        return x && typeof x.score === 'number' ? x.score : '';
      });
      const row = [id, nick_(data.nick)].concat(best).concat([new Date(), json]);
      const n = s.getLastRow();
      const ids = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0])) : [];
      const i = ids.indexOf(id);
      if (i >= 0) s.getRange(i + 2, 1, 1, row.length).setValues([row]);
      else s.appendRow(row);
      return out_({ ok: true });
    }
    return out_({ ok: false, error: 'bad action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
