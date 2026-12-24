// 실시간 가계부 — 앱 안에서 도는 엔진 (버전 6ebd20a). build.mjs 가 만든 파일이라 고치지 마세요.
/*
 * 실시간 가계부 — 구글 시트에 직접 읽고 쓰는 방식(Apps Script 없이)의 바탕
 *
 * server.js 는 구글 Apps Script 의 SpreadsheetApp · PropertiesService · UrlFetchApp … 을 불러 씁니다.
 * 여기서는 그 이름들을 똑같은 모양으로 내어 주되, 실제로는 메모리에 올려 둔 시트 사본을 고치고
 * 구글 시트 API 로 한 번에 반영합니다. 그래서 server.js 를 한 글자도 바꾸지 않고 앱 안에서 돌릴 수 있어요.
 *
 *   pull()  시트의 모든 탭 값을 읽어 사본을 만듦 (탭 목록 1회 + values:batchGet 1회)
 *   (실행)  server.js 가 사본을 고침. 고친 내용은 차례대로 요청 목록에 쌓임
 *   push()  쌓인 것을 batchUpdate 한 번으로 보냄 (차례대로, 모두 되거나 모두 안 되거나).
 *           읽은 뒤에 다른 기기가 먼저 저장했으면 하나도 적히지 않고 'conflict' 로 알려 줘요(아래 '저장 순서표')
 *
 * 값은 넣은 그대로 저장합니다(글자는 글자로: 날짜·숫자로 바뀌지 않아요). 바뀌지 않은 칸은 쓰지 않으니,
 * 사용자가 시트에 더한 칸이나 수식은 그대로 남아요.
 *
 * host: { http({ method, url, headers, contentType, body }) → { code, text },  token() → 글자,  uuid() → 글자,  sleep(ms)(없어도 됨) }
 *       http 는 기다렸다가 답을 돌려주는(동기) 함수여야 해요. 브라우저에서는 워커 안의 XMLHttpRequest 로 만들어요.
 */
function MTGas(host) {
  'use strict';
  var SHEETS_API = 'https://sheets.googleapis.com/v4/spreadsheets';
  var DRIVE_API = 'https://www.googleapis.com/drive/v3/files';
  var SYS_SHEET = '시스템';                                   // 숨긴 탭: 기기끼리 함께 봐야 하는 값(시세를 받은 때 등)
  var TURN_SHEET = '저장번호', TURN_ROWS = 1000;              // 숨긴 탭: 저장 순서표(아래 send 에서 설명)
  var TURN_NOTE = '여러 기기가 한꺼번에 저장할 때 서로 덮어쓰지 않게 앱이 쓰는 탭이에요. 지워도 다시 만들어져요.';
  var LOCAL_PROPS = { VERSION: 1, SHEET_ID: 1, WEB_URL: 1 }; // 시트에 두지 않고 이 기기에서만 쓰는 값
  var LEDGER_TAG = 'mtLedger';                                // 이 앱이 만든 가계부 시트라는 표시(다른 기기에서 다시 찾을 때)

  var book = null;        // 지금 열어 둔 시트 사본
  var reqs = [];          // push 때 보낼 요청들(차례대로)
  var localProps = {};    // 이 기기에서만 쓰는 속성
  var cache = {};         // CacheService 대역: { key: { v, until } }
  var cacheWas = null;    // 이번 일을 시작할 때의 cache(저장이 안 됐으면 이 모습으로 되돌려요)
  var clash = false;      // 읽은 뒤에 다른 기기가 먼저 저장했는지(새로 읽을 때까지 아무것도 보내지 않아요)
  var applied = 0;        // 새로 읽은 뒤로 시트에 정말 적힌 횟수(시세를 받을 때는 중간에 한 번 보내요)
  var doubt = '';         // 보냈는데 적혔는지 끝내 알 수 없었던 저장의 표시
  var lost = null;        // 보내다 실패한 까닭(server.js 가 중간 오류를 넘기고 이어 가도, 화면에는 이 까닭을 알려요)
  var stats = { pulls: 0, pushes: 0, gets: 0, posts: 0 };

  // ---------------------------------------------------------------------------
  // 구글 API 부르기
  // ---------------------------------------------------------------------------
  function fail(code, message, extra) {
    var e = new Error(message);
    e.mt = code;
    if (extra) e.detail = String(extra).slice(0, 300);
    return e;
  }
  // 잠깐 쉬기. 워커 안이라 그냥 기다려도 화면은 멈추지 않아요(시험에서는 host.sleep 으로 바꿔 끼워요)
  function sleep(ms) { if (host.sleep) { host.sleep(ms); return; } var until = Date.now() + ms, guard = 0; while (Date.now() < until && guard++ < 2e9) { /* 기다림 */ } }
  var FULL_TEXT = '구글 저장 공간(사진·메일과 함께 쓰는 공간)이 꽉 차서 적지 못했어요. 구글 드라이브에서 공간을 조금 비운 뒤 다시 해 주세요.';
  /** 적기를 거절당했을 때: 저장 공간이 꽉 차서인지 드라이브에 물어봐요(꽉 차면 구글이 시트를 만들지도 고치지도 못하게 해요) */
  function isFull() {
    try {
      var r = host.http({ method: 'GET', url: 'https://www.googleapis.com/drive/v3/about?fields=' + encodeURIComponent('storageQuota(limit,usage)'), headers: { Authorization: 'Bearer ' + host.token() }, contentType: '', body: null });
      var q = (JSON.parse(r.text) || {}).storageQuota || {};
      return Number(q.limit) > 0 && Number(q.usage) >= Number(q.limit);
    } catch (e) { return false; }
  }
  function explain(code, text) {
    if (code === 0) return fail('offline', '인터넷에 연결되어 있지 않아요.');
    if (code === 401) return fail('auth', '구글 로그인이 만료됐어요. 다시 로그인해 주세요.');
    if (code === 403 && /SERVICE_DISABLED|accessNotConfigured|has not been used in project/i.test(text)) {
      return fail('setup', '구글 시트·드라이브 API 가 아직 꺼져 있어요. 앱을 만든 사람이 구글 클라우드에서 켜 줘야 해요.', text);
    }
    if (code === 403 && /storageQuota|storage quota|storage limit/i.test(text)) return fail('full', FULL_TEXT, text);
    if (code === 403 && /rateLimit|userRateLimit/i.test(text)) return fail('busy', '구글이 잠시 쉬어 가라고 해요. 조금 뒤 다시 해 주세요.', text);
    if (code === 403 && /domainPolicy|administrator/i.test(text)) return fail('denied', '회사·학교 구글 계정은 관리자가 막아 두었어요. 개인 구글 계정으로 로그인해 주세요.', text);
    if (code === 403 && /insufficient|ACCESS_TOKEN_SCOPE|PERMISSION_DENIED/i.test(text)) return fail('auth', '이 가계부 시트를 쓸 권한이 없어요. 다시 로그인해 주세요.', text);
    if (code === 404) return fail('gone', '가계부 시트를 찾지 못했어요. 지워졌거나 다른 구글 계정의 시트예요.', text);
    if (code === 429) return fail('busy', '구글이 잠시 쉬어 가라고 해요. 조금 뒤 다시 해 주세요.', text);
    return fail('api', '구글 시트에 닿지 못했어요 (' + code + '). 잠시 뒤 다시 해 주세요.', text);
  }
  /** method: GET 은 잠깐 막히면(429·5xx) 두 번까지 다시, 고치는 요청은 429 일 때만 다시(두 번 적히지 않게. 시트 저장은 send 가 따로 살펴요) */
  function gapi(method, url, body) {
    var last = null;
    for (var attempt = 0; attempt < 3; attempt++) {
      if (attempt) sleep(500 * attempt * attempt);
      var r = host.http({
        method: method, url: url, headers: { Authorization: 'Bearer ' + host.token() },
        contentType: body === undefined ? '' : 'application/json', body: body === undefined ? null : JSON.stringify(body)
      });
      if (method === 'GET') stats.gets++; else stats.posts++;
      if (r.code >= 200 && r.code < 300) {
        try { if (r.text || method !== 'GET') return r.text ? JSON.parse(r.text) : {}; } catch (e) { if (method !== 'GET') return {}; }
        r = { code: 0, text: '' };   // 읽는 도중에 끊긴 답: 빈 시트로 여기지 않고, 못 받은 것으로 봐요
      }
      last = r;
      var again = r.code === 429 || (method === 'GET' && (r.code >= 500 || r.code === 0));
      if (!again) break;
    }
    var err = explain(last.code, last.text || '');
    // 읽기는 되는데 적기만 거절됐으면 로그인 문제가 아니에요(다시 로그인해도 그대로라서)
    if (last.code === 403 && method !== 'GET' && (err.mt === 'auth' || err.mt === 'api') && !/insufficient|ACCESS_TOKEN_SCOPE/i.test(last.text || '')) {
      err = isFull() ? fail('full', FULL_TEXT, last.text) : fail('denied', '구글이 가계부 시트에 적지 못하게 했어요. 구글 저장 공간이 꽉 찼는지 보고, 잠시 뒤 다시 해 주세요.', last.text);
    }
    err.http = last.code;
    throw err;
  }

  // ---------------------------------------------------------------------------
  // 시트 사본
  // ---------------------------------------------------------------------------
  function blank(v) { return v === '' || v === null || v === undefined; }
  function Sheet(p) {
    this.id = p.sheetId; this.name = p.title; this.rows = [];
    this.maxRows = p.rows || 1000; this.maxCols = p.cols || 26;
    this.frozen = p.frozen || 0; this.hidden = !!p.hidden;
    this.todo = {};         // 아직 요청으로 만들지 않은 칸 쓰기: { 줄번호: { 칸번호: 값 } } (0부터)
    this.fx = {};           // 이번에 수식을 넣은 칸: 'r,c' → 수식
    this.calc = false;      // 이 탭에 수식을 보낸 적이 있는지(값이 늦게 계산될 수 있어서 flush 때마다 다시 읽어요)
  }
  Sheet.prototype.getName = function () { return this.name; };
  Sheet.prototype.getSheetId = function () { return this.id; };
  Sheet.prototype.getMaxRows = function () { return this.maxRows; };
  Sheet.prototype.getMaxColumns = function () { return this.maxCols; };
  Sheet.prototype.getLastRow = function () {
    for (var r = this.rows.length; r >= 1; r--) { var row = this.rows[r - 1]; if (row) for (var i = 0; i < row.length; i++) if (!blank(row[i])) return r; }
    return 0;
  };
  Sheet.prototype.getLastColumn = function () {
    var m = 0;
    this.rows.forEach(function (row) { if (row) for (var i = row.length - 1; i >= m; i--) if (!blank(row[i])) { m = i + 1; break; } });
    return m;
  };
  Sheet.prototype.at = function (r, c) { var row = this.rows[r - 1]; var v = row ? row[c - 1] : ''; return blank(v) ? '' : v; };
  Sheet.prototype.getRange = function (r, c, nr, nc) {
    if (typeof r !== 'number') throw new Error('범위는 숫자(줄, 칸, 줄 수, 칸 수)로만 가리킬 수 있어요');
    nr = nr === undefined ? 1 : nr; nc = nc === undefined ? 1 : nc;
    if ([r, c, nr, nc].some(function (x) { return Math.floor(x) !== x; })) throw new Error('범위 값이 정수가 아니에요: ' + [r, c, nr, nc]);
    if (nr < 1) throw new Error('The number of rows in the range must be at least 1.');
    if (nc < 1) throw new Error('The number of columns in the range must be at least 1.');
    if (r < 1 || c < 1 || r + nr - 1 > this.maxRows || c + nc - 1 > this.maxCols) {
      throw new Error('The coordinates of the range are outside the dimensions of the sheet. (' + this.name + ' ' + [r, c, nr, nc] + ' / ' + this.maxRows + 'x' + this.maxCols + ')');
    }
    return new Range(this, r, c, nr, nc);
  };
  /** 칸 하나 쓰기: 사본을 고치고, 값이 정말 바뀐 칸만 보낼 것으로 적어 둬요 */
  Sheet.prototype.put = function (r, c, v) {
    var val = v, f = '';
    if (val === null || val === undefined) val = '';
    if (typeof val === 'string') {
      if (val.charAt(0) === '=') { f = val; val = ''; }                 // 수식: 값은 다음에 읽을 때 알 수 있어요
      else if (val.charAt(0) === "'") val = val.slice(1);               // 시트처럼 맨 앞의 ' 는 떼고 글자로
    } else if (Object.prototype.toString.call(val) === '[object Date]') {
      val = fmtDate(val);
    } else if (typeof val === 'number') {
      if (!isFinite(val)) throw new Error('숫자가 아닌 값(NaN/Infinity)을 쓰려고 했어요');
    } else if (typeof val === 'object') {
      throw new Error('칸에 객체를 쓰려고 했어요: ' + JSON.stringify(val));
    }
    var key = r + ',' + c, had = this.fx[key];
    if (!f && !had && this.at(r, c) === val) return;                    // 그대로인 칸은 건드리지 않아요(사용자가 넣은 수식도 그대로)
    var row = this.rows[r - 1];
    if (!row) row = this.rows[r - 1] = [];
    while (row.length < c - 1) row.push('');
    row[c - 1] = val;
    if (f) { this.fx[key] = f; this.calc = true; } else if (had) delete this.fx[key];
    (this.todo[r - 1] || (this.todo[r - 1] = {}))[c - 1] = f ? { f: f } : val;   // 수식은 { f } 로: '=' 로 시작하는 글자와 헷갈리지 않게
  };
  /** 적어 둔 칸 쓰기를 요청으로 바꿔요. 줄 구조를 바꾸는 요청(줄 넣기·지우기) 앞에서, 그리고 push 때 불러요 */
  Sheet.prototype.flushCells = function () {
    var self = this, rowKeys = Object.keys(this.todo).map(Number).sort(function (a, b) { return a - b; }), runs = [];
    rowKeys.forEach(function (ri) {
      var cols = Object.keys(self.todo[ri]).map(Number).sort(function (a, b) { return a - b; }), i = 0;
      while (i < cols.length) {
        var j = i;
        while (j + 1 < cols.length && cols[j + 1] === cols[j] + 1) j++;
        var vals = [];
        for (var k = i; k <= j; k++) vals.push(cellData(self.todo[ri][cols[k]]));
        runs.push({ r: ri, c: cols[i], n: j - i + 1, vals: vals });
        i = j + 1;
      }
    });
    // 위아래로 붙어 있고 칸 범위가 같은 것들은 한 요청으로
    var k = 0;
    while (k < runs.length) {
      var a = runs[k], rows = [{ values: a.vals }], m = k;
      while (m + 1 < runs.length && runs[m + 1].c === a.c && runs[m + 1].n === a.n && runs[m + 1].r === runs[m].r + 1) { m++; rows.push({ values: runs[m].vals }); }
      reqs.push({ updateCells: { start: { sheetId: self.id, rowIndex: a.r, columnIndex: a.c }, rows: rows, fields: 'userEnteredValue' } });
      k = m + 1;
    }
    this.todo = {};
  };
  function cellData(v) {
    if (blank(v)) return {};
    if (typeof v === 'number') return { userEnteredValue: { numberValue: v } };
    if (typeof v === 'boolean') return { userEnteredValue: { boolValue: v } };
    if (typeof v === 'object') return { userEnteredValue: { formulaValue: String(v.f) } };
    return { userEnteredValue: { stringValue: whole(String(v)) } };   // 글자는 '=' 로 시작해도 글자 그대로(수식이 되지 않아요)
  }
  /** 긴 글을 자르다 반쪽만 남은 이모지는 빼요. 하나라도 있으면 구글이 묶음 전체를 거절할 수 있어요 */
  function whole(s) { return /[\ud800-\udfff]/.test(s) ? s.replace(/[\ud800-\udbff][\udc00-\udfff]|[\ud800-\udfff]/g, function (m) { return m.length === 2 ? m : ''; }) : s; }
  Sheet.prototype.grid = function (r, c, nr, nc) { return { sheetId: this.id, startRowIndex: r - 1, endRowIndex: r - 1 + nr, startColumnIndex: c - 1, endColumnIndex: c - 1 + nc }; };
  Sheet.prototype.insertRowsAfter = function (after, n) {
    this.flushCells();
    if (after >= this.maxRows) reqs.push({ appendDimension: { sheetId: this.id, dimension: 'ROWS', length: n } });
    else reqs.push({ insertDimension: { range: { sheetId: this.id, dimension: 'ROWS', startIndex: after, endIndex: after + n }, inheritFromBefore: after > 0 } });
    while (this.rows.length < after) this.rows.push(undefined);
    var args = [after, 0];
    for (var i = 0; i < n; i++) args.push(undefined);
    Array.prototype.splice.apply(this.rows, args);
    this.maxRows += n;
    return this;
  };
  Sheet.prototype.insertColumnsAfter = function (after, n) {
    this.flushCells();
    if (after >= this.maxCols) reqs.push({ appendDimension: { sheetId: this.id, dimension: 'COLUMNS', length: n } });
    else reqs.push({ insertDimension: { range: { sheetId: this.id, dimension: 'COLUMNS', startIndex: after, endIndex: after + n }, inheritFromBefore: after > 0 } });
    this.rows.forEach(function (row) {
      if (!row || row.length <= after) return;
      var args = [after, 0];
      for (var i = 0; i < n; i++) args.push('');
      Array.prototype.splice.apply(row, args);
    });
    this.maxCols += n;
    return this;
  };
  Sheet.prototype.deleteRow = function (r) { return this.deleteRows(r, 1); };
  Sheet.prototype.deleteRows = function (r, n) {
    if (r < 1 || r + n - 1 > this.maxRows) throw new Error('지울 줄이 시트 밖이에요');
    if (this.maxRows - n <= this.frozen) throw new Error('Sorry, it is not possible to delete all non-frozen rows.');
    this.flushCells();
    reqs.push({ deleteDimension: { range: { sheetId: this.id, dimension: 'ROWS', startIndex: r - 1, endIndex: r - 1 + n } } });
    this.rows.splice(r - 1, n);
    this.maxRows -= n;
    var fx = {};
    Object.keys(this.fx).forEach(function (k) { var p = k.split(','), row = +p[0]; if (row < r) fx[k] = this.fx[k]; else if (row >= r + n) fx[(row - n) + ',' + p[1]] = this.fx[k]; }, this);
    this.fx = fx;
    return this;
  };
  Sheet.prototype.appendRow = function (vals) {
    var r = this.getLastRow() + 1;
    if (r > this.maxRows) this.insertRowsAfter(this.maxRows, r - this.maxRows);
    if (vals.length > this.maxCols) this.insertColumnsAfter(this.maxCols, vals.length - this.maxCols);
    for (var i = 0; i < vals.length; i++) this.put(r, i + 1, vals[i]);
    return this;
  };
  Sheet.prototype.setFrozenRows = function (n) {
    if (this.frozen !== n) reqs.push({ updateSheetProperties: { properties: { sheetId: this.id, gridProperties: { frozenRowCount: n } }, fields: 'gridProperties.frozenRowCount' } });
    this.frozen = n;
    return this;
  };
  Sheet.prototype.hideSheet = function () {
    if (!this.hidden) reqs.push({ updateSheetProperties: { properties: { sheetId: this.id, hidden: true }, fields: 'hidden' } });
    this.hidden = true;
    return this;
  };
  Sheet.prototype.setColumnWidth = function (col, px) {
    reqs.push({ updateDimensionProperties: { range: { sheetId: this.id, dimension: 'COLUMNS', startIndex: col - 1, endIndex: col }, properties: { pixelSize: px }, fields: 'pixelSize' } });
    return this;
  };

  function Range(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  Range.prototype.getValues = function () {
    var out = [];
    for (var i = 0; i < this.nr; i++) { var row = []; for (var j = 0; j < this.nc; j++) row.push(this.sh.at(this.r + i, this.c + j)); out.push(row); }
    return out;
  };
  Range.prototype.getValue = function () { return this.sh.at(this.r, this.c); };
  Range.prototype.getFormulas = function () {
    var out = [];
    for (var i = 0; i < this.nr; i++) { var row = []; for (var j = 0; j < this.nc; j++) row.push(this.sh.fx[(this.r + i) + ',' + (this.c + j)] || ''); out.push(row); }
    return out;
  };
  Range.prototype.setValue = function (v) { this.sh.put(this.r, this.c, v); return this; };
  Range.prototype.setValues = function (vals) {
    if (!Array.isArray(vals) || vals.length !== this.nr) throw new Error('The number of rows in the data does not match the number of rows in the range. The data has ' + (vals && vals.length) + ' but the range has ' + this.nr + '.');
    for (var i = 0; i < vals.length; i++) {
      if (!Array.isArray(vals[i]) || vals[i].length !== this.nc) throw new Error('The number of columns in the data does not match the number of columns in the range. The data has ' + (vals[i] && vals[i].length) + ' but the range has ' + this.nc + '.');
    }
    for (var a = 0; a < this.nr; a++) for (var b = 0; b < this.nc; b++) this.sh.put(this.r + a, this.c + b, vals[a][b]);
    return this;
  };
  // 모양(서식): 시트를 직접 열어 볼 때 보기 좋으라고 넣어요. 값에는 영향이 없어요
  Range.prototype.fmt = function (cell, fields) {
    reqs.push({ repeatCell: { range: this.sh.grid(this.r, this.c, this.nr, this.nc), cell: { userEnteredFormat: cell }, fields: fields } });
    return this;
  };
  Range.prototype.setNumberFormat = function (f) {
    return this.fmt({ numberFormat: f === '@' ? { type: 'TEXT' } : { type: 'NUMBER', pattern: String(f) } }, 'userEnteredFormat.numberFormat');
  };
  Range.prototype.setFontWeight = function (w) { return this.fmt({ textFormat: { bold: w === 'bold' } }, 'userEnteredFormat.textFormat.bold'); };
  Range.prototype.setBackground = function (hex) {
    var m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(hex || ''));
    if (!m) return this;
    return this.fmt({ backgroundColor: { red: parseInt(m[1], 16) / 255, green: parseInt(m[2], 16) / 255, blue: parseInt(m[3], 16) / 255 } }, 'userEnteredFormat.backgroundColor');
  };
  Range.prototype.setDataValidation = function (rule) {
    if (rule && rule.type === 'checkbox') reqs.push({ setDataValidation: { range: this.sh.grid(this.r, this.c, this.nr, this.nc), rule: { condition: { type: 'BOOLEAN' }, showCustomUi: true } } });
    return this;
  };

  function Book(id, meta) {
    this.id = id; this.tz = (meta.properties && meta.properties.timeZone) || 'Asia/Seoul';
    this.turn = null;       // 저장 순서표: { id: 탭 번호, rows: 남은 줄 수, mark: 마지막으로 저장한 표시 }. server.js 에는 보이지 않게 따로 둬요
    this.sheets = [];
    (meta.sheets || []).forEach(function (s) {
      var p = s.properties || {}, g = p.gridProperties || {};
      if (p.title === TURN_SHEET) { this.turn = { id: p.sheetId, rows: g.rowCount || 0, mark: '' }; return; }
      this.sheets.push(new Sheet({ sheetId: p.sheetId, title: p.title, rows: g.rowCount, cols: g.columnCount, frozen: g.frozenRowCount, hidden: p.hidden }));
    }, this);
  }
  Book.prototype.getSheetByName = function (n) { for (var i = 0; i < this.sheets.length; i++) if (this.sheets[i].name === n) return this.sheets[i]; return null; };
  Book.prototype.getSheets = function () { return this.sheets.slice(); };
  Book.prototype.insertSheet = function (name) {
    if (this.getSheetByName(name)) throw new Error('이미 있는 시트 이름: ' + name);
    var id = this.freeId();
    var sh = new Sheet({ sheetId: id, title: name, rows: 1000, cols: 26 });
    reqs.push({ addSheet: { properties: { sheetId: id, title: name, gridProperties: { rowCount: 1000, columnCount: 26 } } } });
    this.sheets.push(sh);
    return sh;
  };
  /** 아직 쓰지 않는 탭 번호 */
  Book.prototype.freeId = function () {
    var id, used = {};
    this.sheets.forEach(function (s) { used[s.id] = 1; });
    if (this.turn) used[this.turn.id] = 1;
    do { id = 1 + Math.floor(Math.random() * 2000000000); } while (used[id]);
    return id;
  };
  Book.prototype.deleteSheet = function (sh) {
    if (this.sheets.length < 2) throw new Error('마지막 시트는 지울 수 없어요');
    sh.todo = {};
    reqs.push({ deleteSheet: { sheetId: sh.id } });
    this.sheets = this.sheets.filter(function (x) { return x !== sh; });
  };
  Book.prototype.getId = function () { return this.id; };
  Book.prototype.getUrl = function () { return 'https://docs.google.com/spreadsheets/d/' + this.id + '/edit'; };
  Book.prototype.getSpreadsheetTimeZone = function () { return this.tz; };

  // ---------------------------------------------------------------------------
  // 읽기 · 쓰기
  // ---------------------------------------------------------------------------
  function a1(title) { return "'" + String(title).replace(/'/g, "''") + "'"; }
  /** 시트 전체를 읽어 사본을 새로 만들어요. 이미 사본이 있으면 같은 탭은 그 객체를 그대로 고쳐 써요(server.js 가 들고 있을 수 있어서) */
  function pull(id) {
    if (reqs.length || (book && book.sheets.some(function (s) { return Object.keys(s.todo).length; }))) throw new Error('보내지 않은 변경이 남아 있어요');
    var meta = gapi('GET', SHEETS_API + '/' + encodeURIComponent(id) + '?fields=' + encodeURIComponent('properties(title,timeZone),sheets(properties(sheetId,title,hidden,sheetType,gridProperties))'));
    meta.sheets = (meta.sheets || []).filter(function (s) { var t = s.properties && s.properties.sheetType; return !t || t === 'GRID'; });   // 차트만 있는 탭에는 읽을 칸이 없어요
    var fresh = new Book(id, meta);
    if (book && book.id === id) {
      // 같은 탭(같은 sheetId)은 예전 객체를 살려 써요
      var old = {};
      book.sheets.forEach(function (s) { old[s.id] = s; });
      fresh.sheets = fresh.sheets.map(function (s) {
        var o = old[s.id];
        if (!o) return s;
        o.name = s.name; o.maxRows = s.maxRows; o.maxCols = s.maxCols; o.frozen = s.frozen; o.hidden = s.hidden; o.rows = []; o.todo = {}; o.fx = {}; o.calc = false;
        return o;
      });
    }
    book = fresh;
    clash = false; applied = 0; lost = null; cacheWas = {};
    Object.keys(cache).forEach(function (k) { cacheWas[k] = cache[k]; });
    // 순서표의 줄 수는 위의 탭 목록에서(값보다 먼저) 봤으니, 값을 읽는 사이에 누가 저장해도 놓치지 않아요
    var turn = book.turn;
    readValues(turn ? book.sheets.concat([{ name: TURN_SHEET, take: function (rows) { turn.mark = markOf(rows); } }]) : book.sheets);
    stats.pulls++;
    return book;
  }
  function markOf(rows) { return String((rows && rows[0] && rows[0][0]) || ''); }
  function batchGet(names) {
    return gapi('GET', SHEETS_API + '/' + encodeURIComponent(book.id) + '/values:batchGet?' + names.map(function (n) { return 'ranges=' + encodeURIComponent(a1(n)); }).join('&') +
      '&valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING&majorDimension=ROWS');
  }
  function readValues(sheets) {
    if (!sheets.length) return;
    var res = batchGet(sheets.map(function (s) { return s.name; }));
    (res.valueRanges || []).forEach(function (vr, i) {
      var sh = sheets[i];
      if (!sh) return;
      if (sh.take) { sh.take(vr.values); return; }
      sh.rows = (vr.values || []).map(function (row) { return row.slice(); });
      sh.fx = {};
    });
  }
  /** 쌓인 변경을 한 번에 보내요. 돌려줌: 보낸 요청 수 */
  function push() {
    if (!book) { if (lost) throw lost; return 0; }   // 중간에 보내다 실패했으면(server.js 가 그 오류를 넘겼어도) 다 된 것처럼 끝내지 않아요
    if (clash) throw conflict();   // 앞에서 이미 엇갈렸어요. 새로 읽기 전에는 보내지 않아요
    book.sheets.forEach(function (s) { s.flushCells(); });
    if (!reqs.length) return 0;
    var batch = reqs;
    reqs = [];
    try { send(batch); } catch (e) {
      lost = e;
      if (!clash) book = null; // 사본과 실제가 어긋났을 수 있으니 다음에는 처음부터 다시 읽어요
      throw e;
    }
    applied++;
    stats.pushes++;
    return batch.length;
  }
  function conflict() { return fail('conflict', '다른 기기에서도 저장하고 있어서 잠시 밀렸어요. 조금 뒤 다시 해 주세요.'); }

  /*
   * 저장 순서표 — 여러 기기가 거의 동시에 저장해도 서로 덮어쓰지 않게 해요.
   *
   * 숨긴 탭 '저장번호'는 저장할 때마다 맨 아래 빈 줄을 하나씩 지워요. 저장하는 묶음의 맨 앞에서 '내가 읽을 때 있던 마지막 줄'을
   * 지우는데, 그사이 다른 기기가 저장했으면 그 줄은 이미 없어서 구글이 묶음 전체를 거절해요(하나도 적히지 않아요).
   * 그러면 새로 읽어서 처음부터 다시 하면 돼요(glue.js). 줄을 거의 다 쓰면 탭을 지우고 새로 만들어요: 탭 번호가 달라지니 늦은 기기는
   * 역시 거절돼요. 처음 만들 때 둘이 겹쳐도 같은 이름의 탭은 둘이 될 수 없어서 하나만 돼요. (2026년 12월에 진짜 구글 시트로 확인했어요)
   *
   * A1 칸에는 '이번 표시'와 앞서 저장한 표시들(MARKS 개까지)을 적어요. 보냈는데 답을 못 받았을 때(전파가 끊김) 이 칸을 보면 정말 적혔는지
   * 알 수 있어서, 적혔으면 그대로 넘어가고 안 적혔으면 같은 묶음을 다시 보내요. 살펴볼 수도 없으면 그 표시를 기억해 두었다가(doubt),
   * 같은 일을 또 부탁받았을 때 먼저 찾아봐요(glue.js). 휴대폰이 알림을 붙이는 것(values:append)은 순서표를 건드리지 않아요.
   */
  var MARKS = 12;
  function turnRequests(own) {
    var t = book.turn, mark = (own + ' ' + (t ? t.mark.split(' ').slice(0, MARKS - 1).join(' ') : '')).trim(), list = [], next;
    function cells(id, vals) { return { updateCells: { start: { sheetId: id, rowIndex: 0, columnIndex: 0 }, rows: [{ values: vals.map(cellData) }], fields: 'userEnteredValue' } }; }
    if (t && t.rows > 3) {
      next = { id: t.id, rows: t.rows - 1, mark: mark };
      list.push({ deleteDimension: { range: { sheetId: t.id, dimension: 'ROWS', startIndex: t.rows - 1, endIndex: t.rows } } }, cells(t.id, [mark]));
    } else {
      next = { id: book.freeId(), rows: TURN_ROWS, mark: mark };
      if (t) list.push({ deleteSheet: { sheetId: t.id } });
      list.push({ addSheet: { properties: { sheetId: next.id, title: TURN_SHEET, hidden: true, gridProperties: { rowCount: TURN_ROWS, columnCount: 2 } } } }, cells(next.id, [mark, TURN_NOTE]));
    }
    return { list: list, next: next };
  }
  function send(batch) {
    var url = SHEETS_API + '/' + encodeURIComponent(book.id) + ':batchUpdate', own = host.uuid().replace(/-/g, '').slice(0, 12), turn = turnRequests(own), was = book.turn;
    var body = { requests: turn.list.concat(batch), includeSpreadsheetInResponse: false };
    for (var n = 0; ; n++) {
      try { gapi('POST', url, body); break; } catch (e) {
        if (e.mt === 'auth' || e.mt === 'gone' || e.mt === 'setup' || e.mt === 'full' || e.mt === 'denied') throw e;   // 거절된 것이라 적히지 않았어요
        var now;
        try { now = turnNow(); } catch (x) { doubt = own; throw e; }           // 살펴볼 수도 없으면(인터넷이 끊김) 처음 까닭 그대로
        if (now && now.mark.split(' ').indexOf(own) >= 0) break;               // 적혔는데 답만 못 받았어요(바로 뒤에 다른 기기가 또 저장했어도)
        if (now ? !was || now.id !== was.id || now.rows !== was.rows : was) { clash = true; throw conflict(); } // 다른 기기가 먼저 저장했어요
        if (n >= 2) { doubt = own; throw e; }
        if (e.http === 400) {
          // 순서표는 그대로인데 거절됐어요: 보낸 내용이 잘못됐거나 순서표 요청이 안 통한 것이라, 순서표 때문에 저장이 막히는 일은 없게 빼고 한 번 더
          if (!turn) throw e;
          turn = null; body.requests = batch;
        } else sleep(700 * (n + 1));                                            // 아직 안 적혔어요. 다시 보내도 순서표가 있어서 두 번 적히지 않아요
      }
    }
    if (turn) book.turn = turn.next;
  }
  /** 지금 시트의 순서표 { id, rows, mark }. 탭이 없으면 null */
  function turnNow() {
    var t = new Book(book.id, gapi('GET', SHEETS_API + '/' + encodeURIComponent(book.id) + '?fields=' + encodeURIComponent('sheets(properties(sheetId,title,gridProperties(rowCount)))'))).turn;
    if (t) { var r = batchGet([TURN_SHEET]); t.mark = markOf(r.valueRanges && r.valueRanges[0] && r.valueRanges[0].values); }
    return t;
  }
  /**
   * 탭 아래쪽의 빈 줄 잘라 내기: keep 줄만 남겨요(휴대폰이 알림을 붙일 때마다 줄이 하나씩 늘어서 가끔 정리해요).
   * 본 작업과 따로 보내는 정리라, 안 되어도(다른 기기가 먼저 정리했을 때 등) 그냥 넘어가요. push 뒤에 불러요. 돌려줌: 잘랐는지
   */
  function trim(title, keep) {
    var sh = book && book.getSheetByName(title);
    if (!sh || reqs.length || sh.maxRows <= keep || keep <= sh.frozen) return false;
    try {
      gapi('POST', SHEETS_API + '/' + encodeURIComponent(book.id) + ':batchUpdate',
        { requests: [{ deleteDimension: { range: { sheetId: sh.id, dimension: 'ROWS', startIndex: keep, endIndex: sh.maxRows } } }], includeSpreadsheetInResponse: false });
    } catch (e) { return false; }
    sh.rows.length = Math.min(sh.rows.length, keep);
    sh.maxRows = keep;
    return true;
  }
  /** 적혔는지 모른 채 끝난 저장의 표시(있으면 한 번만 돌려줘요) · 그 표시가 지금 시트에 있는지(읽은 뒤에) */
  function unsure() { var d = doubt; doubt = ''; return d; }
  function marked(own) { return !!(own && book && book.turn && book.turn.mark.split(' ').indexOf(own) >= 0); }
  /** 보내지 않고 버리기(실행이 중간에 실패했을 때): 사본도 버려서 다음에 다시 읽게 하고, 기억해 둔 것(되돌리기 등)도 시작할 때 모습으로 */
  function drop() { reqs = []; book = null; clash = false; applied = 0; lost = null; if (cacheWas) { cache = cacheWas; cacheWas = null; } }
  /** 수식을 넣은 뒤 계산된 값을 보려면: 보내고, 수식을 넣은 탭을 다시 읽어요(값이 늦게 나오면 다시 불러서 또 읽을 수 있어요) */
  function flush() {
    if (!book) return;
    push();
    readValues(book.sheets.filter(function (s) { return s.calc; }));
  }

  // ---------------------------------------------------------------------------
  // 가계부 시트 찾기 · 만들기 · 바뀌었는지 보기 (드라이브)
  // ---------------------------------------------------------------------------
  /** 이 앱으로 만든 가계부 시트들(오래된 것부터). 휴지통에 있는 것은 빼요. name 을 주면 표시 대신 이름으로 찾아요(이 앱이 만든 파일만 보여요) */
  function findLedgers(name) {
    var q = (name ? "name = '" + String(name).replace(/['\\]/g, '\\$&') + "'" : "appProperties has { key='" + LEDGER_TAG + "' and value='1' }") + " and 'me' in owners and trashed = false and mimeType = 'application/vnd.google-apps.spreadsheet'";
    var r = gapi('GET', DRIVE_API + '?q=' + encodeURIComponent(q) + '&orderBy=createdTime&pageSize=20&fields=' + encodeURIComponent('files(id,name,createdTime,modifiedTime)'));
    return (r.files || []).map(function (f) { return { id: f.id, name: f.name, created: f.createdTime, modified: f.modifiedTime }; });
  }
  /** 새 가계부 시트를 만들고 표시를 붙여요. 탭과 머리글은 server.js 의 setup 이 채워요 */
  function createLedger(title) {
    var made = gapi('POST', SHEETS_API, {
      properties: { title: title || '실시간 가계부', locale: 'ko_KR', timeZone: 'Asia/Seoul' },
      sheets: [{ properties: { title: '거래내역', gridProperties: { rowCount: 1000, columnCount: 26 } } }]
    });
    markLedger(made.spreadsheetId);
    return made.spreadsheetId;
  }
  function markLedger(id) { var props = {}; props[LEDGER_TAG] = '1'; gapi('PATCH', DRIVE_API + '/' + encodeURIComponent(id), { appProperties: props }); }
  function trashFile(id) { gapi('PATCH', DRIVE_API + '/' + encodeURIComponent(id), { trashed: true }); }
  /** 시트가 바뀔 때마다 올라가는 번호(드라이브가 매겨요). 화면이 새로 받아야 하는지 싸게 알아봐요 */
  function revision(id) {
    var r = gapi('GET', DRIVE_API + '/' + encodeURIComponent(id) + '?fields=' + encodeURIComponent('version,trashed'));
    if (r.trashed) throw fail('gone', '가계부 시트가 휴지통에 있어요. 구글 드라이브에서 되살리거나 새로 시작해 주세요.');
    return String(r.version || '0');
  }
  /** 로그인한 계정(화면에 보여 주려고) */
  function whoAmI() {
    try { var r = gapi('GET', 'https://www.googleapis.com/drive/v3/about?fields=' + encodeURIComponent('user(displayName,emailAddress)')); return { name: (r.user && r.user.displayName) || '', email: (r.user && r.user.emailAddress) || '' }; }
    catch (e) { if (e.mt === 'auth' || e.mt === 'offline') throw e; return { name: '', email: '' }; }
  }

  // ---------------------------------------------------------------------------
  // Apps Script 서비스 대역
  // ---------------------------------------------------------------------------
  function fmtDate(d) {
    var k = new Date(d.getTime() + 9 * 3600000);
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return k.getUTCFullYear() + '-' + p(k.getUTCMonth() + 1) + '-' + p(k.getUTCDate()) + ' ' + p(k.getUTCHours()) + ':' + p(k.getUTCMinutes());
  }
  function sysSheet(create) {
    var sh = book.getSheetByName(SYS_SHEET);
    if (!sh && create) {
      sh = book.insertSheet(SYS_SHEET);
      sh.getRange(1, 1, 1, 2).setValues([['이름', '값']]).setFontWeight('bold');
      sh.setFrozenRows(1);
      sh.hideSheet();
    }
    return sh;
  }
  function sysRow(sh, key) {
    var last = sh.getLastRow();
    for (var r = 2; r <= last; r++) if (String(sh.at(r, 1)) === key) return r;
    return 0;
  }
  var properties = {
    getProperty: function (k) {
      if (LOCAL_PROPS[k]) return k in localProps ? localProps[k] : null;
      var sh = book && sysSheet(false), r = sh ? sysRow(sh, k) : 0;
      return r ? String(sh.at(r, 2)) : null;
    },
    setProperty: function (k, v) {
      if (LOCAL_PROPS[k]) { localProps[k] = String(v); return properties; }
      var sh = sysSheet(true), r = sysRow(sh, k);
      if (r) sh.put(r, 2, "'" + String(v)); else sh.appendRow([k, "'" + String(v)]);
      return properties;
    },
    deleteProperty: function (k) {
      if (LOCAL_PROPS[k]) { delete localProps[k]; return properties; }
      var sh = book && sysSheet(false), r = sh ? sysRow(sh, k) : 0;
      if (r) { sh.put(r, 1, ''); sh.put(r, 2, ''); }
      return properties;
    }
  };
  var scriptCache = {
    get: function (k) { var x = cache[k]; if (!x) return null; if (x.until < Date.now()) { delete cache[k]; return null; } return x.v; },
    put: function (k, v, ttl) { cache[k] = { v: String(v), until: Date.now() + (ttl || 600) * 1000 }; },
    remove: function (k) { delete cache[k]; }
  };
  var FORBIDDEN = /^(user-agent|referer|accept-encoding|host|origin|cookie|content-length|connection)$/i;
  // 닿지 않는 곳: 웹에서는 네이버 시세가 막혀 있어서, 한 요청 안에서 같은 곳이 두 번 안 되면 나머지는 기다리지 않고 넘어가요
  var shut = {};
  function fetchOne(url, p) {
    p = p || {};
    var headers = {}, body = p.payload === undefined ? null : p.payload;
    Object.keys(p.headers || {}).forEach(function (k) { if (!FORBIDDEN.test(k)) headers[k] = p.headers[k]; });
    if (body && typeof body !== 'string' && typeof body.length === 'number') {
      // Apps Script 의 바이트 배열(-128~127) → 진짜 바이트
      var u = new Uint8Array(body.length);
      for (var i = 0; i < body.length; i++) u[i] = body[i] & 255;
      body = u;
    }
    var at = url.replace(/^https?:\/\/([^\/?]+).*$/, '$1'), google = /(^|\.)googleapis\.com$/.test(at);
    if (shut[at] >= 2) throw new Error('주소에 닿지 못했어요: ' + at);
    var r = host.http({ method: String(p.method || 'get').toUpperCase(), url: url, headers: headers, contentType: p.contentType || '', body: body });
    if (r.code === 0) {
      if (google) throw explain(0, '');
      shut[at] = (shut[at] || 0) + 1;
      throw new Error('주소에 닿지 못했어요: ' + at);
    }
    shut[at] = 0;
    if (!p.muteHttpExceptions && (r.code < 200 || r.code >= 300)) throw new Error('Request failed for ' + url + ' returned code ' + r.code);
    return { getResponseCode: function () { return r.code; }, getContentText: function () { return r.text || ''; } };
  }
  function utf8(s) {
    var out = [], str = unescape(encodeURIComponent(String(s)));
    for (var i = 0; i < str.length; i++) { var b = str.charCodeAt(i); out.push(b > 127 ? b - 256 : b); }
    return out;
  }
  function b64decode(s) {
    var bin = atob(String(s)), out = [];
    for (var i = 0; i < bin.length; i++) { var b = bin.charCodeAt(i); out.push(b > 127 ? b - 256 : b); }
    return out;
  }
  var services = {
    SpreadsheetApp: {
      getActiveSpreadsheet: function () { return book; },
      openById: function (id) { if (!book || book.id !== id) throw new Error('시트를 찾을 수 없음: ' + id); return book; },
      getUi: function () { throw new Error('Cannot call SpreadsheetApp.getUi() from this context.'); },
      newDataValidation: function () { var b = { requireCheckbox: function () { return b; }, build: function () { return { type: 'checkbox' }; } }; return b; },
      flush: flush
    },
    PropertiesService: { getScriptProperties: function () { return properties; } },
    CacheService: { getScriptCache: function () { return scriptCache; } },
    // 이 기기에서는 한 번에 한 요청만 돌아서 잠글 일이 없고, 다른 기기와는 저장 순서표(send)로 맞춰요
    LockService: { getScriptLock: function () { return { tryLock: function () { return true; }, releaseLock: function () {} }; } },
    UrlFetchApp: {
      fetch: fetchOne,
      fetchAll: function (list) { return list.map(function (r) { if (!r.url) throw new Error('fetchAll 요청에 url 이 없어요'); return fetchOne(r.url, r); }); }
    },
    Utilities: {
      formatDate: function (d) { return fmtDate(d); },
      getUuid: function () { return host.uuid(); },
      base64Decode: b64decode,
      newBlob: function (data, type, name) {
        return { getBytes: function () { return typeof data === 'string' ? utf8(data) : data.slice(); }, getContentType: function () { return type || null; }, getName: function () { return name || null; } };
      },
      sleep: sleep
    },
    ScriptApp: {
      getService: function () { return { getUrl: function () { return ''; } }; },
      getOAuthToken: function () { return host.token(); },
      // 예약 실행은 없어요: 시세는 앱을 열 때 받아요
      getProjectTriggers: function () { return [{ getHandlerFunction: function () { return 'updatePrices'; } }]; },
      newTrigger: function () { var b = { timeBased: function () { return b; }, everyMinutes: function () { return b; }, create: function () { return {}; } }; return b; }
    },
    DriveApp: {
      getFileById: function (id) { return { setTrashed: function (v) { if (v) gapi('PATCH', DRIVE_API + '/' + encodeURIComponent(id), { trashed: true }); } }; }
    },
    ContentService: {
      MimeType: { JSON: 'JSON', TEXT: 'TEXT' },
      createTextOutput: function (s) { var o = { content: s, setMimeType: function () { return o; }, getContent: function () { return o.content; } }; return o; }
    },
    HtmlService: {
      createTemplate: function () { throw new Error('이 방식에서는 화면을 서버가 만들지 않아요'); },
      createHtmlOutput: function () { throw new Error('이 방식에서는 화면을 서버가 만들지 않아요'); },
      createHtmlOutputFromFile: function () { throw new Error('이 방식에서는 화면을 서버가 만들지 않아요'); }
    }
  };

  return {
    services: services,
    pull: pull, push: push, drop: drop, trim: trim, sleep: sleep, explain: explain, unsure: unsure, marked: marked,
    /** 새 일을 시작할 때: 닿지 않던 곳과, 앞 일이 실패하면 되돌리려고 둔 옛 기억을 비워요(시트를 읽기도 전에 실패해도 되돌리기에 쓸 것이 사라지지 않게) */
    begin: function () { shut = {}; cacheWas = null; },
    /** 이번에 읽은 뒤: 다른 기기와 엇갈렸는지 · 시트에 정말 적힌 횟수 · 보내다 실패한 까닭 */
    clashed: function () { return clash; }, applied: function () { return applied; }, lost: function () { return lost; },
    book: function () { return book; },
    pending: function () { return reqs.length + (book ? book.sheets.reduce(function (n, s) { return n + Object.keys(s.todo).length; }, 0) : 0); },
    findLedgers: findLedgers, createLedger: createLedger, markLedger: markLedger, trashFile: trashFile, revision: revision, whoAmI: whoAmI,
    setLocal: function (k, v) { if (v === null || v === undefined) delete localProps[k]; else localProps[k] = String(v); },
    stats: stats, fail: fail
  };
}

function MTEngine(host) {
  var G = MTGas(host), S_ = G.services;
  var SpreadsheetApp = S_.SpreadsheetApp, PropertiesService = S_.PropertiesService, CacheService = S_.CacheService, LockService = S_.LockService,
    UrlFetchApp = S_.UrlFetchApp, Utilities = S_.Utilities, ScriptApp = S_.ScriptApp, DriveApp = S_.DriveApp, ContentService = S_.ContentService, HtmlService = S_.HtmlService;
  var console = host.console || { log: function () {}, warn: function () {}, error: function () {} };
/*
 * 실시간 가계부 — 알림 문자 파서
 * 은행·카드·페이 알림(문자, 앱 푸시, 카카오 알림톡)에서
 * 기관 · 입금/출금 · 금액 · 잔액 · 가맹점(상대방) · 일시 · 계좌 끝자리를 뽑아냅니다.
 * 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  var MASK = '\u0001';

  // ---- 기관 목록: [표시 이름, 그룹, 찾는 식] --------------------------------
  // 그룹은 같은 금융그룹의 은행/카드 알림이 겹칠 때(체크카드 등) 중복을 찾는 데 씁니다.
  // 번호는 '(1234)', '1234', '1*2*' 꼴로 와요. 카드 이름 바로 뒤에 붙은 번호도 그 카드로 봐요(롯데1*2*, 삼성법인6265, 하나0*0*승인)
  var CARD_LIST = [
    ['신한카드', '신한', /신한\s*(?:카드|체크|법인|가족|복지|승인|해외승인)|신한\s*\(\s*[\d*]{4}\s*\)|신한\s*[\d*]{4}\s*(?:체크|신용)?\s*(?:승인|취소|해외)|SOL\s*(?:페이|트래블)/i],
    ['삼성카드', '삼성', /삼성\s*(?:카드|체크|승인|해외승인)|삼성\s*(?:가족|법인|개인|기업)?\s*(?:카드)?\s*(?:승인|취소)?\s*(?:\(\s*[\d*]{4}\s*\)|[\d*]{4}(?![\d,*]|\s*원))/],
    ['현대카드', '현대', /현대\s*(?:카드|체크|승인|해외승인)|현대\s*[\d*]{4}\s*(?:체크|신용)?\s*(?:승인|취소|해외)|(?:^|\n)현대\s*[A-Z][A-Za-z0-9 ]{0,20}?\s*(?:해외\s*)?승인|(?:^|\n)현대\s+(?!백화점|오일|홈쇼핑|자동차|해상|아울렛|프리미엄|시티|면세|렌탈|건설|산업|약국|마트|슈퍼|정비|모비스|서비스|모터)[^\n]{1,24}?\s(?:해외\s*)?승인|스마일\s*카드|지마켓\s*스마일/],
    ['KB국민카드', 'KB', /KB\s*국민\s*(?:카드|체크|법인|기업|가족|BC|비씨)|국민\s*(?:카드|체크)|KB\s*\*?\s*카드|KB\s*Pay|KB\s*체크|KB\s*국민\s*(?:해외\s*)?(?:승인|취소)|국민\s*\(\s*[\d*]{4}\s*\)|국민\s*[\d*]{4}\s*(?:체크|신용)?\s*(?:승인|취소|해외)|국민\s*은행\s*체크\s*카드\s*(?:승인|취소|결제|사용)/i],
    ['롯데카드', '롯데', /롯데\s*(?:카드|체크|법인|가족|승인|해외승인)|디지로카|롯데[가-힣A-Za-z ]{0,10}\(\s*[\d*]{4}\s*\)|롯데\s*(?:\d{4}|\d\*\d\*)(?![\d,*]|\s*원)/],
    ['하나카드', '하나', /하나\s*(?:카드|체크|법인|승인|해외승인|Pay)|카드\s+하나\d|KEB\s*하나(?!\s*은행)|하나\s*\(\s*[\d*]{4}\s*\)|하나\s*\d\*\d\*|하나\s*\d{4}\s*(?:체크|신용)?\s*(?:승인|취소|해외|매출)/i],
    ['우리카드', '우리', /우리\s*(?:카드|체크|승인|해외승인)|우리\s*WON\s*카드|우리\s*\(\s*[\d*]{4}\s*\)|우리\s*\d\*\d\*|우리\s*\d{4}\s*(?:체크|신용)?\s*(?:승인|취소|해외|매출)/i],
    ['NH농협카드', 'NH', /NH\s*(?:농협)?\s*카드|농협\s*카드|NH\s*체크|농협\s*체크|(?:NH|농협)\s*(?:BC|비씨)|NH\s*\d\*\d\*|농협\s*[\d*]{4}\s*(?:체크|신용)?\s*(?:승인|취소|해외)/i],
    // 은행에서 만든 BC카드는 '씨티BC', '기업BC'처럼 와요 → 그 은행 카드로
    ['씨티카드', '씨티', /씨티\s*(?:은행)?\s*(?:카드|체크|BC|비씨)/i],
    ['IBK카드', 'IBK', /IBK\s*(?:기업)?\s*(?:은행)?\s*(?:카드|체크|BC|비씨)|기업\s*(?:은행)?\s*(?:카드|체크|BC|비씨)/i],
    ['SC제일카드', 'SC', /SC\s*(?:제일)?\s*(?:은행)?\s*(?:카드|체크|BC|비씨)|제일\s*은행\s*(?:카드|체크)/i],
    ['iM뱅크카드', 'iM', /(?:^|[\n\[])\s*(?:(?:iM\s*뱅크|대구\s*은행|대구)\s*(?:체크)?\s*(?:카드|BC|비씨))/i],
    ['부산은행카드', 'BNK', /(?:^|[\n\[])\s*(?:부산\s*(?:은행)?\s*(?:체크)?\s*(?:카드|BC|비씨))/],
    ['경남은행카드', 'BNK경남', /(?:^|[\n\[])\s*(?:경남\s*(?:은행)?\s*(?:체크)?\s*(?:카드|BC|비씨))/],
    ['광주은행카드', '광주', /(?:^|[\n\[])\s*(?:광주\s*(?:은행)?\s*(?:체크)?\s*(?:카드|비자|BC|비씨))/],
    ['전북은행카드', '전북', /(?:^|[\n\[])\s*(?:전북\s*(?:은행)?\s*(?:체크)?\s*(?:카드|JB|BC|비씨))/],
    ['제주은행카드', '제주', /(?:^|[\n\[])\s*(?:제주\s*(?:은행)?\s*(?:체크)?\s*(?:카드|BC|비씨))/],
    ['수협카드', '수협', /(?:^|[\n\[])\s*(?:수협\s*(?:은행)?\s*(?:체크)?\s*(?:카드|BC|비씨))/],
    ['우체국카드', '우체국', /(?:^|[\n\[])\s*(?:우체국\s*(?:체크)?\s*카드|우체국\s*체크)/],
    ['새마을금고카드', 'MG', /(?:^|[\n\[])\s*(?:(?:MG\s*)?새마을\s*금고\s*(?:체크)?\s*카드|MG\s*체크)/],
    ['신협카드', '신협', /(?:^|[\n\[])\s*(?:신협\s*(?:체크)?\s*카드|신협\s*체크)/],
    ['BC카드', 'BC', /BC\s*카드|비씨\s*카드|BC\s*체크|\[\s*(?:BC|비씨)\s*\]|(?:BC|비씨)\s*\(\s*[\d*]{4}\s*\)|(?:BC|비씨)\s*(?:\d{4}|\d\*\d\*)\s*(?:체크|신용)?\s*(?:승인|취소|해외)|바로\s*카드|페이북/i],
    ['카카오뱅크카드', '카카오뱅크', /카카오\s*뱅크\s*(?:체크)?\s*카드/],
    ['토스뱅크카드', '토스', /토스\s*뱅크\s*(?:체크)?\s*카드/],
    ['케이뱅크카드', '케이뱅크', /케이\s*뱅크\s*(?:체크)?\s*카드/]
  ];

  var BANK_LIST = [
    ['NH농협', 'NH', /NH\s*농협(?!\s*(?:카드|체크|생명|손해|BC))|농협(?!\s*(?:카드|체크|생명|손해|BC|비씨))|\[NH\]|NH\s*스마트|NH\s*올원|NH\s*콕/],
    ['KB국민', 'KB', /\[KB\]|KB\s*국민\s*은행|국민\s*은행|KB\s*스타|KB\s*국민(?!\s*(?:카드|체크))/i],
    ['신한', '신한', /신한\s*은행|신한(?!\s*(?:카드|체크|법인|가족|복지|승인|해외승인|투자|금융투자|라이프|생명|SOL\s*페이|페이|\s*\())/],
    ['우리', '우리', /우리\s*은행|\[우리\]|우리\s*WON\s*뱅킹|^\s*우리(?=[\s,]*\d)/m],
    ['하나', '하나', /하나\s*은행|\[하나\]|^\s*하나(?=[\s,]*\d)|하나\s*원큐/m],
    ['IBK기업', 'IBK', /IBK\s*기업\s*은행|IBK(?!\s*(?:카드|체크|투자|연금|보험|BC))|기업\s*은행|\[기업\]|(?:^|\s)기업$|^기업(?=\s+\d{1,4}[\/.-]\d)/m],
    ['카카오뱅크', '카카오뱅크', /카카오\s*뱅크(?!\s*(?:체크)?\s*카드)|kakao\s*bank/i],
    ['토스뱅크', '토스', /토스\s*뱅크(?!\s*(?:체크)?\s*카드)|toss\s*bank/i],
    ['케이뱅크', '케이뱅크', /케이\s*뱅크(?!\s*(?:체크)?\s*카드)|kbank/i],
    ['SC제일', 'SC', /SC\s*제일|SC\s*은행|제일\s*은행/],
    ['씨티', '씨티', /씨티\s*은행|한국\s*씨티/],
    ['새마을금고', 'MG', /새마을|MG\s*(?:금고|더\s*뱅킹)/],
    ['신협', '신협', /신협/],
    ['우체국', '우체국', /우체국/],
    ['수협', '수협', /수협/],
    ['iM뱅크', 'iM', /iM\s*뱅크|대구\s*은행|DGB/i],
    ['부산은행', 'BNK', /부산\s*은행/],
    ['경남은행', 'BNK경남', /경남\s*은행/],
    ['광주은행', '광주', /광주\s*은행/],
    ['전북은행', '전북', /전북\s*은행/],
    ['제주은행', '제주', /제주\s*은행/],
    ['산업은행', 'KDB', /산업\s*은행|KDB/],
    ['산림조합', '산림조합', /산림\s*조합/],
    ['SBI저축은행', 'SBI저축', /SBI\s*저축\s*은행|사이다\s*뱅크/i],
    ['OK저축은행', 'OK저축', /OK\s*저축\s*은행/i],
    ['웰컴저축은행', '웰컴저축', /웰컴\s*저축\s*은행|웰컴\s*디지털\s*뱅크|웰뱅/],
    ['저축은행', '저축은행', /저축\s*은행/]
  ];

  // 증권사 계좌(CMA 등) 입출금 알림
  var SEC_RE = /(키움|미래에셋|삼성|NH\s*투자|한국투자|KB|신한\s*투자|토스|대신|하나|메리츠|유안타|한화\s*투자|교보|DB\s*금융투자|현대차|IBK\s*투자|유진\s*투자|LS|SK|iM|우리\s*투자|카카오페이|신영|다올\s*투자|BNK\s*투자)\s*증권/;

  var RE_SPAY = /삼성\s*(?:페이|월렛)|samsung\s*(?:pay|wallet)/i;
  var PAY_LIST = [
    ['토스', '토스', /토스\s*(?:페이)?\s*머니|토스\s*페이(?=에서|로\s|를\s|[^가-힣]|$)|토스(?!\s*(?:뱅크|증권|페이먼츠))|toss(?!\s*(?:bank|payments))/i],
    ['카카오페이', '카카오페이', /카카오\s*페이\s*머니|카카오\s*페이(?!\s*증권)|kakao\s*pay/i],
    ['네이버페이', '네이버페이', /네이버\s*페이|naver\s*pay|N\s*pay/i],
    ['페이코', '페이코', /페이코|PAYCO/i],
    // 삼성 월렛은 돈을 들고 있지 않고 카드로 내는 지갑이라, 장부에서 카드 쪽으로 붙여요 (ledger.js)
    ['삼성페이', '삼성페이', RE_SPAY]
  ];

  // 안드로이드 앱 이름/패키지로 기관 짐작하기
  var APP_HINTS = [
    [/nonghyup|nh\.?smart|nhallone|올원뱅크|콕뱅크|NH\s*스마트|NH농협(?!카드)/i, 'NH농협'],
    [/kbstar|스타뱅킹/i, 'KB국민'],
    [/shinhan\.sbanking|sbanking|SOL\s*뱅크|신한\s*SOL$/i, '신한'],
    [/wooribank|우리\s*WON\s*뱅킹/i, '우리'],
    [/hanabank|kebhana|하나원큐/i, '하나'],
    [/\bibk\b|i-ONE|ibk\.|기업은행/i, 'IBK기업'],
    [/kakaobank|카카오뱅크/i, '카카오뱅크'],
    [/tossbank|토스뱅크/i, '토스뱅크'],
    [/kbankwith|케이뱅크/i, '케이뱅크'],
    [/MG\s*더\s*뱅킹|새마을금고/i, '새마을금고'],
    [/신협/, '신협'],
    [/우체국\s*(?:뱅킹|예금|은행|페이)|포스트\s*페이/, '우체국'],
    [/수협|헤이뱅크/, '수협'],
    [/iM\s*뱅크|대구은행/i, 'iM뱅크'],
    [/부산은행/, '부산은행'],
    [/경남은행/, '경남은행'],
    [/광주은행/, '광주은행'],
    [/전북은행/, '전북은행'],
    [/제주은행/, '제주은행'],
    [/SC\s*제일은행/i, 'SC제일'],
    [/씨티은행|씨티모바일/, '씨티'],
    [/산업은행|KDB/i, '산업은행'],
    [/사이다뱅크|SBI저축/i, 'SBI저축은행'],
    [/웰뱅|웰컴디지털|웰컴저축/, '웰컴저축은행'],
    [/OK저축/i, 'OK저축은행'],
    [/viva\.republica|^토스$/i, '토스'],
    [/kbcard|KB\s*Pay|KB국민카드/i, 'KB국민카드'],
    [/shcard|shinhancard|신한\s*SOL\s*페이|신한카드/i, '신한카드'],
    [/samsungcard|삼성카드|모니모|monimo/i, '삼성카드'],
    [/hyundaicard|현대카드/i, '현대카드'],
    [/lottecard|lcacApp|디지로카|롯데카드/i, '롯데카드'],
    [/hanacard|hanaskcard|하나\s*Pay|하나카드/i, '하나카드'],
    [/wooricard|우리\s*WON\s*카드|우리카드/i, '우리카드'],
    [/nhcard|nhappcard|NH\s*pay|농협카드/i, 'NH농협카드'],
    [/bccard|paybooc|페이북|BC카드/i, 'BC카드'],
    [/kakaopay|카카오페이/i, '카카오페이'],
    [/naverpay|naverfin|네이버페이|^N\s*pay$/i, '네이버페이'],
    [/nhnent\.payapp|페이코|PAYCO/i, '페이코'],
    [/samsung\.android\.spay|samsung\s*(?:wallet|pay)|삼성\s*(?:월렛|페이)/i, '삼성페이']
  ];
  // 위 목록에 없는 금융 앱(지역화폐·당근페이 …)은 앱 이름을 기관 이름으로 써요
  var RE_CITY_PAY = /코나|지역\s*상품권|e음|이음\s*카드|동백전|여민전|대구로|온통대전|다온/;
  var RE_FIN_APP = /은행|뱅크|뱅킹|저축|금고|카드$|페이$|pay\+?$|월렛|wallet|화폐|머니$|온누리|상품권$/i;

  // ---- 버릴 메시지 ------------------------------------------------------------
  var RE_OTP = /(?:^|\D)\d{6}\s*(?:을|를)?\s*입력|결제\s*코드|ARS\s*인증|(?:인증|승인\s*번호)\s*[\[(]?\s*\d{4,8}(?!\d)[\s\S]{0,40}입력|인증\s*번호|인증\s*코드|확인\s*코드|보안\s*코드|(?:일회용|임시)\s*비밀번호|(?:^|[^A-Za-z])OTP(?![A-Za-z])|verification|security\s*code|passcode|^\s*\[인증\]|(?:타인|다른\s*사람)[^\n]{0,20}(?:알려|노출|유출|공유)|비밀번호\s*(?:변경|재설정|오류)/im;
  var RE_DECLINED = /(?:승인|결제|이체|출금|납부|송금|충전)\s*[\d,]+\s*원\s*(?:이|을|의)?\s*(?:실패|거절|거부|불가|오류)|(?:승인|결제|이체|출금|납부|송금|충전)\s*처리\s*중\s*오류|거절|승인\s*거부(?![가-힣])|(?:승인|결제|이체|출금|납부|송금|충전|자동이체)(?:이|가|을|를|에)?\s*(?:실패|불가|안\s*(?:됐|되었|돼|됩|되)|못\s*했|되지\s*(?:않|못)|오류)|(?:승인|결제|이체|출금|송금|거래)(?:이|가|을|를)?\s*(?:일시\s*)?(?:거부|차단|보류|정지)(?=\s*(?:$|\n|되|됐|했|하였))|(?:처리|완료)되지\s*(?:않|못)|(?:승인|결제|이체|출금|송금)(?:을|를)?\s*할\s*수\s*없었|미출금(?!\s*(?:잔)?(?:액|금액)|\s*[\d,]+\s*원)|(?:승인|결제|이체|출금|납부|송금|충전)[^\n]{0,8}지\s*못\s*했|출금\s*불능|미납(?![가-힣]|\s*(?:없|내역))|DECLINED|잔액이?\s*부족(?!분)|한도\s*초과|오류\s*발생|(?:결제|승인|이체|출금|송금)\s*(?:시도|요청)(?:이|가|을|를)?\s*(?:자동\s*)?(?:거부|차단|보류|정지|취소|실패)(?=\s*(?:$|\n|되|됐|했|하였))/i;
  // 카드사가 결제일에 보내는 '결제대금 N원이 출금되었습니다' — 카드로 쓴 돈이 아니라 카드값을 낸 알림이에요
  var RE_BILL_PAID = /(?:결제\s*대금|카드\s*대금|카드값)\s*([\d,]+)\s*원\s*(?:이|을|가)?\s*(?:[가-힣A-Za-z]{1,8}\s*(?:은행|뱅크|금고|증권)?\s*(?:계좌|통장)\s*에서\s*)?(?:정상\s*(?:적으로)?\s*)?(?:출금|납부|결제|인출|(?:자동\s*)?이체(?:\s*출금)?)(?:이|가)?\s*(?:정상\s*(?:적으로)?\s*)?(?:되었|됐|완료|처리|하였|했)/;
  // '결제대금 4,613,292원 중 3,844,662원 12/14 출금되었습니다'(일부만 냄) · '345,278원이 선결제 되었습니다'(미리 냄)
  var RE_BILL_PART = /(?:결제\s*대금|카드\s*대금|카드값)\s*[\d,]+\s*원\s*중\s*([\d,]+)\s*원[^\n]{0,20}?(?:출금|납부|결제)\s*(?:되었|됐|완료|처리)/;
  var RE_BILL_REV = /([\d,]+)\s*원\s*(?:이|을|의)?\s*(?:결제\s*대금|카드\s*대금|카드값)\s*(?:이|을)?\s*(?:정상\s*)?(?:출금|납부|결제)(?!\s*(?:예정|일|될|할|안내))/;
  var RE_BILL_PRE = /([\d,]+)\s*원\s*(?:이|을)?\s*(?:선|즉시)\s*결제(?:가|이)?\s*(?:정상\s*)?(?:되었|됐|완료|처리|하였|했)/;
  var RE_BILL_PRE2 = /(?:선|즉시)\s*결제\s*(?:금액)?\s*[:：]?\s*([\d,]+)\s*원\s*(?:이|을)?\s*(?:정상\s*)?(?:(?:결제|출금|납부|처리)\s*)?(?:되었|됐|완료|처리|하였|했)/;
  // '즉시결제가 완료되었습니다 ⏎ 결제금액 300,000원' · '선결제 신청하신 300,000원이 결제되었습니다' · '즉시출금 300,000원이 완료' · '바로결제 300,000원 정상 처리'
  var RE_BILL_NOW = /(?:선|즉시|바로)\s*결제\s*(?:완료|처리)[\s:]{0,4}([\d,]+)\s*원(?!\s*(?:이상|이하))|(?:이용\s*대금|분할\s*납부|일부\s*결제\s*금액\s*이월\s*약정|리볼빙)[^\d\n]{0,6}([\d,]+)\s*원(?:이|을)?\s*(?:정상\s*)?(?:결제|출금|납부|인출)|(?:결제|카드|이용)\s*대금\s*(?:자동\s*)?(?:이체|납부)\s*(?:출금\s*)?완료[^\d]{0,12}([\d,]+)\s*원|(?:선|즉시|바로)\s*결제(?:가|이)?\s*(?:정상\s*)?(?:완료|처리)\s*(?:되었|됐)[\s\S]{0,40}?금액\s*[:：]?\s*([\d,]+)\s*원|(?:선|즉시|바로)\s*결제(?:를|을)?\s*신청(?:하신|한)?\s*(?:금액)?\s*([\d,]+)\s*원(?:이|을)?\s*(?:정상\s*)?(?:결제|출금|납부|처리)\s*(?:되었|됐|완료)|(?:즉시\s*출금|바로\s*결제)\s*(?:금액)?\s*[:：]?\s*([\d,]+)\s*원(?:이|을)?\s*(?:정상\s*)?(?:완료|처리|출금)/;
  // 카드사가 보낸 '토스뱅크에서 N원 출금되었습니다' · 'N원이 입금되었습니다': 이것도 카드값을 낸 알림이에요
  var RE_BILL_CO = /([\d,]+)\s*원\s*(?:이|을)?\s*(?:정상\s*)?(?:출금|납부|입금)\s*(?:되었|됐|완료|처리)/;
  var RE_NOTICE = /예약\s*이체[^\n]{0,30}등록|(?:결제|출금|이체|납부|입금)\s*(?:될|할)?\s*\(?\s*예정|예정\s*금액|청구\s*금액|명세서|결제일\s*안내|납부\s*안내|대금\s*안내|수신\s*거부|무료\s*거부|\(광고\)|이벤트\s*당첨|요금\s*안내서|고지서|(?:^|[^드])대출[^\n]{0,24}승인(?![^\n]*(?:출금|입금))|(?:납부|결제|출금|이체|상환|납입)\s*하실\s*금액|대출이\s*실행|대출\s*(?:실행|상세)\s*안내|납입\s*(?:예정|기일)|(?:출금|결제|납입|상환|납부)일\s*(?:은|는|입니다|이에요|예요)|초과\s*납부|결제\s*계좌로\s*(?:환불|입금|돌려)|선물이?\s*도착|[\d,]+\s*원\s*\(?\s*\d{1,2}\s*[\/월.]\s*\d{1,2}\s*일?\s*기준|(?:이체|송금|출금)\s*예약(?:이|을)?\s*(?:등록|완료|접수|신청|했|되었|됐)|자동\s*(?:이체|납부|결제|송금)\s*(?:등록|신청|해지|변경)(?:이|을|를)?\s*(?:완료|되었|됐|접수|했)/;
  // 카드사·은행이 보낸 안내인데 금액과 '결제·이체'가 함께 적힌 것: 할인내역, 포인트 안내에 붙은 이번 달 결제금액, 할부 전환, 신청만 한 지연이체, 취소한 예약이체.
  // 이미 끝난 거래로 적힌 글(RE_DONE)에는 쓰지 않아요('… 12,000원 12/18 09:05 푸른식당 결제일할인 1,200원'은 진짜 결제예요)
  var RE_INFO = /\d+\s*명\s*중\s*\d+\s*명|할인\s*내역\s*안내|결제일\s*할인|할부\s*(?:로\s*)?(?:\d{1,2}\s*개월\s*)?(?:로\s*)?전환\s*(?:신청)?(?:이|을)?\s*(?:완료|되었|됐|했|하였|처리)|결제\s*금액\s*[\d,]+\s*원[^\n]{0,40}\(\s*\d{1,2}\s*[\/월.]\s*\d{1,2}\s*일?\s*기준|지연\s*이체[^\n]{0,30}(?:신청|접수)|예약\s*(?:이체|송금)[^\n]{0,30}취소|(?:오늘|내일|모레)[^\n]{0,40}원이?\s*(?:출금|결제|이체)(?:돼|되어)요/;
  // 이미 끝난 거래 뒤에 '환불은 3일 안에 입금 예정', '다음 출금예정일 12/25'처럼 앞일이 덧붙은 알림은 거래예요
  var RE_DONE = /[\d,]+\s*원[이을]?\s*(?:출금|입금|결제|이체|송금)\s*(?:되었|됐|하였|했)|승인(?:\s*취소)?\s[^\n]*?[\d,]+\s*원[^\n]*?\d{1,2}:\d{2}/;
  var RE_LATER = /(?:입금|지급|적립|차감)\s*예정|결제\s*예정\s*금액에서|다음\s*(?:달|번|결제|출금|납부)/;
  // 부탁·앞일·통계: '입금 부탁드려요', '납부해 주세요', '이체가 실행될 예정', '10,000원을 요청했어요', '내일 취소돼요', '이번 달 1,234,000원 썼어요'
  var RE_ASK = new RegExp('(?:입금|송금|이체|납부|결제|준비|충전)\\s*(?:을|를)?\\s*(?:처리\\s*)?(?:부탁|바랍니다|바라|요청)|부족\\s*금액|입금\\s*(?:이\\s*)?필요|(?:환불|취소|입금|송금|이체|결제|주문)[^\\n\\d]{0,8}(?:준비|진행|처리|확인)\\s*중|(?:입금|송금|이체|납부|결제|준비|충전)\\s*해\\s*(?:주세요|주시|줘|야)|보내\\s*(?:주세요|주시|줘)|' +
    '요청(?:했|하셨|이\\s*(?:왔|도착))|(?:실행|이체|출금|결제|납부|인출|송금|취소|소멸)\\s*(?:될|할|되실|하실)\\s*예정|청구서가?\\s*(?:도착|나왔)|(?:결제|납부|입금|송금)\\s*기한|' +
    '(?:내일|모레|곧)[^\\n]{0,12}(?:(?:취소|소멸|출금|결제|만료|이체)\\s*(?:돼|되|됩|예정)|나가요|나갑니다|빠져)|(?:이번|지난)\\s*(?:달|주)[^\\n]{0,24}?(?:썼|아꼈|절약|모았|이용\\s*(?:하셨|했|하였))|한\\s*달\\s*동안|' +
    '(?:입금|결제|송금|이체|납부)\\s*(?:확인\\s*)?(?:후(?![가-힣])|되면|하시면|하셔야|돼야|되어야)|(?:승인|대출|신청|이용|결제|환전|인출|사용)\\s*(?:이|가)?\\s*가능\\s*(?:합니다|해요|하세요|하십니다)|' +
    '다음\\s*(?:달|주|번|회차)\\s*(?:납입|결제|출금|이체|납부)');
  // 끝난 거래를 두고 말을 거는 글: 나눠 내기 권유, 후기 부탁, '방금 12,000원 결제한 푸른카페에서', '받기를 눌러야 입금돼요'. 결제가 끝났다고 적힌 글(RE_SURE)에 덧붙은 것이면 거래예요
  var RE_TALK = /나눠\s*내\s*(?:보세요|세요|기|볼)|(?:후기|리뷰)(?:를|도)?\s*(?:남겨|작성|써|쓰)|어떠셨(?:나|어|는)|[\d,]+\s*원\s*(?:을|를)?\s*결제한\s+[^\n\d]{1,20}에서|(?:받기|수락)(?:를|을)?\s*(?:눌러야|누르면|눌러\s*주)/;
  var RE_SURE = /완료|승인|잔액|누적|일시불|(?:결제|사용|이용)\s*(?:했|됐|되었|하였|하셨)/;
  // 다 내지 못한 카드값·대출('일부만 출금되어 연체중입니다'): 얼마가 나갔는지 몰라요
  var RE_LATE = /일부만\s*(?:출금|납부|결제|이체)|연체\s*(?:중|되었|됐|예정|안내|발생)/;
  // 한 주·한 달 동안 쓴 돈의 합계: '이번 주에 87,000원 결제했어요', '오늘까지 54,000원 결제했어요'
  var RE_PERIOD = /(?:(?:이번|지난)\s*(?:한\s*)?(?:주|달)|한\s*(?:주|달))\s*(?:에만|에는|에|은|동안|간)?\s*(?:총|모두|합계|벌써|이미)?\s*[\d,]+\s*(?:만\s*)?원|(?:오늘|어제|현재|지금)까지\s*(?:총|모두|합계|벌써)?\s*[\d,]+\s*(?:만\s*)?원/;
  // 돈이 오간 흔적(잔액·누적·날짜와 시각·일시불)이 없을 때만 광고·안내로 보는 말
  var RE_PROMO = /쿠폰|이벤트|혜택|응모|추첨|당첨|최대\s*[\d,]+\s*(?:만\s*)?원|받으세요|받아\s*가세요|드려요|드립니다|확인하세요|신청이?\s*(?:완료|취소)|해지|발급|한도\s*(?:가|상향|조정|변경)|만료|소멸|보낼게|걸게|줄게|(?:결제|승인|이용|사용|구매|가입)\s*하(?:시)?면/;


  // 문자·메신저 앱(은행·카드사가 아닌 사람과 회사의 글이 섞여 와요)
  var RE_MSG_APP = /메시지|문자|messag|sms|카카오톡|kakao\.?talk/i;
  // ---- 조각 찾기 --------------------------------------------------------------
  var RE_PHONE_G = /(?:^|[^\d-])(1[5-9]\d{2}-\d{4}|0\d{1,2}-\d{3,4}-\d{4})(?![\d-])/g;
  var RE_MOBILE_G = /(?:^|[^\d,])(01[016789]\d{7,8})(?!\d)/g; // 메모에 붙은 휴대폰 번호: '01012345678SKT'
  var RE_APPROVAL_G = /승인\s*번호\s*[:：]?\s*\d+/g;
  var RE_POINTS_G = /(?:적립|포인트|마일리지)?[^\S\n]*[\d,]+[^\S\n]*(?:P|점|포인트|마일)(?![A-Za-z가-힣])/g; // 같은 줄에서만: '결제금액 12,300 ⏎ 포인트 사용 0원'
  var RE_BAL = /(?:(?:계좌|통장|거래\s*후|이체\s*후)\s*)?(?:잔액|잔고|(?:이용|출금|사용)\s*가능\s*(?:금액|잔액|액))\s*(?:이|은|는)?\s*[:：]?\s*(-?[^\S\n]*[\d,]+)[^\S\n]*원?/;
  var RE_BAL_FX_G = /(?:잔액|잔고)\s*[:：]?\s*[A-Z]{3}\s*[\d,]+(?:\.\d+)?/g; // 외화 잔액('잔액JPY710,342')은 원화 잔액이 아니에요
  var RE_LIMIT_G = /(?:(?:총|월|일|잔여|이용|사용|결제)\s*(?:가능)?\s*)?한도\s*[:：]?\s*[\d,]+[^\S\n]*원?/g;
  var RE_CUM = /(?:총\s*)?누적(?:\s*(?:사용|이용))?(?:\s*금액)?\s*[:：]?\s*(-?[\d,]+)[^\S\n]*원?/;
  var FX_CODE = 'USD|US\\$|HK\\$|NT\\$|S\\$|A\\$|C\\$|EUR|JPY|CNY|GBP|HKD|SGD|AUD|CAD|VND|THB|TWD';
  var RE_FX = new RegExp('(' + FX_CODE + ')\\s*([\\d,]+(?:\\.\\d+)?)|([\\d,]+(?:\\.\\d+)?)\\s*\\(?\\s*(' + FX_CODE + '|달러|유로|엔|위안|파운드)(?![가-힣A-Za-z])\\)?|([$€£¥￥])\\s*([\\d,]+(?:\\.\\d+)?)', 'i');
  var RE_FX_ANY = /(?:^|[^A-Za-z])([A-Z]{3})\s*(\d[\d,]*\.\d{2})(?!\d)/; // 환율을 모르는 통화: 'RUB 299.00'
  var RE_INST = /\(?\s*(일시불|(\d{1,2})\s*개월(?:\s*할부)?|할부\s*(\d{1,2})(?:\s*개월)?(?![\/:\d]))\s*\)?/;
  var RE_MASKNAME_G = /[가-힣]\*{1,3}[가-힣](?:\s*(?:고객|회원)?\s*님)?|[가-힣]{2}\*(?:\s*(?:고객|회원)?\s*님)?|[가-힣]\*{2}(?:\s*(?:고객|회원)?\s*님)?|\*{2,}\s*님|(?:고객|회원)\s*님/g;
  // 카드 문자에서 카드 주인 이름만 적힌 줄: '김하늘님'
  var RE_OWNER_LINE_G = /(?:^|\s)[가-힣]{2,4}\s*(?:고객|회원)?\s*님[.,]?(?=\s|$)/g;
  var RE_KV_LABEL_G = /(?:가맹점\s*명?|사용처|이용처|상호\s*명?|거래처|적요|내용|메모|보낸\s*분|받는\s*분|입금자|수취인|거래\s*구분|거래\s*종류|구분|카드\s*번호|카드|계좌\s*번호|계좌|거래\s*금액|승인\s*금액|결제\s*금액|이용\s*금액|금액|거래\s*일시|승인\s*일시|이용\s*일시|일시|시간|잔액|누적\s*금액|할부)\s*[:：]/g;
  var RE_KV_MERCHANT = /(?:가맹점\s*명?|사용처|이용처|상호\s*명?)\s*[:：]\s*([^\n]+)/;
  var RE_KV_BARE = /(?:^|\s)(?:가맹점\s*명?|사용처|이용처)\s+(\S[^\n]*?)(?=\s*(?:거래|이용|승인|결제)\s*(?:시간|일시|금액|구분)|\s*누적|\s*잔액|\s*일시|\n|$)/;
  var RE_KV_PARTY = /(?:보낸\s*분|입금자|받는\s*분|수취인|거래처|적요|내용|메모)\s*[:：]\s*([^\n]+)/;

  // 쌍점 없이 줄 머리에 적힌 이름: '내용 홍길동'(부산은행), '의뢰인 나래상회'
  var RE_KV_LINE = /(?:^|\n)[^\S\n]*(?:내용|적요|거래처|보낸\s*분|받는\s*분|입금자|의뢰인|수취인)[^\S\n]+(\S[^\n]*)/;
  // 부분취소 글에 함께 적힌 처음 금액: '원승인 10,000원', '(원거래금액 10,000원)'. '나래병원 승인'·'10,000 원승인'은 아니에요
  var RE_FIRST_AMT_G = /(?:^|[^\d\s]\s+|[(\[\/,])(원(?:승인|거래|결제|매출|주문)(?:\s*(?:금액|일자|일시|일))?)(?=\s*[:：]?\s*[\d,]+)/g;
  // 카드 확인용 '0원 승인' ('수수료 0원'·'포인트 사용 0원'·'잔액 0원'은 아니에요)
  var RE_ZERO = /(?:승인|결제)\s*(?:금액)?\s*[:：]?\s*0[^\S\n]*원|(?:^|[^\d,.])0[^\S\n]*원\s*\(?\s*(?:정상\s*)?(?:승인|결제|일시불)/;

  // 혜택만 적힌 토막: '48원 캐시백 🎉', '- 100원 즉시할인', '120원 적립 받았어요', '캐시백 500원'
  var PERK = '(?:(?:즉시|청구|추가|현장|바로|결제일|결제|제휴|체크카드|카드|멤버십|보너스|포인트|머니|혜택)\\s*)*(?:캐시백|페이백|적립|할인)(?:\\s*(?:금액|혜택))?';
  var PERK_END = '(?:\\s*(?:을|를|이|가)?\\s*(?:취소|완료|예정|적용|성공|받았어요|받았습니다|받음|됐어요|됐습니다|되었어요|되었습니다|했어요|했습니다|들어왔어요|드려요|해\\s*드렸어요|해\\s*드렸습니다))?';
  var RE_PERK = new RegExp('^\\s*[-+✓*]?\\s*(?:약\\s*)?(?:[\\d,]+\\s*(?:원|P|점|포인트|머니)?\\s*(?:을|를)?\\s*' + PERK + PERK_END +
    '|' + PERK + PERK_END + '\\s*[:：]?\\s*[-+]?\\s*[\\d,]+\\s*(?:원|P|점|포인트|머니)' + PERK_END + ')[^가-힣A-Za-z\\d]*$');
  // 금액 바로 뒤의 혜택 말('12,000원 할인마트'·'100,000원 적립식펀드'는 아니에요)
  var RE_PERK_NEXT = new RegExp('^\\s*(?:을|를)?\\s*' + PERK + '(?:을|를|이|가|은|는)?(?=$|[^가-힣]|받|됨|됐|되|했|취소|완료|예정|적용|성공|들어|드려|해\\s*드)(?!\\s*[:：]?\\s*[-+]?[\\d,]+\\s*(?:원|P|점|포인트|%))');
  var RE_PERK_PAIRED = new RegExp('\\d\\s*(?:원|P|점|포인트|머니)\\s*' + PERK + '\\s*$');

  // '취소'가 진짜 취소를 뜻할 때만: '승인취소', '취소 12,500원', '(취소)', '취소되었습니다' (가게 이름 '취소없는여행사'는 아님)
  var RE_CANCEL = /취소(?![가-힣])(?!\s*(?:할\s*수|및|시|방법|규정|가능|문의))|취소\s*(?:승인|완료|되었|됐|처리|금액|접수|안내)|환불(?!\s*(?:불가|규정|안내|문의))/;

  var TYPE_WORDS = ('체크카드승인취소 체크카드결제취소 카드승인취소 카드결제취소 체크승인취소 체크취소 체크카드승인 체크카드취소 체크카드결제 타행이체 자동이체 카드결제 카드취소 카드승인 ' +
    '결제완료안내 결제취소안내 승인취소안내 입금안내 출금안내 결제안내 체크승인 신용승인 해외승인 매출취소 부분취소 승인취소 결제취소 할인취소 출금취소 입금취소 ' +
    '취소완료 결제완료 송금완료 입금완료 이체완료 출금완료 승인완료 요금납부 이자납부 입금 출금 지급 인출 승인 취소 결제 이체 송금 환불 사용 충전 납부').split(' ');
  // 은행이 적는 거래 방식: '스마트폰출금', '전자금융입금', '체크카드출금', '타행이체출금' …
  var TYPE_RE_G = new RegExp('(?:스마트폰|스마트|인터넷|모바일|전자금융|폰뱅킹|텔레뱅킹|오픈뱅킹|펌뱅킹|타행이체|타행|대체|자동이체|자동|체크카드|체크|카드|창구|지로|이체|CMS|ATM|CD|FB)\\s?(?:입금|출금)|' + TYPE_WORDS.join('|'), 'g');
  var AMT_TYPE = '입금|출금|지급|인출|승인|취소|결제|이체|송금|환불|사용|충전|납부|이용|거래|매출|일시불';

  var STOP = {};
  ('님 고객님 원 알림 안내 내역 승인내역 거래내역 입출금 입출금알림 이용안내 카드 체크 체크카드 신용 신용카드 법인카드 ' +
    '해외 국내 일시불 할부 통장 계좌 보통예금 저축예금 입출금통장 자유입출금 기본통장 MY 내 잔액 누적 결제 완료 금액 ' +
    '일시 시간 가맹점 본인 이용 사용 KRW 원화 한화 약 할인 청구할인 즉시할인 할인취소 적립 승인 취소 입금 출금 이체 송금 ' +
    '모바일 인터넷 스마트 Web발신 web발신 알림톡 출금알림 입금알림 승인알림 결제알림 거래알림 빠른 완료되었습니다 ' +
    '승인금액 결제금액 이용금액 거래금액 취소금액 사용금액 출금금액 입금금액 총금액 잔액조회 현장결제 간편결제 온라인결제 바코드결제 QR결제 정기결제 결제내역 결재내역 이용내역 입출금내역 사고예방 알리미 SOL알리미 스타알림 KB스타알림 체크승인 정상처리 요금안내 청구 건 ' +
    '되었습니다 했어요 했습니다 됐어요 감사합니다 고객 회원 개인 법인 가족 월 일 은행 뱅크 증권 금고 정상 총 무이자 제목').split(' ').forEach(function (w) { STOP[w] = 1; });

  var FX_DEFAULT = { USD: 1400, EUR: 1500, JPY: 9.5, CNY: 195, GBP: 1800, HKD: 180, SGD: 1050, AUD: 920, CAD: 1000, VND: 0.056, THB: 40, TWD: 44 };
  var FX_ALIAS = { 'US$': 'USD', 'HK$': 'HKD', 'NT$': 'TWD', 'S$': 'SGD', 'A$': 'AUD', 'C$': 'CAD', '$': 'USD', '€': 'EUR', '£': 'GBP', '¥': 'JPY', '￥': 'JPY', '달러': 'USD', '유로': 'EUR', '엔': 'JPY', '위안': 'CNY', '파운드': 'GBP' };

  // ---- 날짜 도우미 (한국 시간 고정, 서머타임 없음) ---------------------------
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function kst(date) {
    var t = new Date(date.getTime() + 9 * 3600000);
    return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate(), h: t.getUTCHours(), mi: t.getUTCMinutes(), s: t.getUTCSeconds() };
  }
  function fmt(p) { return p.y + '-' + pad(p.m) + '-' + pad(p.d) + ' ' + pad(p.h) + ':' + pad(p.mi); }
  function fmtNow(now) { return fmt(kst(now || new Date())); }
  // 'YYYY-MM-DD HH:mm' (한국 시간) → 밀리초
  function toMs(str) {
    var m = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?/.exec(String(str || ''));
    if (!m) return NaN;
    return Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0) - 9, +(m[5] || 0), +(m[6] || 0));
  }
  function fromMs(ms) { return fmt(kst(new Date(ms))); }
  function validDate(mo, d, h, mi) { return mo >= 1 && mo <= 12 && d >= 1 && d <= 31 && h >= 0 && h <= 23 && mi >= 0 && mi <= 59; }

  // ---- 가리기(마스킹) 도우미 --------------------------------------------------
  function rep(n) { var s = ''; for (var i = 0; i < n; i++) s += MASK; return s; }
  function maskRange(st, a, b) {
    if (b <= a) return;
    st.masked = st.masked.slice(0, a) + rep(b - a) + st.masked.slice(b);
  }
  function maskAll(st, re, groupIdx) {
    var s = st.masked, m;
    re.lastIndex = 0;
    while ((m = re.exec(s)) !== null) {
      if (!m[0].length) { re.lastIndex++; continue; }
      var a = m.index, b = m.index + m[0].length;
      if (groupIdx && m[groupIdx]) { a = m.index + m[0].lastIndexOf(m[groupIdx]); b = a + m[groupIdx].length; }
      maskRange(st, a, b);
    }
  }
  function take(st, re) {
    var m = re.exec(st.masked);
    if (m) maskRange(st, m.index, m.index + m[0].length);
    return m;
  }
  function toNum(s) {
    if (s == null) return null;
    var n = Number(String(s).replace(/[\s,]/g, ''));
    return isFinite(n) ? n : null;
  }
  function isBoundary(ch) { return !ch || /[\s\u0001\d()\[\]{}:：,.\-\/|·•→>~_'"]/.test(ch) || ch === '원'; }

  function findEarliest(list, s) {
    var best = null;
    for (var i = 0; i < list.length; i++) {
      var m = list[i][2].exec(s);
      if (m && (best === null || m.index < best.index)) best = { name: list[i][0], group: list[i][1], index: m.index, len: m[0].length };
    }
    return best;
  }
  function findBank(s) {
    var b = findEarliest(BANK_LIST, s);
    var m = SEC_RE.exec(s);
    if (m && (!b || m.index < b.index)) {
      var nm = m[0].replace(/\s+/g, '');
      b = { name: nm, group: nm, index: m.index, len: m[0].length, sec: true };
    }
    return b;
  }
  function byName(name) {
    var lists = [[CARD_LIST, 'card'], [BANK_LIST, 'bank'], [PAY_LIST, 'pay']];
    for (var i = 0; i < lists.length; i++) {
      for (var j = 0; j < lists[i][0].length; j++) {
        if (lists[i][0][j][0] === name) return { name: name, group: lists[i][0][j][1], kind: lists[i][1], index: -1, len: 0 };
      }
    }
    return null;
  }
  function hintFromApp(app) {
    if (!app) return null;
    for (var i = 0; i < APP_HINTS.length; i++) if (APP_HINTS[i][0].test(app)) return byName(APP_HINTS[i][1]);
    return null;
  }
  /** 앱 이름이나 꾸러미 이름(com.kbcard…)으로 어느 회사인지 알 수 있는지 */
  MT.appHint = function (app) { return !!hintFromApp(app); };
  // 목록에 없는 금융 앱: 앱 이름을 그대로 기관 이름으로
  function appAsInst(app) {
    var nm = String(app || '').trim();
    if (!nm || nm.length > 20 || /^[a-z]+(?:\.[a-z0-9_]+)+$/i.test(nm) || !RE_FIN_APP.test(nm) || /가계부|샐러드|브로콜리/.test(nm)) return null;
    return { name: nm, group: nm, kind: /은행|뱅크|뱅킹|저축|금고/i.test(nm) ? 'bank' : 'pay', index: -1, len: 0 };
  }

  /** 앱은 메신저·중고거래 앱인데 알림 제목이 회사 이름인 것: 당근페이, 디지털온누리상품권, SSGPAY */
  function titleAsInst(title) {
    var nm = String(title || '').trim();
    return nm.length <= 14 && /(?:상품권|화폐|온누리|페이|PAY|월렛)$/i.test(nm) && !/\s\S*\s/.test(nm) ? appAsInst(nm) : null;
  }

  function normalize(text) {
    var s = String(text == null ? '' : text).replace(/\r\n?/g, '\n');
    s = s.replace(/[！-～]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); });
    s = s.replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]/g, ''); // 눈에 안 보이는 글자(보낸 번호 앞뒤에 붙어 와요)
    s = s.replace(/[\u00A0\u2000-\u200A\u3000]/g, ' ');
    // '₩19,800' · 'KRW 14,907' → '19,800원'
    s = s.replace(/(?:[₩￦]|KRW)\s*(-?\d[\d,]*)(?!\s*원|[\d,]|\.\d)/gi, '$1원').replace(/[₩￦]/g, '');
    s = s.replace(/[ \t]{30,}/g, '   ');                                                        // 칸을 수백 개 띄워 온 글은 읽는 데 오래 걸려요
    // '오후 3:20' · '오후 3시 20분' · 'PM 3:20' · '03:20 PM' · '15시 20분' → '15:20'
    var clock = function (h, m, late) { h = Number(h) % 12 + (late ? 12 : 0); return (h < 10 ? '0' : '') + h + ':' + (m.length < 2 ? '0' : '') + m; };
    s = s.replace(/(오전|오후)\s*(\d{1,2})\s*:\s*(\d{2})|(오전|오후)\s*(\d{1,2})\s*시\s*(\d{1,2})\s*분/g, function (all, a, h, m, a2, h2, m2) { return clock(h || h2, m || m2, (a || a2) === '오후'); });
    s = s.replace(/(^|[^A-Za-z])(AM|PM)\s*(\d{1,2}):(\d{2})(?!\d)/gi, function (all, b, a, h, m) { return Number(h) > 12 ? all : b + clock(h, m, /p/i.test(a)); });
    s = s.replace(/(^|[^\d:])(\d{1,2}):(\d{2})(:\d{2})?\s*(AM|PM)(?![A-Za-z])/gi, function (all, b, h, m, sec, a) { return Number(h) > 12 ? all : b + clock(h, m, /p/i.test(a)); });
    s = s.replace(/(^|[^\d])([01]?\d|2[0-3])\s*시\s*([0-5]?\d)\s*분/g, function (all, b, h, m) { return b + (h.length < 2 ? '0' : '') + h + ':' + (m.length < 2 ? '0' : '') + m; });
    s = s.replace(/https?:\/\/\S+/gi, ' ');
    s = s.replace(/(\d{1,2}\/\d{2})(\d{2}:\d{2})/g, '$1 $2');                       // '05/1716:03'처럼 붙어 온 일시
    // 영문으로 받는 은행 문자: 'WOORI … PAY 25,000WON … BAL 7,960WON', 'HANABANK, … W/D:1,000 … Bal.:2,495,623'
    if (/^\s*(?:\[web\s*발신\]\s*)?(?:WOORI|HANABANK)\b/i.test(s.replace(/^\+?\d[\d-]{2,15}\n/, ''))) {
      s = s.replace(/\bWOORI\b/i, '우리은행').replace(/\bHANABANK\b/i, '하나은행').replace(/\bBAL\b\.?\s*:?/i, '잔액')
        .replace(/\b(?:PAY|W\/D)\b\s*:?/i, '출금').replace(/\b(?:RCV|DEP)\b\.?\s*:?/i, '입금').replace(/(\d)\s*WON\b/gi, '$1원');
    }
    s = s.replace(/\[\s*web\s*발신\s*\]|\[\s*(?:웹|국외|국제)\s*발신\s*\]|\[알림톡\]/gi, '');
    s = s.replace(/(자동\s*결제\s*\d{1,2}\s*\/\s*\d{1,2})\s*접수/g, '$1 승인');                                              // 삼성카드: '자동결제 12/14접수 / SK통신료 / 73,340원'
    s = s.replace(/\d{1,2}월\s*결제\s*금액(\s*[\d,]+\s*원)\s*(\d{1,2}\s*\/\s*\d{1,2})\s*출금\s*완료/, '$2 결제대금$1 출금 완료');       // 삼성카드: '12월 결제금액 N원 12/14출금완료'
    s = s.replace(/결제\s*대금\s*\(\d{4}\)\s*-?\s*([\d,]+\s*원\s*중\s*[\d,]+\s*원[^\n]{0,12}?)인출/, '결제대금 $1출금');                  // 신한카드: '결제대금(1234) - N원 중 M원 12/14일 인출 되었습니다'
    s = s.split('\n').map(function (l) { return l.replace(/^[ \t]+|[ \t]+$/g, ''); }).join('\n');
    s = s.replace(/\n{2,}/g, '\n').trim();
    // 문자 알림은 제목(첫 줄)이 보낸 번호예요(15881688, 1577-6200, +821012345678, 114 …). 금액으로 읽지 않게 떼요
    return s.replace(/^\+?\d[\d-]{2,15}\n(?=[^\n])/, '');
  }

  // ---- 날짜 꺼내기 --------------------------------------------------------------
  // 거래한 때가 아니라 '다음 출금일 · 사용기한 · 도착 예정 · 상담 시간 · 3/12회차'처럼 덧붙은 때인지: 앞뒤 말을 보거나, 받은 때보다 이틀 넘게 앞이거나, 휴대폰이 막 받은 알림(live)인데 일곱 달 넘게 지났으면 거래한 때가 아니에요
  var RE_DAY_BEFORE = /(?:다음|예정|기한|유효|기간|만기|만료|소멸|가입|상담|운영|점검|영업|관람|출발|방문|체크인|도착|무이자|행사|이벤트)[^\d\n]{0,12}$|[~∼]\s*$/, RE_DAY_AFTER = /^\s*(?:\([월화수목금토일]\)\s*)?(?:까지|이내|부터|도착|출발|체크인|만료|소멸|만기|예정|회차|회\b|회$|마리|판\b|~|∼|-\s*\d{1,2}[:\/])/;
  function otherDay(kind, text, a, b, ahead, live) {
    if (ahead > 2 * 86400000) return true;
    if (kind === 'YMDHM') return false;
    if (kind === 'MDHM') return !!live && ahead < -330 * 86400000;
    return RE_DAY_BEFORE.test(text.slice(Math.max(0, a - 16), a)) || RE_DAY_AFTER.test(text.slice(b, b + 12)) || (!!live && ahead < -210 * 86400000);
  }
  function takeDate(st, now, live) {
    var ref = kst(now || new Date());
    var refMs = Date.UTC(ref.y, ref.m - 1, ref.d, ref.h, ref.mi);
    var pats = [
      [/(20\d{2})\s*[.\-\/년]\s*(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})\s*일?\s*(?:\([월화수목금토일]\))?\s*(\d{1,2})\s*[:시]\s*(\d{2})(?:\s*[:분]\s*\d{2})?\s*(?:초|분)?/g, 'YMDHM'],
      [/(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*(?:\([월화수목금토일]\))?\s*(\d{1,2})\s*[:시]\s*(\d{2})\s*분?/g, 'MDHM'],
      [/(\d{1,2})\s*[\/.\-]\s*(\d{1,2})\s*(?:\([월화수목금토일]\))?[\s,]*(\d{1,2}):(\d{2})(?::\d{2})?/g, 'MDHM'],
      [/(\d{1,2})\s*[\/.\-]\s*(\d{1,2})[\s,]+(\d{1,2})\s*시\s*(\d{1,2})\s*분/g, 'MDHM'],
      [/(20\d{2})\s*[.\-\/]\s*(\d{1,2})\s*[.\-\/]\s*(\d{1,2})(?!\d)/g, 'YMD'],
      [/(\d{1,2})\s*월\s*(\d{1,2})\s*일(?:\s*\([월화수목금토일]\))?/g, 'MD'],
      [/(?:^|[^\d,.])(\d{1,2})\/(\d{1,2})(?:\s*\([월화수목금토일]\))?(?![\d\/])/g, 'MD'],
      [/(?:^|[^\d])([01]?\d|2[0-3]):([0-5]\d)(?![\d:])/g, 'HM']
    ];
    for (var i = 0; i < pats.length; i++) {
      var re = pats[i][0], kind = pats[i][1], m;
      re.lastIndex = 0;
      while ((m = re.exec(st.masked)) !== null) {
        var y = null, mo = ref.m, d = ref.d, h = ref.h, mi = ref.mi;
        if (kind === 'YMDHM') { y = +m[1]; mo = +m[2]; d = +m[3]; h = +m[4]; mi = +m[5]; }
        else if (kind === 'MDHM') { mo = +m[1]; d = +m[2]; h = +m[3]; mi = +m[4]; }
        else if (kind === 'YMD') { y = +m[1]; mo = +m[2]; d = +m[3]; }
        else if (kind === 'MD') { mo = +m[1]; d = +m[2]; }
        else if (kind === 'HM') { h = +m[1]; mi = +m[2]; }
        if (!validDate(mo, d, h, mi)) continue;
        if (y === null) {
          y = ref.y;
          if (kind === 'HM') {
            var t0 = Date.UTC(y, mo - 1, d, h, mi);
            if (t0 - refMs > 10 * 60000) { var pd = new Date(t0 - 86400000); y = pd.getUTCFullYear(); mo = pd.getUTCMonth() + 1; d = pd.getUTCDate(); }
          } else { var gap = Date.UTC(y, mo - 1, d, h, mi) - refMs; if (gap > 2 * 86400000) y -= 1; else if (gap < -360 * 86400000) y += 1; }
        }
        var start = m.index + (m[0].length - m[0].replace(/^[^\d]+/, '').length), endAt = m.index + m[0].length;
        if (otherDay(kind, st.text, start, endAt, Date.UTC(y, mo - 1, d, h, mi) - refMs, live)) { maskRange(st, start, endAt); continue; }
        maskRange(st, start, m.index + m[0].length);
        // 같은 글이 두 번 겹쳐 온 알림: 똑같은 일시가 또 있으면 함께 가려요
        var whole = st.text.slice(start, m.index + m[0].length), again = st.masked.indexOf(whole, start);
        while (whole.length >= 5 && again >= 0) { maskRange(st, again, again + whole.length); again = st.masked.indexOf(whole, again + 1); }
        return { date: fmt({ y: y, m: mo, d: d, h: h, mi: mi }), fromMsg: true, kind: kind, start: start, end: m.index + m[0].length };
      }
    }
    return { date: fmt(ref), fromMsg: false, kind: '', start: -1, end: -1 };
  }

  // ---- 계좌/카드 번호 꺼내기 ------------------------------------------------------
  function lastDigits(s) {
    var d = String(s).replace(/[^\d]/g, '');
    if (d.length < 2) return '';
    return d.length > 4 ? d.slice(-4) : d;
  }
  function takeAccount(st) {
    var s = st.masked, m;
    m = /(카드|체크|삼성|하나|우리|BC|비씨|NH|국민|신한|롯데|현대|통장|계좌|본인|법인|가족)\s*([\(\[])\s*([\d*]{3,8})\s*[\)\]]/.exec(s);
    if (m) {
      var a = m.index + m[0].indexOf(m[2], m[1].length);
      maskRange(st, a, m.index + m[0].length);
      return { id: lastDigits(m[3]), label: m[3] };
    }
    m = /(카드|체크|삼성|NH|법인|가족|롯데|하나|우리|신한|BC|비씨|승인)\s*([\d*]{4})(?=\s*(?:승인|취소|해외|사용|결제|매출)|\s|$)/.exec(s);
    if (m && /\d/.test(m[2]) && !/^\s*원/.test(s.slice(m.index + m[0].length))) {
      var a2 = m.index + m[0].length - m[2].length;
      maskRange(st, a2, m.index + m[0].length);
      return { id: lastDigits(m[2]), label: m[2] };
    }
    var pats = [/\d{2,6}-[\d*]{2,8}-[\d*]{1,8}(?:-[\d*]{1,4})?/, /\d{2,}\*{2,}\d+/, /\*+\d{3,}/, /\d{3,}\*{2,}/, /\d\*\d\*/, /[\(\[]\s*(\d{4})\s*[\)\]]/];
    for (var i = 0; i < pats.length; i++) {
      m = pats[i].exec(s);
      if (m) {
        maskRange(st, m.index, m.index + m[0].length);
        return { id: lastDigits(m[1] || m[0]), label: m[1] || m[0] };
      }
    }
    return { id: '', label: '' };
  }

  // ---- 종류(입금/출금 등) 낱말 가리기 ----------------------------------------------
  function maskTypeWords(st) {
    maskAll(st, /(?:결제|승인|송금|이체|입금|출금|충전|환불|취소|납부|사용)\s+완료/g);   // 띄어 쓴 '결제 완료'
    var s = st.masked, m;
    TYPE_RE_G.lastIndex = 0;
    while ((m = TYPE_RE_G.exec(s)) !== null) {
      var a = m.index, b = a + m[0].length;
      if (isBoundary(s.charAt(a - 1)) && isBoundary(s.charAt(b))) maskRange(st, a, b);
    }
  }

  // ---- 금액 고르기 --------------------------------------------------------------
  // 숫자마다 점수를 매겨 가장 그럴듯한 것을 골라요: '원'이 붙었나, 앞뒤에 승인·출금 같은 말이 있나, 잔액·한도·할인 뒤의 숫자는 아닌가
  var RE_CTX_BAD = /(?:잔액|잔고|누적|누계|한도|가능\s*(?:금액|액)?|잔여|할인(?:\s*취소)?|적립|포인트|캐시백|수수료|(?:^|[^\d\s]\s+|[(\[\/,])원(?:승인|거래|결제|매출|주문)(?:\s*금액)?|대출금|원금|이율|금리|번호|전월|이번\s*달|청구|기준)\s*(?:금액|액)?\s*[:：]?\s*[-(]?\s*$/;
  var RE_CTX_GOOD = new RegExp('(?:' + AMT_TYPE + ')(?:\\s*완료)?\\s*(?:금액|금|액)?\\s*[)\\]]?\\s*[:：]?\\s*-?\\s*$');
  var RE_CTX_LABEL = /금\s*액\s*[:：]?\s*-?\s*$/;
  var RE_CTX_NEXT = /^\s*(?:을|이|가)?\s*\(?\s*(?:정상\s*)?(?:승인|결제|입금|출금|송금|이체|사용|지급|인출|충전|환불|취소|납부|보냈|받았|냈|일시불|할부|체크|\d{1,2}\s*개월)/;
  function takeAmount(st) {
    var re = /(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?([^\S\n]*원)?/g, m, best = null, wons = 0;
    while ((m = re.exec(st.masked)) !== null) {
      var num = m[1], n = toNum(num), won = !!m[3], comma = num.indexOf(',') >= 0, a = m.index, end = a + m[0].length;
      if (n === null || n < 1 || n >= 1e11 || (m[2] && !won)) continue;
      var prev = st.masked.charAt(a - 1), next = st.masked.charAt(end);
      if (!won && !comma && (num.length >= 8 || /^0/.test(num))) continue;             // 전화번호·계좌번호
      if (!won && (/[*\d]/.test(prev) || /[*\d%]/.test(next) || /^\s*(?:개월|월|일|회|차|건|시|분|초|년|명|개|장|호|층|번|배|%)/.test(st.masked.slice(end)))) continue;
      var ctx = st.text.slice(Math.max(0, a - 18), a).replace(/\n/g, ' '), after = st.text.slice(end, end + 14).replace(/\n/g, ' ');
      var alone = /(?:^|\n)[^\S\n]*[-+]?$/.test(st.masked.slice(0, a)) && /^[^\S\n]*(?:\n|$)/.test(st.masked.slice(end));
      var score = (won ? 5 : 0) + (comma ? 2 : 0) + (alone ? 2 : 0) - (!won && !comma && n < 100 ? 3 : 0);
      if (won) wons++;
      if (!st.perkIn && RE_PERK_NEXT.test(after)) score -= 9;                           // '48원 캐시백'은 결제 금액이 아니에요
      // '48원 캐시백 900원 결제': '캐시백'은 앞 금액의 이름표라 뒤 금액에는 상관없어요
      // '알림수수료 500원 출금': 수수료만 빠져나간 알림은 그 수수료가 금액이에요
      if (RE_CTX_BAD.test(st.perkIn ? ctx.replace(/(?:캐시백|페이백)\s*(?:금액)?\s*[:：]?\s*$/, '') : ctx) && !(RE_PERK_PAIRED.test(ctx) && RE_CTX_NEXT.test(after)) && !(/수수료\s*$/.test(ctx) && /^\s*(?:이|을)?\s*출금(?!계좌)/.test(after))) score -= 9;
      else { if (RE_CTX_GOOD.test(ctx)) score += 4; if (RE_CTX_LABEL.test(ctx)) score += 3; }
      if (RE_CTX_NEXT.test(after)) score += 3;
      if (won && /^\s*(?:이상|이하|미만|초과|부터|까지)(?![가-힣])/.test(after)) score -= 12; // '50,000원 이상 결제하면'은 조건이에요
      // 가게 이름에 붙은 숫자(GS25, 11번가)는 금액이 아니에요
      if (!won && !comma && /[A-Za-z가-힣]$/.test(st.masked.slice(0, a)) && !RE_CTX_GOOD.test(ctx)) score -= 6;
      if (best === null || score > best.score) best = { score: score, n: n, a: a, b: end, won: won };
    }
    if (!best || best.score < 0) return null;
    if (!best.won && RE_ZERO.test(st.text)) return null;                               // '0원 승인'인데 '원' 없는 다른 숫자를 금액으로 읽지 않게
    // 금액이 둘 이상일 때, 고른 금액 바로 옆에 '결제'가 적혀 있는지: '48원 받았어요 / 16,250원 결제'
    st.paid = wons > 1 && (/^[^\S\n]*(?:을|이)?[^\S\n]*(?:결제|승인)(?:(?![가-힣])|\s*(?:완료|했|하였|됐|되었))/.test(st.text.slice(best.b)) || /(?:결제|승인)\s*(?:금액)?\s*[:：]?[^\S\n]*$/.test(st.text.slice(Math.max(0, best.a - 12), best.a)));
    maskRange(st, best.a, best.b);
    st.at = best.a;
    return best.n;
  }

  /** 혜택만 적힌 토막을 가린 글. 자리(글자 수)는 그대로 둬요 */
  function perksOut(s) {
    var found = '', rest = s.replace(/[^\n|│┃║⎸·•∙⋅・･‧]+/g, function (part) {
      return part.split(' / ').map(function (x) {
        if (!RE_PERK.test(x)) return x;
        found += x + '\n';
        return rep(x.length);
      }).join(' / ');
    });
    return { found: found, rest: rest };
  }

  // 은행 글에서 따로 떨어져 적힌 종류: '입금', '전자금융입금', '체크카드출금', '374원이 입금되었습니다'
  var RE_TYPED_G = /(?:^|[\s|│·,()\[\]])(?:스마트폰|스마트|인터넷|모바일|전자금융|폰뱅킹|텔레뱅킹|오픈뱅킹|펌뱅킹|타행이체|타행|대체|자동이체|자동|체크카드|체크|카드|창구|지로|이체|현금|CMS|ATM|CD|FB)?\s?(입금|출금)(?=$|[\s|│·,:：\d()\[\]-]|되었|됐)/g;
  function typedDir(t) {
    var io = '', m;
    RE_TYPED_G.lastIndex = 0;
    while ((m = RE_TYPED_G.exec(t)) !== null) { if (io && io !== m[1]) return ''; io = m[1]; }
    return io === '입금' ? 'in' : io === '출금' ? 'out' : '';
  }

  function direction(s, kind) {
    var t = s.replace(/입출금|세입금|미입금/g, '');
    if (/입금\s*취소/.test(t)) return { dir: 'out', cancel: true };
    if (/(?:공모|청약|증거금)[^\n]{0,12}환불/.test(t)) return { dir: 'in' };
    if (/(?:출금|결제|승인|이체|송금|카드|체크|부분|매출)(?:이|가|을|를)?\s*취소(?:(?![가-힣])|\s*(?:완료|되었|됐|처리|금액|안내))|환불/.test(t)) return { dir: 'in', cancel: true };
    // 이름에 든 말('나래페이결제' 입금, '입금대행센터' 출금)보다 따로 적힌 종류가 먼저예요
    var typed = kind === 'bank' && typedDir(t);
    if (typed) return { dir: typed };
    if (/님(?:이|께서|으로부터)\s*(?:(?:정산\s*)?요청하신\s*)?(?:보낸\s*[\d,]+\s*원|[\d,]+\s*원[을이]?\s*(?:보냈|입금|송금|이체))/.test(t)) return { dir: 'in' };
    if (/님(?:에게|께)\s*[\d,]+\s*원[을이]?\s*받았/.test(t)) return { dir: 'in' };
    if (!/출금|이체\s*반환\s*수수료/.test(t) && /[\d,]+\s*원[이을]?\s*반환\s*(?:되었|됐|완료)/.test(t)) return { dir: 'in' };
    if (!/출금/.test(t) && /(?:보험금|지원금|장려금|환급금?|배당금|캐시백|이자|급여)[^\n]{0,14}지급|(?:보험금|지원금|장려금|환급금|배당금|연금|수당)[^\n]{0,40}계좌로\s*지급/.test(t)) return { dir: 'in' }; // 내가 받는 '지급'
    if (/님(?:에게|께)\s*(?:[\d,]+\s*원[을이]?\s*)?(?:보냈|송금|(?:자동\s*)?이체)/.test(t)) return { dir: 'out' };
    // 가게 이름에 든 '입금식당'·'출금공방'은 방향이 아니에요
    var tail = '(?![가-힣])|(?=되|됐|돼|완료|했|하였|이|을|액|금액|안내|취소)';
    var reIn = new RegExp('입금(?:' + tail + ')|받았|들어왔|도착했'), reOut = new RegExp('출금(?:' + tail + ')|지급|인출|보냈|송금\\s*완료|결제|승인|납부|냈어요|냈습니다|납입|썼');
    var iIn = t.search(reIn), iOut = t.search(reOut);
    if (iIn >= 0 && iOut < 0) return { dir: 'in' };
    if (iOut >= 0 && iIn < 0) return { dir: 'out' };
    if (iIn >= 0 && iOut >= 0) return { dir: iIn < iOut ? 'in' : 'out' };
    if (kind === 'pay' && /충전/.test(t)) return { dir: 'in', topup: true };
    if (/이체|송금|사용/.test(t)) return { dir: 'out' };
    return null;
  }

  function cleanChunk(c) {
    return c.replace(/\(주\)|㈜|주식회사|\(유\)|유한회사|\(사\)|\(재\)/g, ' ')
      .replace(/^[\s\[\]\(\)<>{}.,\-_'"*:：;|\/\\!?○●■▶▷◆※【】「」『』]+|[\s\[\]\(<>{}.,\-_'"*:：;|\/\\!?○●■▶▷◆※【】「」『』]+$/g, '')
      .replace(/\s+/g, ' ').trim()
      .replace(/^([^()]*)\)+$/, '$1').trim();   // 짝 없는 닫는 괄호만 떼요: '씨유(CU)'는 그대로
  }
  function goodChunk(c, inst) {
    if (!c || c.length < 1) return false;
    if (!/[가-힣A-Za-z]/.test(c)) return false;
    if (STOP[c] || STOP[c.replace(/\s+/g, '')]) return false;
    if (inst && (c === inst.name || c === inst.group)) return false;
    var bk = inst && findBank(c); // 두 번 적힌 기관 이름: 제목 '신한은행 잔액조회' + 본문 '[신한은행]…'
    if (bk && bk.group === inst.group && bk.len === c.length) return false;
    if (/^(?:님|원|으로|로|에서|에게|께|에|의|는|은|가|이|를|을|와|과|도)$/.test(c)) return false; // 기관 이름 뒤에 남은 조사
    if (/^(?:내\s*)?(?:계좌|통장)(?:에서|에|으로|로|의|이|가)?$/.test(c)) return false;             // '신한은행 계좌에 50,000원이 입금됐어요'
    if (/^(?:을|를|이|가)?\s*(?:결제|사용|송금|이체|충전|출금|입금)\s*(?:했어요|했습니다|하셨습니다|하셨어요|하였습니다|완료|되었습니다|되었어요|됐어요|됐습니다)?$/.test(c)) return false;
    return true;
  }
  function chunks(st) {
    // ' / '로 칸을 나눈 앱 알림도 있어요: '동네식당 / 신용(일시불,1*2*) / 11.09 15:16'
    var out = [], s = st.masked.replace(/[^\S\n]\/[^\S\n]/g, MASK + MASK + MASK).replace(/\.{2,}/g, function (d) { return rep(d.length); }), re = /[^\u0001\n|│┃║⎸·•∙⋅・･‧ㆍ…→>~:：\[\]]+/g, m;
    while ((m = re.exec(s)) !== null) {
      var parts = m[0].split(/\s{2,}/), off = 0;
      for (var i = 0; i < parts.length; i++) {
        var idx = m[0].indexOf(parts[i], off);
        off = idx + parts[i].length;
        var c = cleanChunk(parts[i]);
        if (c) out.push({ s: m.index + idx, text: c, tag: s.charAt(m.index - 1) === '[' });
      }
    }
    return out;
  }
  // 가게 이름 뒤에 이어 붙은 안내: '번개장터 결제한 돈 일부를 돌려받을 수 있어요', '이마트 M포인트 300 적립'
  function cutTail(s) {
    return s.replace(/\s+(?:결제한|보너스|포인트|적립|캐시백|할인|추가|환불은|취소\s*금액은|다음)\s[^\n]*(?:요|다|예정|안에|가능|지급)\.?$/, '')
      .replace(/\s+[A-Za-z]*\s*포인트\s*[\d,]*\s*(?:점|P)?\s*적립.*$/, '');
  }
  function cleanName(s) {
    s = String(s || '').replace(/^\s*01[016789]\d{7,8}/, '').replace(/\s*님$/, '').replace(/^\s*\(?[A-Z]{2}\)\s*/, ''); // 메모 앞 전화번호, '(US)AMAZON'
    s = cutTail(s).replace(/([가-힣])(?:사용|승인)$/, '$1').replace(/\s+(?:이용|결제|승인|사용|거래|출금|입금)\s*금액$/, '').replace(/([가-힣A-Za-z0-9)])에서$/, '$1');
    s = cleanChunk(s).replace(/([가-힣A-Za-z])_\d{4}$/, '$1');   // 청구한 달이 붙은 이름: '푸른렌탈_2607'
    return s.length > 40 ? s.slice(0, 40) : s;
  }
  // 내 통장을 가리키는 말: '내 토스뱅크 통장', '입출금통장(3333)', '모임통장'
  function isMyAccount(s) { return /통장|계좌|저축예금|보통예금|입출금/.test(s) && !/님/.test(s); }

  /** 문장·화살표로 적힌 상대방: '내 통장 → 현대카드', '통장에서 현대카드로 325,057원이 출금됐어요', '…이 출금됐어요. SKT' */
  function partyFromSentence(s, dir, inst) {
    var m = /([^\n|│→]+?)\s*(?:→|->|➔|➜|⇒)\s*([^\n|│→]+)/.exec(s), l, r;
    if (m) {
      l = m[1].replace(/^\s*[\d,]+\s*원\s*(?:입금|출금|이체|송금)\s*/, '').trim(); r = m[2].trim();
      var pick = dir === 'in' ? l : r, other = dir === 'in' ? r : l;
      if (isMyAccount(pick.replace(/\([^)]*\)?/g, '')) && !isMyAccount(other)) pick = other;
      return cleanName(pick.replace(/^(.*?[가-힣A-Za-z].*?)\s*\([^)]*\d{3,}[^)]*\)?\s*$/, '$1'));
    }
    var pats = [
      /(?:통장|계좌|예금)\s*(?:\([^)]*\))?\s*에서\s+([^\n]+?)\s*(?:으로|로|에)\s*[\d,]+\s*원[이을]?\s*(?:자동\s*)?(?:출금|이체|송금|납부|결제|보냈)/,
      /([^\s\n]+?)\s*님(?:이|께서|으로부터)\s*(?:(?:정산\s*)?요청하신\s*|(?!보낸)[가-힣]{1,6}\s+)?(?:보낸\s*[\d,]+\s*원|[\d,]+\s*원[을이]?\s*(?:보냈|입금|송금|이체))/,
      /([^\s\n]+?)\s*님(?:에게|께)\s*(?:[\d,]+\s*원[을이]?\s*)?(?:보냈|받았|송금|(?:자동\s*)?이체)/,
      /([^\n]+?)\s*에서\s*(?:[\d,]+\s*원\s*[을이]?\s*)?(?:[가-힣A-Za-z]{1,10}로\s*)?(?:결제|사용|승인)\s*(?:하고|했|하였|하셨|됐|되었|완료|승인|\n|$)/,
      /([^\n]+?)\s*에서\s*[\d,]+\s*원\s*[을이]?\s*(?:결제|사용|승인|썼)/,
      /[\d,]+\s*원[이을]?\s*(?:출금|입금|이체|송금|결제|납부)\s*(?:됐|되었|했|하였)[가-힣]*[.!]\s+([^\n.!]+)$/m
    ];
    for (var i = 0; i < pats.length; i++) {
      m = pats[i].exec(s);
      if (!m) continue;
      var nm = m[1].replace(/^.*(?:사용하여|사용해서|사용해|이용하여|이용해)\s+/, '').replace(/^\s*[가-힣*]{2,5}\s*(?:고객)?\s*님[,.]?\s+(?=\S)/, '');   // '홍길동님, 푸른가게에서'
      if (inst && inst.index >= 0) nm = nm.replace(s.substr(inst.index, inst.len), '').replace(/^\s*(?:으로|로)\s+/, ''); // '토스페이로 해솔마켓에서'
      if (i > 0 && isMyAccount(nm)) continue;
      nm = cleanName(nm);
      if (/(?:은행|뱅크)$/.test(nm) && i >= 3) continue;
      // '…되었습니다.' 뒤에 붙은 '잔액 880,000원'·'누적 512,000원'·'자세히 보기'는 이름이 아니에요
      if (i === 5 && /^\(?\s*(?:(?:거래|출금|입금|이체)\s*후\s*)?(?:통장\s*)?(?:잔액|잔고|잔여\s*한도)(?=[\s:：\d-]|은)|^누적\s*(?:금액|이용\s*금액)?\s*[:：]?\s*\d|^이용\s*(?:가능|일시)|^(?:포인트|할인)\s*\d|^\d{1,2}\s*개월\s*할부|^승인\s*번호|보기$|^(?:앱에서\s*)?확인(?:하기)?$|^바로가기|^실시간\s*알림$|\s[\d,]{3,}\s*원/.test(nm)) continue;
      if (nm && !/(?:습니다|어요|세요)$|예정|^다음\s|문의|고객센터/.test(nm) && goodChunk(nm, inst)) return nm;
    }
    // 이자: '마이너스대출의 이자 10,421원을 냈어요', '오늘은 정기이자 받는 날!'
    m = /([가-힣A-Za-z0-9 ]{0,12}대출)\s*(?:\([^)]*\))?\s*의\s*이자/.exec(s);
    if (m && dir === 'out') return cleanName(m[1]) + ' 이자';
    m = dir === 'in' && /배당금|분배금/.exec(s);
    if (m) return m[0];
    m = dir === 'in' && /(?:정기|예금|적금|통장|결산|저금통|파킹)?\s*이자/.exec(s);
    if (m && /이자\s*(?:받|가\s*(?:들어|입금)|를?\s*받|입금|지급)/.test(s)) return m[0].replace(/\s+/g, '');
    return '';
  }

  /** 남은 글 조각에서 가게(상대방) 고르기 */
  function partyFromChunks(st, inst, kind, dt, title) {
    var cs = chunks(st).filter(function (c) { return goodChunk(c.text, inst); }), best = null;
    // 제목 줄: 보낸 사람 이름·'요금납부 출금' 같은 머리글이라 다른 후보가 없을 때만 써요
    var titleEnd = title && st.text.indexOf(title) === 0 ? title.length : 0;
    for (var i = 0; i < cs.length; i++) {
      var c = cs[i], t = cutTail(c.text), score = -i * 0.01;
      if (kind === 'card' && dt.end >= 0 && c.s >= dt.end) score += 4;
      if (kind === 'card' && /^(?:신한|삼성|현대|KB|롯데|하나|우리|NH|BC)\s*[A-Za-z][A-Za-z0-9 ]*$/.test(t) && t.indexOf(inst.group) === 0) continue; // 카드 상품 이름: '현대 ZERO'
      if (c.s < titleEnd) score -= 5;
      if (/^(?:이번|지난|다음)\s*(?:달|주)(?![가-힣])|^(?:적립|할인|지급|차감)\s*예정$/.test(t)) score -= 6;                      // '이번 달 하나머니 500원 적립 예정'
      if (c.tag) score -= 3;                                                             // '[사고예방]' 같은 꼬리표
      if (isMyAccount(t)) score -= 4;
      if (/^(?:이체|송금|출금|인출)?\s*수수료$/.test(t)) score -= 3;                      // '10,500원(수수료 500원)'
      if (kind === 'card' && /^(?:신한|삼성|현대|국민|롯데|하나|우리|농협|비씨|BC|NH|KB|씨티|기업)$/.test(t)) score -= 5; // '국민(1234)'에서 남은 카드사 이름
      if (kind !== 'bank' && /(?:카드|체크)$/.test(t)) score -= 5;                      // '네이버 현대카드'
      if (/(?:습니다|니다|어요|아요|에요|예요|세요|해요|하기|받기|보기|바랍니다|까요)[.!]?(?:\s*\([^)]*\)?)?$/.test(t)) { if (/\s/.test(t)) continue; score -= 6; } // 덧붙은 문장은 이름이 아니에요
      if (/^(?:미국|일본|중국|영국|프랑스|독일|이탈리아|스페인|캐나다|호주|홍콩|대만|태국|베트남|싱가포르|아일랜드|네덜란드|룩셈부르크)$/.test(t)) score -= 3;
      if (/^[A-Za-z]{1,2}$/.test(t)) score -= 2;
      if (best === null || score > best.score) best = { score: score, text: t };
    }
    return best ? cleanName(best.text) : '';
  }

  /** 카드값을 낸 알림 → 그 카드에 '카드대금'(카드 잔액이 줄어요). 카드 이름을 모르면 서버가 출금일로 카드를 찾아요 */
  function billNotice(res, s, m, opts) {
    var amount = toNum(m.slice(1).filter(Boolean)[0]);
    if (!(amount > 0)) { res.reason = 'bill_zero'; return res; }
    var card = findEarliest(CARD_LIST, s), hint = hintFromApp(opts.app);
    var inst = card || (hint && hint.kind === 'card' ? hint : null);
    var dt = takeDate({ text: s, masked: s }, opts.now, opts.live);
    var bill = {
      kind: 'card', billPaid: true, dir: 'in', amount: amount, merchant: '카드값 출금', category: '카드대금', memo: '카드사 결제일 알림',
      date: dt.date, dateFromMsg: dt.fromMsg, balance: null, installment: '', accountId: '', warnings: [], raw: res.raw
    };
    if (!inst) { res.reason = 'unknown_institution'; res.bill = bill; return res; }
    bill.ok = true; bill.institution = inst.name; bill.group = inst.group;
    return bill;
  }
  // 글머리 [ ] 안에 회사 이름 대신 오는 말
  var RE_TAG_WORD = /알림|안내|승인|취소|결제|입금|출금|이체|송금|체크|카드|은행|뱅크|금고|페이|머니|증권|저축|신협|농협|수협|우체국|통장|일시불|할부|해외|국내|자동|이용|사용|내역|거래|본인|가족|법인/;
  /** 문자·메신저로 온 글을 그 금융 회사가 보낸 것이 아닌지: 카카오톡은 보낸 이, 문자는 글머리의 [회사]로 알아봐요 */
  function notSaidBy(s, inst, opts) {
    var who = String(opts.title || '').trim();
    if (/카카오톡|kakao\.?talk/i.test(opts.app || '') && who && !RE_FIN_APP.test(who) && !RE_CITY_PAY.test(who) && !findEarliest(CARD_LIST, who) && !findBank(who) && !findEarliest(PAY_LIST, who) && !hintFromApp(who)) return true;
    var tag = /^(?:[^\n\[]{0,30}\n)?\s*\[([^\]\n]{2,20})\]/.exec(s);
    return !!tag && inst.index >= tag[0].length && !RE_TAG_WORD.test(tag[1]) && !/누적/.test(s);
  }
  /** 한 줄짜리 카드 승인 글은 '누적 N원'으로 끝나요. 그 아래에 덧붙은 줄(취소 문의, 결제예정금액, 광고)이 종류를 바꾸지 않게 잘라요 */
  function cutAfterSum(s) {
    var ls = s.split('\n');
    for (var i = 0; i < ls.length - 1 && i < 4; i++) {
      if (/승인|취소/.test(ls[i]) && /[\d,]\s*원/.test(ls[i]) && /\d{1,2}:\d{2}/.test(ls[i]) && /누적\s*-?[\d,]+\s*원\s*$/.test(ls[i])) return ls.slice(0, i + 1).join('\n');
    }
    // 여러 줄로 온 승인 글: '누적 N원' 줄 아래에 '승인취소 문의 · 결제예정금액 · 이용대금명세서 · 수신거부' 같은 안내 줄이 붙었으면 그 앞까지만 봐요
    for (var j = 1; j < ls.length - 1 && j < 9; j++) {
      var up = ls.slice(0, j + 1).join('\n');
      if (/^\s*누적\s*(?:금액)?\s*[:：]?\s*-?[\d,]+\s*원\s*$/.test(ls[j]) && /승인|취소/.test(up) && /\d{1,2}[\/.]\d{1,2}/.test(up) && /문의|명세서|예정|수신\s*거부|\(광고\)|고객\s*센터|신고|사유/.test(ls.slice(j + 1).join('\n'))) return up;
    }
    // 누적 줄 없이 '결제예정일 1월 14일'로 끝나는 승인 글: 끝줄은 카드값이 나가는 날이에요
    var body = ls.slice(0, -1).join('\n');
    if (ls.length > 1 && /^\s*(?:다음\s*)?(?:결제|출금|청구)\s*예정\s*일?\s*[:：]?\s*\d[\d\s년월일.\/\-()]*$/.test(ls[ls.length - 1]) && /승인/.test(body) && /\d\s*원/.test(body)) return body;
    return s;
  }
  /** '어제 45,000원 썼어요' · '지난달 페이머니로 230,000원 결제했어요' · '12월 누적 이용금액은 …'처럼 여러 건을 묶어 알려 주는 글인지.
   *  이름 자리에 때(어제·이번 달·12월)와 셈하는 말만 남을 때만 그렇게 봐요 — '12월 관리비'·'오늘 식당'은 진짜 거래일 수 있어요 */
  var RE_WHEN = /(^|\s)(?:어제|오늘|이번\s*(?:주|달)|지난\s*(?:주|달)|\d{1,2}\s*[월일])(?:까지|동안|에|엔|은|는)?(?=\s|$)/g;
  function isSumUp(s, nm) {
    if (/이번\s*달[^\d\n]{0,6}입금\s*[\d,]+\s*원[^\d\n]{0,6}출금\s*[\d,]+\s*원/.test(s)) return true;
    if (!nm || /입금|출금|이체|송금|보냈|받았|→/.test(s)) return false;
    var cut = nm.replace(RE_WHEN, ' ');
    if (cut === nm) return false;
    return !cut.replace(/(?:총|모두|합계|누적|이용|사용|결제|지출|쓴\s*돈|금액|페이\s*머니|머니|(?:네이버|카카오|토스)(?:\s*페이)?|카드|포인트)(?:으로|로|은|는|이|을|를|액)?/g, ' ').replace(/[\s\d~.,·:]/g, '');
  }
  var RE_RELAY = /(?:은행|뱅크|농협|수협|신협|금고|우체국)\s*(?:계좌|통장)(?:에서|에|으로)?\s*[\d,]+\s*원(?:이|을)?\s*(?:입금|출금)(?![가-힣])|(?:은행|뱅크|농협|수협|신협|금고|우체국)\s*(?:계좌|통장)(?:에서|에|으로)?\s*[\d,]+\s*원(?:이|을)?\s*(?:입금|출금)(?=되|됐|했|완료)/;
  /** 은행이 보낸 거래 한 건의 모양: 날짜와 시각, '출금 50,000(원)', '잔액 500,000'. 이런 글의 '고지서납부'·'(12/20 기준)'은 안내가 아니라 적요예요 */
  function isSlip(s) {
    return /\d{1,2}\s*[\/.\-]\s*\d{1,2}[\s,(]*\d{1,2}:\d{2}/.test(s) && /(?:입금|출금|지급|이체)\s*-?[\d,]*\d{3}|\d{3}\s*원?\s*(?:입금|출금|지급|이체)/.test(s) &&
      /잔액\s*[:：]?\s*-?\d/.test(s) && !/예정|신청|안내|하실|부탁|바랍니다|까지/.test(s);
  }
  /** 은행 거래 글 끝에 덧붙은 '잔액이 부족하면 자동이체가 되지 않을 수 있어요' 같은 문장 떼기 */
  function cutIf(s) {
    var t = s.replace(/(?:^|\n|[.!]\s)[^\n.!]*(?:하면|되면|경우|부족\s*시)[^\n.!]*(?:수\s*있(?:어요|습니다)|됩니다|돼요|주세요|바랍니다)[.!]?/g, '');
    return t !== s && isSlip(t) ? t : s;
  }
  /** 한 주·한 달 합계를 알려 주는 문장뿐인지(진짜 결제 뒤에 덧붙은 것이면 아니에요) */
  function onlySum(s) {
    if (!RE_PERIOD.test(s) || /승인|일시불|누적|잔액|출금|입금|이체|송금|납/.test(s)) return false;
    return !/\d[\d,]*\s*원/.test(s.split(/\n|[.!?]\s/).filter(function (x) { return !RE_PERIOD.test(x); }).join('\n'));
  }
  var RE_UTIL = /(?:수도|전기|도시가스|가스|통신|인터넷|휴대폰|전화|난방)\s*(?:요금|료|비)|관리비|보험료|지방세|국세|자동차세|재산세|주민세|취득세|과태료|범칙금|통행료|등록금|수업료|학원비|교육비|급식비|렌탈료|렌탈비|월세|기부금|후원금/;
  /** 카드사가 보낸 '카드값을 냈어요' 알림인지 (승인·취소·일시불 같은 말이 있으면 카드로 쓴 거래예요) */
  function billMatch(s, opts) {
    if (/잔액|잔고/.test(s)) return null;
    var hint = hintFromApp(opts.app), card = findEarliest(CARD_LIST, s), m = RE_BILL_PART.exec(s) || RE_BILL_PAID.exec(s) || RE_BILL_REV.exec(s);
    if (m) return m;
    // 가게에 미리 낸 돈('○○카페 선결제')도 있어서, '선결제'는 카드사가 말할 때만 카드값이에요
    m = (card || (hint && hint.kind === 'card')) && (RE_BILL_PRE.exec(s) || RE_BILL_PRE2.exec(s));
    if (m) return m;
    if (/승인|취소|환불|일시불|누적|캐시백|환급|포인트|할부|대출|현금\s*서비스|카드론/.test(s)) return null;
    if (RE_UTIL.test(s)) return null;                                             // 카드로 낸 공과금·요금('수도요금 45,000원 납부 완료')은 쓴 돈이에요
    // 카드사가 말하는 알림: 카드사 앱이거나, 글이 [롯데카드]로 시작하거나, 보낸 사람 이름이 그 카드사
    if (!((hint && hint.kind === 'card') || (card && (/^\s*\[/.test(s) || card.index < 3) && !(hint && hint.kind !== 'card')))) return null;
    return RE_BILL_NOW.exec(s) || RE_BILL_CO.exec(s);
  }

  /**
   * 알림 글자 하나를 읽습니다.
   * opts: { now: Date(받은 시각), app: '앱 이름/패키지', title: '알림 제목', rates: {USD:1400,...} }
   */
  function parse(text, opts) {
    opts = opts || {};
    var raw = String(text == null ? '' : text);
    var s = normalize(raw);
    var res = { ok: false, raw: raw };
    if (!s) { res.reason = 'empty'; return res; }
    s = cutIf(cutAfterSum(s));
    var slip = isSlip(s);
    if (RE_OTP.test(s)) { res.reason = 'otp'; return res; }
    if (/\[\s*(?:국외|국제)\s*발신\s*\]/.test(raw)) { res.reason = 'notice'; return res; }
    // 다른 가계부 앱이 다시 알려 주는 글('어제 신한카드로 12,000원을 썼어요'). 카드·은행 알림으로 이미 적었어요
    if (/가계부|샐러드|salad|브로콜리|broccoli/i.test(opts.app || '')) { res.reason = 'notice'; return res; }
    // 광고 글 속의 '거절'·'실패' 같은 낱말을 승인 거절로 읽지 않게, (광고) 표시가 있으면 먼저 걸러요
    if (/\(광고\)/.test(s)) { res.reason = 'notice'; return res; }
    // 날짜·시각·입출금 금액·잔액이 다 적힌 은행 거래 글의 '하이패스미납' 같은 말은 적요예요
    // '미납 통행료 45,000원 결제가 완료되었습니다': 밀린 것을 이제 낸 거래예요
    var paidUp = /(?:결제|납부)(?:가|를|이|을)?\s*(?:정상(?:적으로)?\s*)?(?:완료|되었|됐|했|하였)/.test(s) || (/승인/.test(s) && /일시불|누적|\d\s*개월/.test(s)) || (/→/.test(s) && /[\d,]+\s*원\s*(?:출금|송금)/.test(s));
    if (RE_DECLINED.test(paidUp ? s.replace(/미납\s*(?=통행료|과태료|요금|관리비|세금|보험료|벌금)/g, ' ') : s) && !(slip && !/실패|불가|불능|거절|거부|부족|차단|보류|정지|오류|못\s*했|안\s*(?:됐|되었)|되지\s*(?:않|못)/.test(s))) { res.reason = 'declined'; return res; }
    var billM = !/예정/.test(s) && billMatch(s, opts);
    if (billM) return billNotice(res, s, billM, opts);
    // 카드사가 '단기카드대출 300,000원이 입금되었습니다'라고 알리는 글: 쓴 돈도 받은 돈도 아니고, 통장에 들어온 것은 은행이 따로 알려 줘요
    var ch = hintFromApp(opts.app), cc = findEarliest(CARD_LIST, s);
    if (/(?:단기|장기)\s*카드\s*대출|현금\s*서비스|카드론/.test(s) && /(?:입금|이체|송금|지급)\s*(?:되|됐|완료|했|하였)/.test(s) && !/잔액/.test(s) && ((ch && ch.kind === 'card') || (cc && cc.index < 4))) { res.reason = 'notice'; return res; }
    // 공과금·관리비처럼 '납부 완료'라고만 적힌 글(은행·페이 앱)
    var paidFee = /납부(?:가|를|이|을)?\s*(?:정상(?:적으로)?\s*)?(?:완료|되었|됐|했|하였)/.test(s);
    if (!slip) {
      if (RE_NOTICE.test(paidUp ? s.replace(/고지서|요금\s*안내서|명세서/g, ' ') : s) && !(RE_LATER.test(s) && RE_DONE.test(s))) { res.reason = 'notice'; return res; }
      if (RE_INFO.test(s) && !RE_DONE.test(s)) { res.reason = 'notice'; return res; }
      if (RE_LATE.test(s) || (RE_TALK.test(s) && !RE_SURE.test(s)) || onlySum(s)) { res.reason = 'notice'; return res; }
      // 계좌가 맞는지 보려고 보낸 1원, 공모주를 몇 주 받았는지와 돌려받을 돈
      if (/(?:^|[^\d,])1\s*원/.test(s) && /인증/.test(s) && !/잔액/.test(s)) { res.reason = 'notice'; return res; }
      if (/(?:공모주?|청약)[\s\S]{0,60}배정/.test(s) && !/(?:입금|지급|환급|환불|출금)\s*(?:되|됐|완료|했|하였)|잔액/.test(s)) { res.reason = 'notice'; return res; }
    }

    // 약속만 적힌 글: '매월 25일 200,000원 이체' (그날 나갔다는 알림에는 잔액이나 '출금되었습니다'가 있어요)
    if (/(?:매월|매달)\s*\d{1,2}\s*일/.test(s) && !RE_DONE.test(s) && !/잔액|잔고|누적|일시불/.test(s)) { res.reason = 'notice'; return res; }
    // 아직 안 받은 돈: '친구가 송금한 5,000원을 아직 받지 않았어요'
    if (/아직\s*(?:받지\s*(?:않|못)|안\s*받)/.test(s) && !/보냈/.test(s)) { res.reason = 'notice'; return res; }
    // 상대가 내 돈을 받았다는 확인: 보낼 때 이미 적었어요
    if (/님(?:이|께서)\s*[\d,]+\s*원[을이]?\s*받았/.test(s)) { res.reason = 'notice'; return res; }
    var noIO = s.replace(/입출금|세입금|미입금/g, '');
    var hasBal = /잔액|잔고|가능\s*액/.test(s);
    var hasBankType = /입금|출금|지급|인출|이체|송금|받았|보냈|냈어요|냈습니다|도착했|납부\s*(?:가|를|을)?\s*(?:완료|되었|됐|했|하였)/.test(noIO);
    var hasCardMark = /승인|일시불|할부|누적|\d\s*개월|카드\s*(?:결제|취소)/.test(s);
    var hasCancel = RE_CANCEL.test(s);
    // 삼성 월렛·카드사 앱 푸시처럼 '승인' 대신 '결제했어요/결제 완료'라고만 쓰는 카드 알림. 'KB국민체크(0000) … 동네분식 사용'도 있어요
    var cardPaid = !hasBankType && /결제\s*(?:완료|승인|했|하였|되었|됐)|[\d,]+\s*원\s*(?:을|이)?\s*(?:결제|사용)|사용\s*(?:완료|했|하셨)|(?:사용|결제)\s*(?:\n|$)|[\d,]+\s*원\s*을?\s*썼|결제\s*-?[\d,]+\s*원(?!\s*(?:이상|이하|시))/.test(s);
    // '나래카페 5,000원 이용하셨습니다'. 한 달 합계를 알려 주는 글('12월 450,000원 이용하셨습니다')은 결제가 아니에요
    if (!hasBankType && /[\d,]+\s*원\s*(?:을|이)?\s*이용\s*(?:하셨|하였|했|되었|됐)/.test(s) && !/\d\s*월(?!\s*\d{1,2}\s*일)|이번|지난|한\s*달|동안|총|합계|까지|실적|평균/.test(s)) cardPaid = true;
    // '승인'이라는 말 없이 칸 이름만 있는 알림톡: '금액: 9,900 / 가맹점: 샘플뮤직'
    if (!hasBankType && RE_KV_MERCHANT.test(s) && /금\s*액\s*[:：]\s*[\d,]+/.test(s)) cardPaid = true;
    var nlPay = /님(?:이|께서|에게|께)\s*[\d,]+\s*원|에서\s*[\d,]+\s*원\s*(?:을|이)?\s*(?:결제|사용)|[\d,]+\s*원\s*(?:을|이)?\s*(?:결제|충전|입금|송금)|충전\s*(?:완료|금액)?\s*[:：]?\s*[\d,]+\s*원(?!\s*(?:이상|이하|하면|시))/.test(s);
    var moved = hasBankType || hasBal || hasCardMark || hasCancel || cardPaid || paidFee;
    // 낱말 없이 부호만 적는 은행 앱 알림: '가짜커피 / -4,500원'
    var sign = /(?:^|\s)([-+])\s*[\d,]+\s*원/.exec(s);
    // 돈이 오간 흔적이 약한데 쿠폰·이벤트·혜택 같은 말이 있으면 광고·안내예요
    var said = /[\d,]+\s*원\s*(?:이|을)?\s*(?:입금|출금|결제|승인|이체|송금)(?!\s*(?:하면|시|하고|하신|할|가능|부탁|바랍|바라|요청|해\s*(?:주|줘)|될|기한|후(?![가-힣])|확인\s*(?:후|되면)|되면|돼야|되어야))|(?:입금|출금|승인|결제)\s*-?[\d,]+\s*원(?!\s*(?:이상|이하|까지|부터|(?:할인|적립|캐시백|페이백)\s*(?:쿠폰|혜택|이벤트|행사|받|권)))|(?:입금|출금|이체|결제|승인)\s*처리\s*(?:되었|됐)|(?:결제|승인|이용)\s*금액\s*[:：]\s*[\d,]+\s*원|에서\s*[\d,]+\s*원[^\n]{0,14}?(?:결제|사용)\s*(?:했|하였)|님(?:에게|께)\s*[\d,]+\s*원[을이]?\s*보냈/.test(s) || RE_DONE.test(s);
    if (RE_ASK.test(s) && !said && !/(?:잔액|잔고|가능\s*액|누적)[^\d\n]{0,8}[\d,]{2,}|일시불/.test(s)) { res.reason = 'notice'; return res; }
    if (RE_PROMO.test(s) && !hasBal && !said && !/누적|일시불|\d{1,2}:\d{2}/.test(s)) { res.reason = 'notice'; return res; }

    var card = findEarliest(CARD_LIST, s), bank = findBank(s), pay = findEarliest(PAY_LIST, s);
    var hint = hintFromApp(opts.app);
    // 삼성 월렛 알림: 카드 이름이 있으면 '승인' 같은 말이 없어도 그 카드 거래예요
    var spay = !!((pay && pay.name === '삼성페이') || (hint && hint.name === '삼성페이'));
    var inst = null, kind = '';
    // 카드 이름 + 번호 + 금액만 있고 '승인'이 없는 문자: '신한카드(1234) 3,000원 출금', 'KB*카드 … 우리동물병원 취소'
    var cardNo = card && /(?:카드|체크)\s*[\(\[]\s*[\d*]{4}\s*[\)\]]/.test(s) && !hasBal;
    if (bank && pay && bank.group !== pay.group && RE_RELAY.test(s) && !/충전|결제|송금|머니/.test(s)) { inst = bank; kind = 'bank'; }   // '신한은행 계좌에서 50,000원이 출금됐어요'(토스)
    else if (bank && hasBal && hasBankType && (!card || bank.index <= card.index || !hasCardMark)) { inst = bank; kind = 'bank'; }
    else if (card && (hasCardMark || hasCancel || cardPaid || spay || cardNo)) { inst = card; kind = 'card'; }
    else if (pay && (nlPay || hasBankType || /결제|충전|사용/.test(s)) && (!bank || pay.index < bank.index)) { inst = pay; kind = 'pay'; }
    else if (bank && (moved)) { inst = bank; kind = 'bank'; }
    else if (pay && (nlPay || hasBankType)) { inst = pay; kind = 'pay'; }
    // 은행·카드사 앱이 보낸 알림은 그 앱의 돈 얘기예요. 글 속의 다른 이름(현대카드·Npay·토스뱅크)은 상대방이에요
    var own = hint && (hint.kind === 'bank' || hint.kind === 'card') ? hint : null;
    if (own && (moved || nlPay || sign) && !(inst && inst.group === own.group) && !(inst && kind === 'card' && own.kind === 'card')) { inst = own; kind = own.kind; }
    if (!inst && (moved || nlPay)) {
      inst = hint || appAsInst(opts.app) || titleAsInst(opts.title);
      if (inst) kind = inst.kind;
    }
    // 삼성 월렛은 '금액 + 가게 이름'만 와요. 카드 이름이 아니면 '신한문구'·'토스트하우스'·'NAVERPAY' 모두 가게예요
    if (hint && hint.name === '삼성페이' && inst && kind !== 'card') { inst = hint; kind = 'pay'; }
    // 페이 앱도 통장 얘기가 아니면 그 앱의 결제예요
    if (hint && hint.kind === 'pay' && kind === 'bank' && !/통장|계좌|잔액|은행|뱅크|증권/.test(s)) { inst = hint; kind = 'pay'; }
    if (inst && inst.index < 0 && kind === 'card' && !hasCardMark && !hasCancel && hasBankType && !(paidFee && RE_UTIL.test(s))) kind = 'bank';
    if (!inst) {
      res.reason = /\d[\d,]*\s*원|잔액|승인|입금|출금/.test(s) ? 'unknown_institution' : 'not_financial';
      return res;
    }

    // 문자·메신저: 글 속의 은행·카드가 '말하는 곳'이 아니라 '낸 수단'일 때는 적지 않아요 (통신사·보험사·쇼핑몰 글, 사람이 쓴 글)
    if (inst.index >= 0 && !hint && RE_MSG_APP.test(opts.app || '') && notSaidBy(s, inst, opts)) { res.reason = 'notice'; return res; }
    // 카드사 앱이 알려 준 머니·포인트 충전: 돈이 나간 알림은 통장이나 카드 쪽에 따로 와요
    if (kind === 'card' && /충전(?:이|을|를)?\s*(?:완료|되었|됐|했|하였)/.test(s) && !/승인|일시불|누적|할부/.test(s)) { res.reason = 'notice'; return res; }
    // 결제와 함께 온 혜택('48원 캐시백'): 금액·방향·이름을 그 토막에서 가져오지 않게 가려요. 혜택만 온 글이면 캐시백은 들어온 돈, 적립·할인은 안 적어요
    var perks = perksOut(s), body = s, perkIn = false;
    if (perks.found) {
      if (/\d[\d,]*[^\S\n]*원|\d{1,3}(?:,\d{3})+/.test(perks.rest.replace(RE_BAL, ' ').replace(RE_CUM, ' ').replace(RE_LIMIT_G, ' ')) || RE_FX.test(perks.rest)) body = perks.rest;
      else if (kind !== 'bank') {
        if (kind === 'card' || !/캐시백|페이백/.test(perks.found)) { res.reason = 'notice'; res.institution = inst.name; return res; }
        perkIn = true;
      }
    }
    if (kind === 'bank' && /(?:캐시백|페이백)\s*(?:금액)?\s*[\d,]+\s*원(?:이|을)?\s*[^\n\d]{0,12}(?:입금|지급)\s*(?:되었|됐|완료)/.test(s)) perkIn = true;   // '캐시백 2,248원이 계좌로 입금되었습니다'
    var st = { text: body, masked: body, perkIn: perkIn };
    // 키-값(알림톡) 형식의 가맹점/상대방은 먼저 따로 집어 둡니다
    var kvMerchant = RE_KV_MERCHANT.exec(s), kvParty = RE_KV_PARTY.exec(s);

    maskAll(st, RE_PHONE_G, 1);
    maskAll(st, RE_MOBILE_G, 1);
    maskAll(st, RE_APPROVAL_G);
    maskAll(st, /(?:자유|수시)?\s*입출금\s*(?:이\s*자유로운)?\s*(?:예금|통장|계좌|알림|내역)?/g);
    maskAll(st, RE_LIMIT_G);
    maskAll(st, RE_BAL_FX_G);
    // '출금가능금액 1,967,000원 잔액 967,000원': 마이너스 한도까지 더한 값 말고 '잔액'이 통장에 든 돈이에요
    var RE_ABLE = /(?:이용|출금|사용)\s*가능\s*(?:금액|잔액|액)\s*(?:이|은|는)?\s*[:：]?\s*-?[\d,]+[^\S\n]*원?/g;
    if (RE_ABLE.test(st.masked) && /잔액\s*[:：]?\s*-?\d/.test(st.masked.replace(RE_ABLE, ' '))) maskAll(st, RE_ABLE);
    var balM = take(st, RE_BAL);
    var cumM = take(st, RE_CUM);
    var dt = takeDate(st, opts.now, opts.live);
    var fxM = take(st, RE_FX);
    var instM = take(st, RE_INST);
    var acct = takeAccount(st);
    if (kind === 'bank') {
      // 종류와 금액 위에 따로 적힌 통장 주인 '홍길동(0236)'은 상대방이 아니에요
      var owner = /(?:^|\n)([^\S\n]*[가-힣]{2,4}\s*\(\d{3,4}\)[^\S\n]*)\n(?=[\s\S]*(?:입금|출금)\s*-?[\d,]+)/.exec(body);
      if (owner) { var ownAt = owner.index + owner[0].indexOf(owner[1]); maskRange(st, ownAt, ownAt + owner[1].length); }
    }
    if (kind === 'bank' && /^\d{4}$/.test(acct.label) && /카드\s*(?:결제|취소|승인)|카드\s*[\(\[]\s*\d{4}/.test(s)) acct = { id: '', label: '' };
    if (inst.index >= 0) {
      // 기관 이름 바로 뒤의 '은행/카드/뱅크' 같은 꼬리말까지 함께 가립니다
      // ('토스페이'처럼 뒤에 '페이'가 붙은 것도. '토스 페이스샵'의 '페이'는 가게 이름이라 두어요)
      var tail = /^\s*(?:(?:기업)?\s*(?:은행|카드|뱅크|증권|금고)|페이(?=에서|[^가-힣]|$))/.exec(st.masked.slice(inst.index + inst.len));
      var instEnd = inst.index + inst.len + (tail ? tail[0].length : 0);
      maskRange(st, inst.index, instEnd);
      // 카드 이름에 이어진 상품 이름: '현대카드 ZERO 승인', '현대카드Z ontact 승인'
      var prod = kind === 'card' && /^[^\S\n]*[A-Za-z][A-Za-z0-9 ]{0,20}?(?=\s*(?:해외\s*)?승인)/.exec(st.masked.slice(instEnd));
      if (prod) maskRange(st, instEnd, instEnd + prod[0].length);
    }
    if (kind === 'card') {
      // '홍*동 롯데1*2*'처럼 뒤쪽에 다시 나온 카드 이름+번호, 카드 주인 이름
      maskAll(st, /(?:카드\s*)?(?:신한|삼성|현대|국민|롯데|하나|우리|농협|NH|BC|비씨)\s*(?:법인|가족|개인|체크)?\s*(?:카드)?\s*[\(]?(?:\d[\d*]{3}|\*[\d*]{3})[\)]?(?![\d,]|\s*원)/g);
      maskAll(st, RE_OWNER_LINE_G);
    }
    if (spay) maskAll(st, /삼성\s*(?:페이|월렛)|samsung\s*(?:pay|wallet)/gi);
    maskAll(st, RE_POINTS_G);
    maskAll(st, RE_MASKNAME_G);
    maskAll(st, RE_KV_LABEL_G);
    maskAll(st, RE_FIRST_AMT_G, 1);
    maskAll(st, /이용\s*건(?:\s*\d{1,2}\s*월\s*\d{1,2}\s*일)?(?![가-힣])/g);                 // '01월28일 이용건 02월02일 취소완료'
    maskTypeWords(st);

    // ---- 금액 ----
    var amount = takeAmount(st);
    maskAll(st, /-?[\d,]+\s*원(?!샵|숍|마켓|마트|스토어)/g);   // '1000원샵'은 가게 이름

    var warnings = [];
    var fx = null;
    if (fxM) {
      var cur = fxM[1] || fxM[4] || fxM[5] || '';
      cur = FX_ALIAS[cur] || FX_ALIAS[cur.toUpperCase()] || cur.toUpperCase();
      var val = toNum(fxM[2] || fxM[3] || fxM[6]);
      var rates = opts.rates || {};
      var rate = Number(rates[cur]) || FX_DEFAULT[cur] || 0;
      fx = { currency: cur, value: val, rate: rate };
      if (amount === null && val && rate) { amount = Math.round(val * rate); warnings.push('fx'); }
    }
    if (amount === null) { res.reason = (fx && !fx.rate) || RE_FX_ANY.test(s) ? 'no_rate' : 'no_amount'; res.institution = inst.name; return res; }

    // ---- 방향 ----
    var d;
    if (kind === 'card') d = { dir: hasCancel ? 'in' : 'out', cancel: hasCancel };
    else if (perkIn) d = { dir: 'in' };
    else {
      d = direction(body, kind) || (sign ? { dir: sign[1] === '-' ? 'out' : 'in' } : kvMerchant || body !== s ? { dir: 'out' } : null);
      if (d && kind === 'pay' && d.dir === 'in' && !d.cancel && !d.topup && st.paid) d = { dir: 'out' };
    }
    if (!d) { res.reason = 'no_direction'; res.institution = inst.name; return res; }

    // ---- 가맹점 / 상대방 ----
    var merchant = '';
    if (kvMerchant) merchant = cleanName(kvMerchant[1]);
    if (perkIn && kind === 'bank') merchant = '캐시백';
    var kvBare = !merchant && kind === 'card' && /(?:손님명|거래\s*(?:시간|구분|종류)|승인\s*(?:시간|일시))\s/.test(s) && RE_KV_BARE.exec(s);
    if (kvBare) merchant = cleanName(kvBare[1]);
    if (!merchant && kvParty) merchant = cleanName(kvParty[1]);
    var kvLine = !merchant && kind === 'bank' && hasBal && RE_KV_LINE.exec(s);
    if (kvLine && goodChunk(cleanName(kvLine[1]), inst) && !/(?:니다|어요|세요|확인|안내)$/.test(kvLine[1])) merchant = cleanName(kvLine[1]);
    // 토스 '66,400원 결제 완료' 아래 줄은 '낸 수단 ・ 가게(일시불)' 차례예요
    var paidBy = !merchant && kind === 'pay' && inst.group === '토스' && /결제\s*완료/.test(s) && /(?:^|\n)[^\S\n]*[^\n·・•|\d][^\n·・•|]{0,29}?\s*[·・•]\s*([^\n·・•|]+)/.exec(body);
    if (paidBy && !/카드|뱅크|머니|통장|체크|일시불\s*$|\d\s*원/.test(paidBy[1]) && goodChunk(cleanName(paidBy[1].replace(RE_INST, ' ')), inst)) merchant = cleanName(paidBy[1].replace(RE_INST, ' '));
    if (!merchant) merchant = partyFromSentence(body, d.dir, inst);
    if (!merchant) merchant = partyFromChunks(st, inst, kind, dt, normalize(opts.title));
    if (kind === 'bank') {
      // 국민은행 문자: 이름에 종류가 붙어 온 줄 '나래카페출금'(종류가 따로 적혀 있으면 이름 그대로예요)
      var glued = inst.name === 'KB국민' && hasBal && !typedDir(body) && !/결제|승인/.test(s) && new RegExp('^(.*[가-힣A-Za-z0-9)])\\s?' + (d.dir === 'in' ? '입금' : '출금') + '$').exec(merchant);
      if (glued && !/^(?:현금|타행|당행|대체|창구|ATM|CD|무통장|계좌)$/.test(glued[1])) merchant = glued[1];
      // 이름이 가려져 온 상대방: '입금 50,000원 홍*동 … 잔액' ('홍*동님'은 통장 주인이에요)
      var hid = !merchant && /(?:^|[\s\]])([가-힣]\*{1,2}[가-힣]?|[가-힣]{2}\*)(?=\s|$)(?!\s*(?:고객|회원)?\s*님)/.exec(s);
      if (hid && (inst.name === 'KB국민' || hid.index > st.at)) merchant = hid[1];     // 금액 앞의 가려진 이름은 통장 주인일 때가 많아요(국민은행만 상대방이 앞에 와요)
      // 현금인출기에서 찾은 돈: 상대방 이름이 없으니 무엇인지라도 적어 둬요
      var atm = !merchant && d.dir === 'out' && /(?:^|[\s\])|])((?:ATM|CD|현금|스마트)\s?(?:출금|인출|지급|현금)|[가-힣]{2,6}ATM)(?=[\s|]|$)/i.exec(body);
      if (atm) merchant = atm[1];
    }

    var relay = !!(hint && hint.kind === 'pay' && hint.name !== '삼성페이' && kind !== 'pay' && hint.group !== inst.group);
    if (relay && (merchant === hint.name || merchant === hint.group)) merchant = '';          // 알려 준 앱의 이름이지 상대방이 아니에요
    if (!dt.fromMsg && !balM && !cumM && !d.cancel && isSumUp(s, merchant)) { res.reason = 'notice'; res.institution = inst.name; return res; }
    // 인터넷은행 카드는 '체크'라고 안 적어도 체크카드예요(신용카드로 보면 빚으로 쌓여요)
    var check = /체크|SOL\s*트래블/.test(s) || (kind === 'card' && /^(?:카카오|토스|케이)뱅크카드$/.test(inst.name) && !/신용/.test(s));
    var installment = '';
    if (instM) installment = instM[1] === '일시불' ? '일시불' : (Number(instM[2] || instM[3]) + '개월');
    if (kind === 'card' && !installment && d.dir === 'out') installment = '일시불';
    if (!dt.fromMsg) warnings.push('no_date');
    if (!merchant) warnings.push('no_merchant');

    return {
      ok: true,
      kind: kind,
      institution: inst.name,
      group: inst.group,
      dir: d.dir,
      cancel: !!d.cancel,
      topup: !!d.topup,
      check: check,
      amount: amount,
      balance: balM ? toNum(balM[1]) : null,
      cumulative: cumM ? toNum(cumM[1]) : null,
      merchant: merchant,
      accountId: acct.id,
      accountLabel: acct.label,
      date: dt.date,
      dateFromMsg: dt.fromMsg,
      installment: installment,
      relay: relay,   // 다른 회사 거래를 모아 알려 주는 앱(토스 등)이 전한 글
      fx: fx,
      warnings: warnings,
      raw: raw
    };
  }

  MT.parse = parse;
  /** 인증번호 같은 글인지(이런 글은 어디에도 남기지 않아요) */
  MT.looksOtp = function (s) { return RE_OTP.test(String(s || '')); };
  MT.normalizeText = normalize;
  MT.time = { kst: kst, fmt: fmt, now: fmtNow, toMs: toMs, fromMs: fromMs, pad: pad };
  MT.institutions = { cards: CARD_LIST, banks: BANK_LIST, pays: PAY_LIST, byName: byName };
  MT.FX_DEFAULT = FX_DEFAULT;
})(MT);

;
/*
 * 실시간 가계부 — 자동 분류
 * 순서: 내가 정한 규칙 → 카드값/저축/내 계좌 이체 → 기본 가맹점 사전 → 짐작(사람 이름 송금 등)
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  // 구분: 지출 / 수입 / 이체(내 돈이 자리만 옮긴 것 — 수입·지출 합계에서 빠집니다)
  var CATEGORIES = [
    ['식비', '지출'], ['카페·간식', '지출'], ['마트·편의점', '지출'], ['쇼핑', '지출'], ['교통', '지출'],
    ['자동차', '지출'], ['주거·통신', '지출'], ['구독', '지출'], ['의료·건강', '지출'], ['문화·여가', '지출'],
    ['여행·숙박', '지출'], ['교육', '지출'], ['경조사·선물', '지출'], ['세금·보험', '지출'], ['송금', '지출'],
    ['미분류', '지출'],
    ['급여', '수입'], ['부수입', '수입'], ['이자·배당', '수입'], ['환급·캐시백', '수입'], ['기타수입', '수입'],
    ['내계좌이체', '이체'], ['카드대금', '이체'], ['저축·투자', '이체']
  ].map(function (c, i) { return { name: c[0], type: c[1], budget: 0, order: i + 1 }; });

  // 기본 가맹점 사전 (쉼표로 구분). 긴 낱말이 먼저 이깁니다: '쿠팡이츠'(식비) > '쿠팡'(쇼핑)
  var DICT = {
    '식비': '식당,김밥,분식,떡볶이,국밥,순대,해장,찌개,백반,한식,중식,중국집,짜장,짬뽕,반점,일식,초밥,스시,라멘,돈까스,돈카츠,우동,' +
      '양식,파스타,피자,치킨,버거,햄버거,맥도날드,버거킹,롯데리아,맘스터치,KFC,서브웨이,쉐이크쉑,고기,갈비,삼겹,곱창,막창,족발,보쌈,' +
      '닭갈비,샤브,뷔페,냉면,칼국수,만두,쌀국수,포케,샐러드,도시락,한솥,본죽,배달의민족,요기요,쿠팡이츠,땡겨요,아웃백,빕스,애슐리,' +
      '교촌,BHC,BBQ,굽네,처갓집,네네치킨,호식이,푸라닭,도미노,피자헛,파파존스,횟집,수산,이자카야,포차,주점,호프,술집,와인바,키친,' +
      '삼계탕,설렁탕,곰탕,감자탕,부대찌개,마라탕,훠궈,타코,브런치,덮밥,한우,오리,식육,가든,푸드코트,구내식당,명동교자,홍콩반점,김가네',
    '카페·간식': '스타벅스,투썸,이디야,메가커피,메가MGC,컴포즈,빽다방,폴바셋,할리스,커피빈,파스쿠찌,엔제리너스,탐앤탐스,매머드,더벤티,' +
      '텐퍼센트,카페,커피,COFFEE,CAFE,블루보틀,테라로사,공차,쥬씨,스무디,배스킨,베스킨,던킨,크리스피,파리바게뜨,파리바게트,뚜레쥬르,' +
      '베이커리,제과,브레드,디저트,케이크,마카롱,와플,설빙,아이스크림,요거트,탕후루,도넛,노티드,성심당',
    '마트·편의점': 'GS25,CU,세븐일레븐,7-ELEVEN,이마트24,미니스톱,이마트,홈플러스,롯데마트,코스트코,트레이더스,하나로마트,노브랜드,' +
      '킴스클럽,식자재,마트,슈퍼,정육점,반찬,다이소,롯데슈퍼,GS더프레시,컬리,오아시스마켓',
    '쇼핑': '쿠팡,11번가,G마켓,지마켓,옥션,SSG,신세계,롯데온,백화점,아울렛,무신사,29CM,W컨셉,지그재그,에이블리,브랜디,올리브영,' +
      '시코르,세포라,유니클로,ZARA,자라,H&M,탑텐,스파오,나이키,아디다스,뉴발란스,오늘의집,이케아,IKEA,한샘,알리익스프레스,테무,TEMU,' +
      'AMAZON,아마존,네이버페이,스마트스토어,카카오페이,토스페이,티몬,위메프,하이마트,전자랜드,애플스토어,다이슨,아트박스,화장품,' +
      '이니스프리,의류,신발,안경',
    '교통': '택시,카카오T,카카오택시,우티,UT,타다,티머니,T-MONEY,캐시비,지하철,버스,고속버스,시외버스,코레일,KTX,SRT,철도,' +
      '공항철도,따릉이,킥보드,지쿠터,일레클,터미널,교통카드,후불교통',
    '자동차': '주유,칼텍스,SK에너지,S-OIL,에쓰오일,오일뱅크,알뜰주유,충전소,LPG,전기차충전,주차,파킹,PARKING,하이패스,톨게이트,' +
      '도로공사,세차,정비,타이어,카센터,쏘카,그린카,렌트카,렌터카,슈퍼차저,오토큐,블루핸즈',
    '주거·통신': '관리비,월세,임대료,전기요금,한국전력,한전,도시가스,가스요금,수도요금,상하수도,SKT,SK텔레콤,KT,LGU+,LG유플러스,' +
      '유플러스,알뜰폰,헬로모바일,통신요금,통신비,인터넷,브로드밴드,휴대폰,이사,세탁,런드리',
    '구독': '넷플릭스,NETFLIX,피클플러스,클플러스,유튜브,YOUTUBE,구글플레이,GOOGLE,APPLE.COM,아이클라우드,ICLOUD,멜론,지니뮤직,벅스,FLO,스포티파이,' +
      'SPOTIFY,디즈니,DISNEY,티빙,TVING,웨이브,WAVVE,쿠팡플레이,왓챠,WATCHA,라프텔,밀리의서재,리디,윌라,노션,NOTION,OPENAI,' +
      'CHATGPT,ANTHROPIC,CLAUDE,MICROSOFT,어도비,ADOBE,네이버플러스,멤버십,정기결제',
    '의료·건강': '병원,의원,내과,외과,정형외과,피부과,안과,이비인후과,치과,한의원,소아과,산부인과,비뇨기과,클리닉,메디,약국,' +
      '헬스,피트니스,필라테스,요가,크로스핏,수영장,검진,한약',
    '문화·여가': 'CGV,메가박스,롯데시네마,영화,공연,티켓,뮤지컬,전시,미술관,박물관,노래방,코인노래,PC방,피시방,볼링,당구,' +
      '스크린골프,골프,클라이밍,방탈출,보드게임,만화카페,STEAM,닌텐도,NINTENDO,PLAYSTATION,게임,에버랜드,롯데월드,캠핑,낚시',
    '여행·숙박': '호텔,HOTEL,모텔,펜션,리조트,게스트하우스,에어비앤비,AIRBNB,야놀자,여기어때,아고다,AGODA,부킹닷컴,BOOKING,' +
      '익스피디아,트립닷컴,호텔스닷컴,대한항공,아시아나,제주항공,진에어,티웨이,에어부산,항공,면세점,하나투어,모두투어,여행,' +
      '마이리얼트립,KLOOK',
    '교육': '학원,교습,과외,학습지,교육,아카데미,스쿨,대학교,등록금,교보문고,영풍문고,알라딘,예스24,YES24,서점,문고,도서,' +
      '클래스101,인프런,패스트캠퍼스,UDEMY,토익,응시료,자격증',
    '경조사·선물': '축의,조의,부의,경조,꽃집,플라워,화원,선물하기,기프트,상품권',
    '세금·보험': '보험,생명,화재,손해보험,국민연금,건강보험,국민건강,세금,국세,지방세,재산세,자동차세,주민세,과태료,범칙금,' +
      '수수료,연회비,대출이자',
    '급여': '급여,월급,상여,봉급,급료,SALARY,임금,성과급,보너스',
    '이자·배당': '이자,결산,배당,분배금',
    '환급·캐시백': '환급,캐시백,환불,리워드,페이백,연말정산',
    '부수입': '강의료,원고료,용역,사례비,당근,번개장터,중고나라,판매대금'
  };
  var INCOME_CATS = { '급여': 1, '이자·배당': 1, '환급·캐시백': 1, '부수입': 1 };

  var CARD_BILL = /신한\s*카드|삼성\s*카드|현대\s*카드|KB\s*카드|국민\s*카드|롯데\s*카드|하나\s*카드|우리\s*카드|NH\s*카드|농협\s*카드|BC\s*카드|비씨\s*카드|씨티\s*카드|(?:IBK|기업|SC\s*제일|제일|iM\s*뱅크|iM|DGB|대구|부산|BNK|경남|광주|전북|제주|수협|우체국|새마을(?:금고)?|MG|신협|카카오뱅크|토스뱅크|케이뱅크)\s*(?:은행|기업)?\s*카드|카드\s*대금|카드\s*결제|카드값/i;
  // '우리동네키움센터'의 키움, 'VISA해외'의 ISA 처럼 다른 낱말의 한가운데나 뒤에 다른 말이 붙은 것은 빼요
  var KIWOOM = '(?:^|[^가-힣])키움(?!센터|학원|교실|교육|어린이|유치원|도서|놀이|약국|의원|식당|마트|히어로즈|예스24|스퀘어)', ENG = '(?:^|[^A-Za-z])(?:';
  var MOVE = /세이프\s*박스|저금통|플러스\s*박스|챌린지\s*박스|나눠\s*모으기|모임\s*통장|파킹\s*통장|(?:카카오페이|네이버페이|토스머니|페이코|쿠페이머니|당근머니)\s*(?:머니)?\s*(?:자동)?\s*충전/;
  var INVEST = new RegExp('증권(?!플러스)|' + KIWOOM + '|미래에셋(?!생명|화재|보험)|적금|정기예금|청약|펀드|' + ENG + 'CMA|ISA|IRP)(?![A-Za-z])|연금저축|업비트|빗썸(?!라운지)|코인원|두나무|코빗|고팍스|(?:한국|신한|유진|한화|NH|DB금융|IBK|하이|교보|현대차)투자$');
  var INVEST_IN = new RegExp('증권(?!플러스)|' + KIWOOM + '|미래에셋(?!생명|화재|보험)|적금|예금\\s*(?:만기|해지)|정기예금|청약|펀드|' + ENG + 'CMA|ISA|IRP)(?![A-Za-z])|업비트|빗썸|코인원|두나무|코빗|고팍스');
  var PAY_HEAD = /^(?:네이버페이|카카오페이|토스페이|페이코|스마일페이|ssg페이|쿠페이|naver\s*pay|npay|kakao\s*pay|toss\s*pay|payco)[_\-:·]*/;

  // 법인 이름 → 알아보기 쉬운 이름
  var ALIASES = [
    [/^(?:\(주\)\s*)?우아한\s*형제들.*$/, '배달의민족'],
    [/^(?:\(주\)\s*)?위대한\s*상상.*$/, '요기요'],
    [/^(?:\(주\)\s*)?카카오\s*모빌리티.*$/, '카카오T'],
    [/^쿠팡\s*\(?주\)?$|^coupang$/i, '쿠팡'],
    [/^스타벅스\s*코리아$/, '스타벅스'],
    [/^NETFLIX(?:\.COM)?$/i, '넷플릭스'],
    [/^(?:GOOGLE\s*\*\s*)?YOUTUBE.*$/i, '유튜브'],
    [/^NAVER\s*PAY$|^NPAY$/i, '네이버페이'],
    [/^지에스\s*25/, 'GS25'],
    [/^씨유/, 'CU']
  ];

  function squash(s) { return String(s || '').toLowerCase().replace(/\s+/g, '').replace(/\(주\)|㈜|주식회사/g, ''); }
  function alias(m) {
    var s = String(m || '').trim();
    for (var i = 0; i < ALIASES.length; i++) if (ALIASES[i][0].test(s)) return ALIASES[i][1];
    return s;
  }
  // 짧은 영문 낱말(KT, CU, UT...)은 다른 영문 낱말 안에 들어 있으면 안 맞춘 것으로 봅니다 (KTX ≠ KT)
  function hit(textSq, kw) {
    var k = squash(kw);
    if (!k) return false;
    var idx = textSq.indexOf(k);
    if (idx < 0) return false;
    if (/^[a-z0-9+&.\-]{1,3}$/.test(k)) {
      while (idx >= 0) {
        var before = textSq.charAt(idx - 1), after = textSq.charAt(idx + k.length);
        if (!/[a-z]/.test(before) && !/[a-z]/.test(after)) return true;
        idx = textSq.indexOf(k, idx + 1);
      }
      return false;
    }
    return true;
  }

  var DEFAULT_RULES = [];
  Object.keys(DICT).forEach(function (cat) {
    DICT[cat].split(',').forEach(function (k) {
      k = k.trim();
      if (k) DEFAULT_RULES.push({ keyword: k, category: cat, dir: INCOME_CATS[cat] ? 'in' : 'out', len: squash(k).length });
    });
  });
  DEFAULT_RULES.sort(function (a, b) { return b.len - a.len; });

  function bestRule(rules, textSq, dir) {
    var best = null, bestLen = 0;
    for (var i = 0; i < rules.length; i++) {
      var r = rules[i];
      if (!r || !r.keyword) continue;
      if (r.dir && r.dir !== 'any' && r.dir !== dir) continue;
      var len = squash(r.keyword).length;
      if (len > bestLen && hit(textSq, r.keyword)) { best = r; bestLen = len; }
    }
    return best;
  }

  function typeOf(name, cats) {
    var list = cats && cats.length ? cats : CATEGORIES;
    for (var i = 0; i < list.length; i++) if (list[i].name === name) return list[i].type;
    for (var j = 0; j < CATEGORIES.length; j++) if (CATEGORIES[j].name === name) return CATEGORIES[j].type;
    return '지출';
  }
  function out(cat, ctx, reason) { return { category: cat, type: typeOf(cat, ctx.categories), reason: reason }; }

  /**
   * 분류하기. p: 파서 결과(또는 비슷한 모양), ctx: { rules: [사용자 규칙], categories, myName }
   * 돌려줌: { category, type, reason }
   */
  function classify(p, ctx) {
    ctx = ctx || {};
    var merchant = alias(p.merchant);
    var m = squash(merchant);
    var dir = p.dir;
    var kind = p.kind;
    var refund = dir === 'in' && (p.cancel || /환불|취소/.test(p.raw || ''));

    if (p.topup) return out('내계좌이체', ctx, 'topup');

    // 1) 내가 정한 규칙이 가장 먼저
    if (m && ctx.rules && ctx.rules.length) {
      var ur = bestRule(ctx.rules, m, refund ? 'out' : dir);
      if (ur) return out(ur.category, ctx, 'user');
    }
    // 2) 카드값·저축·내 계좌
    if (kind !== 'card' && dir === 'out' && CARD_BILL.test(merchant)) return out('카드대금', ctx, 'cardbill');
    if (kind !== 'card' && dir === 'in' && CARD_BILL.test(merchant) && !(ctx && ctx.noCredit) && !/캐시백|포인트|환급|이벤트|리워드/.test(merchant)) return out('카드대금', ctx, 'cardback');
    if (kind !== 'card' && /트래블\s*월렛|트래블[가-힣A-Za-z]{0,3}\s*(?:환전|충전)|외화\s*(?:예금|통장)|세이프박스|저금통|플러스박스|나눠\s*모으기|대출\s*(?:실행|금)|(?:단기|장기)\s*카드\s*대출|현금\s*서비스|카드론|비상금대출/.test(merchant) && !/이자/.test(merchant)) return out('내계좌이체', ctx, 'own');
    // 페이 머니에 채워 넣은 돈은 쓴 돈이 아니에요(그 페이로 쓴 것은 따로 알림이 와요). 이름에 '충전'이 있을 때만 — '카카오페이'만 있으면 계좌로 바로 낸 가게 결제일 수 있어요
    if (kind !== 'card' && dir === 'out' && /(?:카카오\s*페이|네이버\s*(?:페이|파이낸셜)|토스(?:\s*페이)?(?:\s*머니)?|페이코|쿠페이)[^\n]{0,6}충전/.test(merchant)) return out('내계좌이체', ctx, 'own');
    if (kind !== 'card' && dir === 'in' && MT.RE_SAVE_END.test(merchant)) return out('저축·투자', ctx, 'invest');
    if (kind !== 'card' && MOVE.test(merchant)) return out('내계좌이체', ctx, 'move');
    if (kind !== 'card' && dir === 'in' && !refund && (/^대출\s*(?:실행|금)/.test(merchant) || /보증금\s*반환/.test(merchant))) return out('내계좌이체', ctx, 'loan');
    if (kind !== 'card' && dir === 'out' && INVEST.test(merchant)) return out('저축·투자', ctx, 'invest');
    if (kind !== 'card' && dir === 'in' && /공모주?|청약|증거금/.test(merchant)) return out('저축·투자', ctx, 'invest');
    if (kind !== 'card' && dir === 'in' && INVEST_IN.test(merchant)) return out('저축·투자', ctx, 'invest');
    // 증권사가 '은행이체 입금 1,000,000원'·'이체출금'이라고 알려 주면 내 돈이 자리만 옮긴 것이에요(배당금·이자·이벤트로 들어온 것은 수입)
    if (kind === 'bank' && /증권/.test(p.institution || '') && !/배당|분배|이자|이용료|이벤트|리워드|캐시백|환급|수수료|세금/.test((p.merchant || '') + ' ' + (p.raw || ''))) return out('저축·투자', ctx, 'invest');
    var me = squash(ctx.myName);
    if (me && kind !== 'card' && m === me) return out('내계좌이체', ctx, 'myname');

    // 3) 들어온 돈
    if (dir === 'in' && !refund) {
      var ir = bestRule(DEFAULT_RULES, m, 'in');
      if (ir) return out(ir.category, ctx, 'dict');
      return out('기타수입', ctx, 'default');
    }
    // 4) 나간 돈(또는 환불)
    // '네이버페이_주식회사쏘카'처럼 페이 뒤에 진짜 가게가 붙어 있으면 그 가게로 먼저 분류해요
    var shop = m.replace(PAY_HEAD, '');
    if (/(?:병원|의료원|의원|치과|약국)$/.test(m)) return out('의료·건강', ctx, 'dict');   // '서울대학교병원'·'고속터미널약국': 끝말이 무엇을 하는 곳인지 알려 줘요
    if (/^(?:cu(?![a-z])|gs25|세븐일레븐|이마트24|미니스톱)/.test(m)) return out('마트·편의점', ctx, 'dict');   // 'CU서울대학교점': 뒤는 지점 이름이에요
    var r = shop && shop !== m ? bestRule(DEFAULT_RULES, shop, 'out') : null;
    if (!r) r = m ? bestRule(DEFAULT_RULES, m, 'out') : null;
    if (r) return out(r.category, ctx, 'dict');
    // 짧은 한글 이름은 사람에게 보낸 돈으로 봐요. '결제'·'체크카드'라고 적힌 글이면 처음 보는 가게예요
    var shopping = (/결제|체크\s*(?:카드|승인)/.test(p.raw || '') && !/송금|보냈|이체/.test(p.raw || '')) || /현금|인출|출금/.test(merchant);
    if (kind !== 'card' && !shopping && /^[가-힣]{2,4}$/.test(merchant)) return out('송금', ctx, 'person');
    return out('미분류', ctx, 'default');
  }

  /** 가게 이름에 맞는 기본 사전 낱말(나간 돈 기준): { keyword, category } 또는 null — 같은 가게를 묶을 때 써요 */
  function dictRule(merchant) {
    var m = squash(alias(merchant)), shop = m.replace(PAY_HEAD, '');
    var r = shop && shop !== m ? bestRule(DEFAULT_RULES, shop, 'out') : null;
    if (!r) r = m ? bestRule(DEFAULT_RULES, m, 'out') : null;
    return r ? { keyword: r.keyword, category: r.category } : null;
  }

  MT.CATEGORIES = CATEGORIES;
  MT.DEFAULT_RULES = DEFAULT_RULES;
  // 적금·예금이 끝나 통장으로 들어온 돈('적금만기해지', '예금해지', '만기해지'). 보험 만기·해지는 아니에요
  MT.RE_SAVE_END = /(?:적금|예금|부금)[^\n]{0,10}(?:만기|해지)|(?:만기|해지)[^\n]{0,6}(?:적금|예금|부금)|^\s*만기\s*해지\s*$/;
  MT.dictRule = dictRule;
  /** 가게 이름에 규칙 낱말이 들어 있는지(분류할 때와 똑같은 잣대: 'KTX' 에는 'KT' 가 없어요) */
  MT.hasWord = function (text, keyword) { return hit(squash(text), keyword); };
  MT.classify = classify;
  MT.alias = alias;
  MT.squash = squash;
  MT.categoryType = typeOf;
})(MT);

;
/*
 * 실시간 가계부 — 장부 엔진
 * 알림 하나가 들어오면: 계좌 찾기(없으면 자동 생성) → 분류 → 중복 확인 → 잔액 갱신
 * → 카드값이면 카드 미결제액 줄이기 → 내 계좌끼리 옮긴 돈이면 짝 맞추기
 * 화면에 쓰는 합계(이번 달 수입·지출, 분류별, 날짜별, 순자산)도 여기서 계산합니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';
  var T = MT.time;

  var LIABILITY = { '신용카드': 1, '대출': 1 };
  var KINDS = ['입출금', '예적금', '투자', '페이', '현금', '부동산', '기타자산', '신용카드', '대출', '체크카드'];
  var CARD_CO = {
    '신한카드': /신한/, '삼성카드': /삼성/, '현대카드': /현대/, 'KB국민카드': /KB|국민/i, '롯데카드': /롯데/,
    '하나카드': /하나/, '우리카드': /우리/, 'NH농협카드': /NH|농협/i, 'BC카드': /BC|비씨/i, 'IBK카드': /IBK|기업/,
    '씨티카드': /씨티/, 'SC제일카드': /SC|제일/i, 'iM뱅크카드': /iM|대구/i, '부산은행카드': /부산/, '경남은행카드': /경남/, '광주은행카드': /광주/, '전북은행카드': /전북/,
    '제주은행카드': /제주/, '수협카드': /수협/, '우체국카드': /우체국/, '새마을금고카드': /새마을|MG/i, '신협카드': /신협/,
    '카카오뱅크카드': /카카오/, '토스뱅크카드': /토스/, '케이뱅크카드': /케이뱅크|K\s*뱅크/i
  };

  function round(n) { return Math.round(Number(n) || 0); }
  // 거래 번호의 꼬리: 아무 글자 넷 + 차례 번호 둘. 캡처 한 번에 수백 줄을 넣어도 같은 번호가 나오지 않게 차례 번호를 붙여요
  var idSeq = Math.floor(Math.random() * 1296);
  function idTail() {
    idSeq = (idSeq + 1) % 1296;
    return ('0000' + Math.floor(Math.random() * 1679616).toString(36)).slice(-4) + ('0' + idSeq.toString(36)).slice(-2);
  }
  function newId(prefix, now) {
    var p = T.kst(now || new Date());
    return prefix + p.y + T.pad(p.m) + T.pad(p.d) + T.pad(p.h) + T.pad(p.mi) + T.pad(p.s) + idTail();
  }
  function groupOf(inst) {
    var b = MT.institutions.byName(inst);
    return b ? b.group : String(inst || '');
  }
  function maxDate(a, b) { return !a ? b : (!b ? a : (a > b ? a : b)); }

  function accountKindFor(p) {
    if (p.kind === 'card') return p.check ? '체크카드' : '신용카드';
    if (p.kind === 'pay') return '페이';
    if (/증권/.test(p.institution || '')) return '투자';
    return '입출금';
  }
  function keyFor(p) { return (p.institution || '') + '|' + (p.accountId || ''); }
  function hasNumberKey(a) { return (a.keys || []).some(function (k) { return !!String(k).split('|')[1]; }); }

  // ---- 가려진 계좌번호 ----
  // 알림은 계좌번호를 가려서 와요. KB는 123456**456 처럼 앞 여섯과 뒤 세 자리만 보여서, 우리가 적어 둔 끝자리 '6456'의 6은 앞부분의 숫자예요.
  // 은행 화면에 나오는 온 번호 123456-04-123456 의 끝 네 자리는 3456 이라, 숫자만 견주면 같은 통장이 두 개가 돼요
  var MASK = { 'KB국민': [6, 3], '새마을금고': [6, 1], '씨티': [3, 3] }; // 문자에서 보이는 앞·뒤 자릿수
  function digits(s) { return String(s === null || s === undefined ? '' : s).replace(/\D/g, ''); }
  /** 적어 둔 끝자리 id 가 번호 no(화면의 온 번호 '123456-04-123456', 알림의 가린 번호 '123456**456')의 계좌일 수 있는지 */
  function sameNo(id, no) {
    id = digits(id); no = String(no || '');
    var d = digits(no), hidden = /[*xX●•]/.test(no), n = Math.min(id.length, d.length, 4), s, p, seen;
    if (n < 3) return false;
    if (id.slice(-n) === d.slice(-n)) return true;
    if (id.length !== 4 || (!hidden && d.length < 10)) return false;
    var tail = hidden ? digits((/[\d-]*$/.exec(no) || [''])[0]) : d, head = hidden ? digits((/^[\d-]*/.exec(no) || [''])[0]) : d;
    if (hidden && tail.length === 3 && id.slice(-3) === tail) return true;       // 넷째 자리는 가려져서 견줄 수 없어요
    for (s = 3; s > (hidden ? 2 : 0); s--) {                                      // 보이는 뒤 s자리 + 앞부분의 마지막 (4−s)자리로 적힌 끝자리인지
      if (tail.length < s || id.slice(-s) !== tail.slice(-s)) continue;
      for (p = 3; p <= 6; p++) { seen = head.slice(0, p); if (seen.length === p && (hidden || p + s < d.length) && seen.slice(s - 4) === id.slice(0, 4 - s)) return true; }
    }
    return false;
  }
  /** 온 계좌번호를 알 때 계좌에 적어 둘 끝자리들: 진짜 끝 네 자리와, 그 은행의 문자에서 읽히는 끝자리 */
  function noKeys(inst, no) {
    var d = digits(no), m = MASK[inst], out = d.length >= 3 ? [inst + '|' + d.slice(-4)] : [];
    if (m && d.length >= 10 && !/[^\d\s-]/.test(String(no))) { var k = inst + '|' + d.slice(m[0] - 4 + m[1], m[0]) + d.slice(-m[1]); if (out.indexOf(k) < 0) out.push(k); }
    return out;
  }

  /** 카드 번호: 문자에는 '1*3*' 처럼 첫째·셋째 자리만 보이고(적어 둔 번호 '13') 앱 알림에는 '1234' 가 다 보여요. 둘이 들어맞는지 */
  function maskFit(a, b) {
    a = digits(a); b = digits(b);
    if (a.length === 4) { var c = a; a = b; b = c; }
    return a.length === 2 && b.length === 4 && a.charAt(0) === b.charAt(0) && a.charAt(1) === b.charAt(2);
  }
  function byBalance(list, p) {
    if (p.balance == null || !(p.amount > 0)) return null;
    var now = round(p.balance), was = now - (p.dir === 'in' ? 1 : -1) * round(p.amount);
    var hit = list.filter(function (x) { return round(x.balance) === was; });
    if (!hit.length) hit = list.filter(function (x) { return round(x.balance) === now; });                              // 같은 거래가 다른 알림으로 먼저 들어온 뒤
    return hit.length === 1 ? hit[0] : null;
  }
  function findAccount(accounts, p) {
    var key = keyFor(p), kind = accountKindFor(p), i;
    for (i = 0; i < accounts.length; i++) if ((accounts[i].keys || []).indexOf(key) >= 0) return { acc: accounts[i] };
    var same = accounts.filter(function (x) { return x.institution === p.institution && x.kind === kind; });
    if (!p.accountId && same.length === 1) return { acc: same[0] };
    // 같은 은행 통장이 여럿인데 번호가 없는 알림: 적어 둔 잔액에 이 거래를 더하면 알림의 잔액이 되는 통장이 하나면 그 통장이에요
    if (!p.accountId && same.length > 1) { var nb = byBalance(same, p); if (nb) return { acc: nb }; }
    if (p.accountId) {
      // 은행 화면에서 넣은 계좌처럼 끝자리가 다르게 적혀 있어도, 가린 번호와 들어맞는 계좌가 하나면 그 계좌예요
      var alike = kind === '체크카드' || kind === '신용카드' ? [] : accounts.filter(function (x) {
        return !/카드$/.test(x.kind) && (x.keys || []).some(function (k) { k = String(k).split('|'); return k[0] === p.institution && sameNo(k[1], p.accountLabel || p.accountId); });
      });
      if (kind === '체크카드' || kind === '신용카드') {
        var fit = same.filter(function (x) {
          var nums = (x.keys || []).map(function (k) { return String(k).split('|'); }).filter(function (k) { return k[0] === p.institution && k[1]; }).map(function (k) { return digits(k[1]); });
          return nums.some(function (k) { return maskFit(k, p.accountId); }) && !(digits(p.accountId).length === 4 && nums.some(function (k) { return k.length === 4; }));
        });
        if (fit.length === 1) { fit[0].keys = fit[0].keys.concat([key]); return { acc: fit[0], keyAdded: true }; }
      }
      if (alike.length === 1) { alike[0].keys = alike[0].keys.concat([key]); return { acc: alike[0], keyAdded: true }; }
      var noKey = same.filter(function (x) { return !hasNumberKey(x); });
      if (noKey.length > 1) { var hb = byBalance(noKey, p); if (hb) noKey = [hb]; }                                    // 손으로 만든 통장이 여럿이면 잔액이 이어지는 것
      if (noKey.length === 1) { noKey[0].keys = (noKey[0].keys || []).concat([key]); return { acc: noKey[0], keyAdded: true }; }
    }
    return null;
  }
  function createAccount(p, now) {
    var kind = accountKindFor(p);
    return {
      id: newId('A', now), name: p.institution + (p.accountId ? ' ' + p.accountId : ''), kind: kind,
      institution: p.institution, keys: [keyFor(p)], balance: 0, balanceAt: '', include: kind !== '체크카드',
      memo: AUTO_MEMO, auto: true
    };
  }
  // 잔액이 적히지 않은 알림만 온 통장: 처음 잔액을 몰라서, 그 뒤의 들고 난 돈만으로는 얼마인지 말할 수 없어요.
  // 은행이 잔액을 알려 주거나 사람이 적을 때까지 합계에 넣지 않고 '잔액을 적어 주세요'라고 알려요
  var RE_FX_GUESS = /\s*\([^()]*원으로 계산\)\s*$/; // 해외결제 메모 끝의 '(1USD=1400원으로 계산)'
  var AUTO_MEMO = '알림으로 자동 추가';
  function unknownBal(a) { return !!a && a.memo === AUTO_MEMO && !a.balanceAt && !a.setAt && (a.kind === '입출금' || a.kind === '페이'); }
  // ---- 삼성 월렛: 돈을 들고 있지 않고 카드로 내는 지갑이라, 정해 둔 카드에 붙여요 ----
  var SPAY = '삼성페이';
  var VOID_MEMO = '카드 앱에서 취소된 결제'; // 캡처에서 '취소'로 나온 결제에 붙는 메모
  var SPAY_MEMO = '삼성 월렛 결제 · 알림에 카드 이름이 없어요. 연결 → 설정에서 삼성 월렛 결제 카드를 골라 주세요';
  function isSpay(t) { return !!t && t.kind === 'pay' && t.institution === SPAY; }
  // '합계에서 빼기'는 두 가지예요:
  //  '제외'        — 없던 거래로 봐요(두 번 들어온 것, 카드사에서 취소된 것). 신용카드면 갚을 돈·나갈 카드값에서도 빠져요
  //  '제외·합계만' — 돌려받을 돈처럼 내 지출로만 안 세는 것. 카드사는 그대로 청구하니 카드값에는 들어가요
  var VOID = '제외', OUT_ONLY = '제외·합계만';
  function isOut(t) { return !!t && (t.status === VOID || t.status === OUT_ONLY); }
  function spayAccount(state) {
    var want = String((state.settings || {}).spayCard || '').trim();
    if (!want) return null;
    var cards = state.accounts.filter(function (a) { return a.kind === '신용카드' || a.kind === '체크카드'; });
    return cards.filter(function (a) { return a.id === want; })[0] || cards.filter(function (a) { return a.name === want; })[0] ||
      cards.filter(function (a) { return a.institution === want; })[0] || null;
  }
  /** 삼성 월렛 결제 카드를 정한 뒤: 카드 없이 남아 있던 삼성 월렛 거래를 그 카드로 옮겨요 (아직 카드값으로 안 낸 것만 갚을 돈에 더해요) */
  function assignSpay(state) {
    var acc = spayAccount(state), list = acc ? state.txs.filter(function (t) { return isSpay(t) && !t.accountId; }) : [];
    var cAcc = list.length ? rebalance(state, list, function () {
      list.forEach(function (t) {
        t.accountId = acc.id; t.accountName = acc.name;
        if (t.status === '확인필요' && t.memo === SPAY_MEMO) { t.status = ''; t.memo = ''; }
      });
    }) : [];
    return { moved: list.length, changed: { txs: list, accounts: cAcc } };
  }
  function accById(state, id) { return id ? state.accounts.filter(function (a) { return a.id === id; })[0] || null : null; }
  function linkedBank(accounts, card) {
    var g = groupOf(card.institution);
    var banks = accounts.filter(function (a) { return a.kind === '입출금' && groupOf(a.institution) === g; });
    return banks.length === 1 ? banks[0] : null;
  }
  /** 이 거래로 알게 된 잔액이 언제 것인지. 날짜만 아는 줄은 그날의 끝으로 보고, 앞날 날짜로 적은 거래라도 적는 때보다 늦게 두지 않아요
   *  (그날이 올 때까지 은행이 알려 주는 잔액을 모르는 체하지 않게) */
  function knownAt(p, tx) {
    var at = p.timeKnown === false ? String(tx.date).slice(0, 10) + ' 23:59' : tx.date;
    return tx.created && at > tx.created ? tx.created : at;
  }
  function setAbs(acc, bal, at, now, touch) {
    var was = now && acc.balanceAt > now ? '' : acc.balanceAt; // 예전에 앞날로 적힌 기준 시각은 없는 것으로 봐요
    if (!was || at >= was) { acc.balance = round(bal); acc.balanceAt = at; touch(acc); }
  }
  /** 페이 알림에 '결제수단 롯데카드'처럼 카드로 낸 것이라고 적힌 결제: 페이에 든 돈은 그대로예요 */
  function byCard(raw) { return /결제\s*수단[^\n]{0,8}(?:카드|신용|체크)/.test(String(raw || '')); }
  function applyBalance(state, acc, p, tx, dup, touch) {
    if (!acc) return;
    var at = knownAt(p, tx);
    if (acc.kind === '신용카드') {
      if (!dup && !beforeSet(acc, tx)) {
        acc.balance = round(acc.balance + shareIn(state, tx).v);
        acc.balanceAt = maxDate(acc.balanceAt, at);
        touch(acc);
      }
      return;
    }
    if (acc.kind === '체크카드') {
      if (p.balance != null && !/지원금|고유가\s*지원|소비\s*쿠폰|쿠폰\s*잔액|바우처|지역\s*화폐|상품권/.test(p.raw || '')) { var bank = linkedBank(state.accounts, acc); if (bank) setAbs(bank, p.balance, at, tx.created, touch); }
      return;
    }
    if (p.balance != null) { setAbs(acc, p.balance, at, tx.created, touch); return; }
    if (acc.kind === '대출' || (acc.kind === '페이' && p.dir === 'out' && byCard(p.raw))) return; // 대출은 이자가 섞여 있어 직접 관리해요
    if (!dup && !beforeSet(acc, tx) && !knownAfter(state, acc, tx)) {
      acc.balance = round(acc.balance + (p.dir === 'in' ? p.amount : -p.amount));
      if (!unknownBal(acc)) acc.balanceAt = maxDate(acc.balanceAt, at);
      touch(acc);
    }
  }
  // ---- 거래가 지금 잔액에 얼마나 들어 있는지 (거래를 고치거나 지울 때 그만큼만 되돌려요) ----
  /** 그 거래보다 뒤에(같은 분에 온 것은 앞뒤를 몰라서 빼고) 은행이 잔액을 알려 준 거래가 있는지. 있으면 지금 잔액은 은행이 알려 준 값이라 이 거래로 바꿀 것이 없어요 */
  function knownAfter(state, acc, tx) {
    return state.txs.some(function (t) { return t !== tx && t.id !== tx.id && t.accountId === acc.id && t.balance != null && t.balance !== '' && t.date > tx.date; });
  }
  /** 잔액을 직접(또는 캡처로) 맞춘 때보다 먼저 있었던 일의 알림이 늦게 온 것: 맞춘 잔액에 이미 들어 있어요. 사람이 직접 적은 거래는 적는 사람이 정한 대로 둬요 */
  function beforeSet(acc, tx) { return !!acc.setAt && tx.source !== '직접입력' && String(tx.date) < String(acc.setAt); }
  /** 이 거래를 적은 뒤에 직접 맞춘 계좌인지(맞춘 값이 기준이라 그 앞 거래로는 안 바꿔요) */
  function fixedLater(acc, tx) { return !!(acc.setAt && tx.created && String(tx.created) < String(acc.setAt)); }
  function inSet(acc, tx) { return beforeSet(acc, tx) || fixedLater(acc, tx); }

  // ---- 신용카드의 갚을 돈: 적어 둔 사용분 가운데 아직 카드값으로 내지 않은 몫 ----
  /** 셈에 쓰는 것들: 결제일 설정, 마지막 카드값 날. lastBill 을 주면 그날 카드값이 나간 것으로 보고 세요 */
  function owingOf(state, acc, lastBill) {
    return { cfg: MT.Bills ? MT.Bills.config(acc) : null, last: String(lastBill === undefined ? lastBillDate(state, acc) : lastBill).slice(0, 10), txs: state.txs, id: acc.id, mates: null, ends: {} };
  }
  /** 그날 나간 카드값이 덮는 사용 기간의 끝 */
  function endPaid(o, day) { return o.ends[day] || (o.ends[day] = MT.Bills.prevPeriod(o.cfg, MT.Bills.periodOf(o.cfg, day)).to); }
  /** 그날 전에 결제일이 지난 사용 기간의 끝 */
  function endDue(o, day) {
    var k = '<' + day;
    if (!o.ends[k]) { var q = MT.Bills.periodOf(o.cfg, day); while (q.pay >= day) q = MT.Bills.prevPeriod(o.cfg, q); o.ends[k] = q.to; }
    return o.ends[k];
  }
  /**
   * 거래 하나에서 아직 내지 않은 몫(취소·환불은 음수).
   * 결제일·사용 기간을 정한 카드는 그 기간으로, 아니면 '다음 달이나 그 뒤에 카드값이 빠져나갔으면 낸 것'으로 봐요.
   * 이용내역으로 넣은 거래는, 넣은 날 이미 결제일이 지난 사용분이면 카드값 기록이 없어도 낸 것이에요(카드값이 나간 것을 앱이 몰라도 지난달 것까지 빚으로 쌓이지 않게).
   * 할부를 통째로 취소하면 취소한 달부터는 더 내지 않고, 그때까지 청구된 몫만 돌려받아요.
   */
  function partOf(o, t) {
    if (t.status === VOID) return 0;
    var B = MT.Bills, amt = round(t.amount), sign = t.dir === 'out' ? 1 : -1, d = String(t.date).slice(0, 10);
    if (!o.cfg) {
      var y = +d.slice(0, 4), m = +d.slice(5, 7) + 1;
      if (m > 12) { m = 1; y++; }
      if (o.last && y + '-' + pad(m) <= o.last.slice(0, 7)) return 0;
      // 결제일을 안 정한 카드에 이용내역을 넣은 것: 산 지 45일이 지났으면 그 카드값은 벌써 나갔어요(산 날부터 카드값이 나가는 날까지 길어야 한 달 반)
      var seen = o.now || (t.source === '붙여넣기' ? String(t.created || '').slice(0, 10) : '');
      return seen && d < addDays(seen, -45) ? 0 : sign * amt;
    }
    var upto = o.last ? endPaid(o, o.last) : '', n = sign > 0 ? B.instN(t) : 1, mate = null, left = 0, k, per;
    if (t.source === '붙여넣기' && t.created) { var due = endDue(o, String(t.created).slice(0, 10)); if (due > upto) upto = due; }
    if (n > 1 || sign < 0) {
      if (!o.mates) o.mates = B.undone(o.txs.filter(function (x) { return x.accountId === o.id && x.status !== VOID && x.category !== '카드대금'; }));
      mate = o.mates[t.id] || null;
    }
    if (n === 1) {
      if (mate) {
        var months = B.instN(mate), stop0 = B.periodOf(o.cfg, d).from;
        for (k = 0, per = B.periodOf(o.cfg, String(mate.date).slice(0, 10)); per.from < stop0 && k < months; k++) per = B.periodOf(o.cfg, B.addDays(per.to, 1));
        amt = k > 0 ? amt - Math.floor(amt / months) * (months - k) : 0;
      }
      return d > upto ? sign * amt : 0;
    }
    var each = Math.floor(amt / n), stop = mate ? B.periodOf(o.cfg, String(mate.date).slice(0, 10)).from : '';
    for (k = 0, per = B.periodOf(o.cfg, d); k < n; k++) {
      if (stop && per.from >= stop) break;
      if (per.to > upto) left += k === 0 ? amt - each * (n - 1) : each;
      per = B.periodOf(o.cfg, B.addDays(per.to, 1));
    }
    return left;
  }
  function unpaidPart(state, acc, t, lastBill) { return partOf(owingOf(state, acc, lastBill), t); }
  /** 이 카드에 적힌 사용분 가운데 아직 안 낸 몫의 합. 갚을 돈을 직접 맞추기 전 것은 맞춘 값에 들어 있어서 빼고 세요(all 이면 그것도 세요) */
  function owed(state, card, lastBill, all) {
    var o = owingOf(state, card, lastBill), sum = 0;
    state.txs.forEach(function (t) { if (t.accountId === card.id && t.category !== '카드대금' && (all || !inSet(card, t))) sum += partOf(o, t); });
    return round(sum);
  }
  /** 이 거래 때문에 계좌 잔액이 지금 얼마나 늘어나(+) 있거나 줄어(-) 있는지. 신용카드는 '갚을 돈'이 기준이에요 */
  function shareIn(state, tx) {
    var acc = accById(state, tx.accountId);
    if (!acc) return { acc: null, v: 0 };
    // 이 거래를 적은 뒤에 잔액을 직접 맞췄으면, 지금 잔액은 맞춘 값이 기준이라 이 거래로 바꿀 것이 없어요
    if (fixedLater(acc, tx)) return { acc: acc, v: 0 };
    if (acc.kind === '신용카드') {
      if (beforeSet(acc, tx) || tx.status === VOID) return { acc: acc, v: 0 };
      if (tx.category === '카드대금') return { acc: acc, v: tx.dir === 'out' ? round(tx.amount) : -round(tx.amount) };
      if (tx.dir === 'out') return { acc: acc, v: unpaidPart(state, acc, tx) };
      var rest = { txs: state.txs.filter(function (t) { return t !== tx; }), accounts: state.accounts }, last = lastBillDate(state, acc); // 취소는 산 거래의 남은 할부까지 바꿔요
      return { acc: acc, v: owed({ txs: rest.txs.concat([tx]), accounts: state.accounts }, acc, last) - owed(rest, acc, last) };
    }
    if (acc.kind === '체크카드' || LIABILITY[acc.kind]) return { acc: acc, v: 0 };          // 스스로 잔액을 들고 있지 않거나(체크카드) 이자가 섞여 직접 관리하는 것(대출)
    if (tx.balance != null && tx.balance !== '') return { acc: acc, v: 0 };                  // 은행이 알려 준 잔액이 적힌 거래: 잔액은 그 값 그대로예요
    if (tx.source === '붙여넣기') return { acc: acc, v: 0 };                                 // 이용내역으로 넣은 통장 거래는 넣을 때 잔액을 바꾸지 않았어요
    if (tx.status === VOID && String(tx.memo || '').indexOf(VOID_MEMO) >= 0) return { acc: acc, v: 0 }; // 앱에서 취소로 나온 결제: 돈이 돌아왔어요
    if (acc.kind === '페이' && tx.dir === 'out' && byCard(tx.raw)) return { acc: acc, v: 0 };
    if (beforeSet(acc, tx) || knownAfter(state, acc, tx)) return { acc: acc, v: 0 };
    return { acc: acc, v: tx.dir === 'in' ? round(tx.amount) : -round(tx.amount) };
  }
  // 갚을 돈이 0보다 작으면 카드사에 더 낸 돈(미리 낸 돈·카드값을 낸 뒤의 환불)이에요. 다음에 쓴 돈에서 빠지게 그대로 둬요
  function addTo(acc, v) { acc.balance = round(acc.balance + v); }
  /**
   * 거래(하나나 여럿)를 바꾸면서(change) 잔액에 들어 있던 몫도 새 값으로 맞춰요. 넣거나 빼는 것(change 안에서 state.txs 에)도 돼요.
   * 신용카드는 거래마다가 아니라 '아직 안 낸 사용분의 합'이 달라진 만큼 바꿔요(할부와 그 취소가 서로 얽혀 있어요). 돌려줌: 잔액이 바뀐 계좌들
   */
  function rebalance(state, txs, change) {
    var list = [].concat(txs), net = {}, was = {}, last = {}, out = [];
    var cards = state.accounts.filter(function (a) { return a.kind === '신용카드'; });
    function count(sign) {
      var here = {};
      state.txs.forEach(function (t) { here[t.id] = 1; });
      list.forEach(function (t) {
        var s = here[t.id] ? shareIn(state, t) : null;
        if (s && s.acc && (s.acc.kind !== '신용카드' || t.category === '카드대금')) net[s.acc.id] = (net[s.acc.id] || 0) + sign * s.v;
      });
    }
    cards.forEach(function (c) { last[c.id] = lastBillDate(state, c); was[c.id] = owed(state, c, last[c.id]); });
    count(-1); change(); count(1);
    cards.forEach(function (c) { net[c.id] = (net[c.id] || 0) + owed(state, c, last[c.id]) - was[c.id]; });
    state.accounts.forEach(function (a) { if (net[a.id]) { addTo(a, net[a.id]); out.push(a); } });
    return out;
  }
  /**
   * 이용내역으로만 채우는 카드(알림이 오지 않는 카드)의 갚을 돈을 처음부터 다시 셈해요: 결제일이 지난 사용분은 낸 것으로 보고 미리 낸 돈은 빼요.
   * 지난달 이용내역을 넣고 카드값이 나간 것을 앱이 모른 채 이번 달 것을 또 넣어도 두 달 치가 쌓이지 않게.
   * 알림이나 손으로도 적는 카드, 지난 결제일 뒤에 갚을 돈을 직접 맞춘 카드는 그대로 두라고 null 을 돌려줘요
   */
  function recount(state, card, now) {
    var B = MT.Bills, cfg = B && B.config(card), mine = state.txs.filter(function (t) { return t.accountId === card.id && t.category !== '카드대금'; });
    if (!B || !mine.length || mine.some(function (t) { return t.source !== '붙여넣기'; })) return null;
    if (!cfg) return card.setAt || lastBillDate(state, card) ? null : freshOwed(state, card, now); // 결제일을 안 정한 카드
    if (card.setAt && String(card.setAt).slice(0, 10) >= paidUntil(cfg, now)) return null;
    return freshOwed(state, card, now);
  }
  /** 오늘 앞에서 마지막으로 카드값이 나갔을 날 */
  function paidUntil(cfg, now) {
    var today = T.now(now).slice(0, 10), q = MT.Bills.periodOf(cfg, today);
    while (q.pay >= today) q = MT.Bills.prevPeriod(cfg, q);
    return q.pay;
  }
  /** 적어 둔 거래만으로 셈한 갚을 돈: 결제일이 지난 사용분은 낸 것으로 보고(결제일을 안 정했으면 산 지 45일 안의 것만), 미리 낸 돈은 빼요 */
  function freshOwed(state, card, now) {
    var B = MT.Bills, cfg = B.config(card), last = lastBillDate(state, card).slice(0, 10);
    if (!cfg) {
      var o = owingOf(state, card, last); o.now = T.now(now).slice(0, 10);
      return round(state.txs.reduce(function (s, t) { return s + (t.accountId === card.id && t.category !== '카드대금' ? partOf(o, t) : 0); }, 0));
    }
    var day = paidUntil(cfg, now); if (last > day) day = last;
    var upto = B.prevPeriod(cfg, B.periodOf(cfg, day)).to, sum = owed(state, card, day, true);
    state.txs.forEach(function (t) {
      var note = t.accountId === card.id && t.category === '카드대금' && t.dir === 'in' && t.status !== VOID; // 카드사가 알려 준 선결제
      if (!note && !(isBillOf(state, card, t) && !billFromCard(state, [card], t.amount, t.date))) return;
      var part = sideOf(t).filter(function (x) { return x.id === card.id; })[0], v = !note && part && cardsForBill(state.accounts, t.merchant).length > 1 ? -part.v : t.amount;
      if (dueNear(card, t.date)[0].to > upto && prepaid(state, card, t.date, t.amount)) sum -= v;
    });
    return round(sum);
  }
  /** 지금 갚을 돈이 넣어 둔 이용내역만으로 설명되는지(예전 판에서 손으로 적어 둔 금액이 섞여 있으면 다시 셈하지 않아요) */
  function onlyLists(state, card, now) {
    var mine = state.txs.filter(function (t) { return t.accountId === card.id && t.category !== '카드대금'; }), bal = round(card.balance);
    if (!mine.length) return bal === 0;
    var at = mine.reduce(function (d, t) { return String(t.created) > d ? String(t.created) : d; }, '');
    return bal === owed(state, card, undefined, true) || bal === recount(state, card, now) || (!!at && bal === recount(state, card, new Date(T.toMs(at))));
  }
  /** 이 카드값(bill)으로 갚은 것이 되는 사용분: 이 출금을 모를 때는 안 낸 몫이고 알고 나면 낸 몫이에요 */
  function coveredBy(state, card, bill) {
    var before = lastBillDate(state, card), after = bill.date > before ? bill.date : before;
    return Math.max(0, owed(state, card, before) - owed(state, card, after));
  }

  // ---- 카드값이 나갔을 때 ----
  /** 그날 앞뒤의 사용 기간 셋: [이번에 낼 차례인 것, 그 다음, 그 앞]. 결제일을 안 정했으면 null */
  function dueNear(card, date) {
    var B = MT.Bills, cfg = B && B.config(card);
    if (!cfg) return null;
    var cur = B.periodOf(cfg, String(date).slice(0, 10)), prev = B.prevPeriod(cfg, cur);
    return [prev, cur, B.prevPeriod(cfg, prev)];
  }
  /** 정한 결제일(쉬는 날이면 다음 영업일, 사흘 늦은 것까지)에 나간 카드값인지 */
  function onPayDay(card, date) {
    var d = String(date).slice(0, 10), l = dueNear(card, date);
    return !!l && l.some(function (p) { return d >= p.due && d <= MT.Bills.addDays(p.pay, 3); });
  }
  /**
   * 결제일 전에 먼저 낸 돈(선결제·즉시결제)인지: 그 기간을 다 낸 것으로 보지 않고 낸 만큼만 빼요.
   * 결제일 사흘 안쪽에 나갔는데 그 기간에 적어 둔 사용분을 다 덮으면 카드값이에요(결제일을 하루 이틀 다르게 적어 둔 카드)
   */
  function prepaid(state, card, date, amount) {
    var B = MT.Bills, d = String(date).slice(0, 10), l = dueNear(card, date);
    if (!l || d >= l[0].due || d <= B.addDays(l[2].pay, 3)) return false;
    return d < B.addDays(l[0].due, -3) || amount < B.charges(B.config(card), B.cardTxs(state, card), l[0]).amount;
  }
  /**
   * 갚을 돈이 bal 일 때 카드값 cut 원이 나가면 얼마가 남는지. 이 카드값이 덮지 않는, 적어 둔 사용분 아래로는 내리지 않아요
   * (앱을 쓰기 전에 산 것까지 든 카드값이 나가도 이번 달에 쓴 돈이 사라지지 않게)
   */
  function payTo(state, card, bal, cut, date) {
    bal = Number(bal) || 0;
    if (prepaid(state, card, date, cut)) return round(bal - cut);
    var last = lastBillDate(state, card), left = owed(state, card, last > date ? last : date);
    var keep = onPayDay(card, date) || cut > bal ? Math.min(Math.max(0, bal), left) : Math.min(0, bal);
    return Math.max(round(keep), round(bal - cut));
  }
  // 거래 하나가 다른 계좌까지 바꾼 것(카드값 → 신용카드, 자동이체 → 적금). 지우거나 고칠 때 그만큼 되돌리게 거래에 적어 둬요: '계좌ID:바뀐 금액;…'
  function sideOf(t) {
    return String(t.side || '').split(';').map(function (s) { var m = /^(.+):(-?\d+)$/.exec(s.trim()); return m ? { id: m[1], v: Number(m[2]) } : null; }).filter(Boolean);
  }
  function addSide(tx, id, v) {
    var list = sideOf(tx), hit = list.filter(function (x) { return x.id === id; })[0];
    if (hit) hit.v += v; else list.push({ id: id, v: v });
    tx.side = list.map(function (x) { return x.id + ':' + round(x.v); }).join(';');
  }
  function applySide(state, tx, sign) {
    var out = [];
    sideOf(tx).forEach(function (x) {
      var acc = accById(state, x.id);
      if (!acc || !x.v || fixedLater(acc, tx) || (acc.kind === '입출금' && knownAfter(state, acc, tx))) return; // 그 뒤에 직접 맞췄거나 은행이 잔액을 알려 준 계좌는 그대로
      addTo(acc, sign * x.v); out.push(acc);
    });
    return out;
  }
  var RE_CASH_OUT = /(?:ATM|CD|현금|스마트)\s*(?:기)?\s*(?:출금|인출|지급|찾기|현금)|(?:출금|인출)\s*(?:ATM|CD)|[가-힣]\s?ATM$|^(?:ATM|CD)기?$/i;
  /**
   * 적금·예금이 만기·해지로 끝나 통장에 들어온 돈: 어느 계좌가 끝난 것인지. 원금(적힌 잔액)에 이자가 조금 붙은 금액인 계좌가 하나일 때만 돌려줘요.
   * 그대로 두면 통장에 들어온 돈과 적금 잔액이 함께 남아 순자산이 두 번 세어져요.
   */
  function endTarget(state, acc, tx) {
    if (!acc || tx.dir !== 'in' || tx.kind !== 'bank' || !MT.RE_SAVE_END.test(tx.merchant || '')) return null;
    var sq = function (a) { return String(a.institution || '').replace(/\s|은행|뱅크/g, ''); };
    var list = state.accounts.filter(function (a) {
      var b = Number(a.balance) || 0;
      return a.kind === '예적금' && a.id !== acc.id && b > 0 && tx.amount >= b * 0.97 && tx.amount <= b * 1.3 && (!sq(a) || !sq(acc) || sq(a) === sq(acc));
    });
    return list.length === 1 ? list[0] : null;
  }
  /** 내 지갑 현금 계좌가 하나 있을 때, 통장에서 현금을 찾은 것인지: 그 계좌로 옮긴 돈이에요(현금으로 쓴 것은 따로 적으니 두 번 세지 않게) */
  function cashTarget(state, acc, tx) {
    if (!acc || acc.kind !== '입출금' || tx.dir !== 'out' || tx.kind !== 'bank' || !RE_CASH_OUT.test(tx.merchant || '')) return null;
    var list = state.accounts.filter(function (a) { return a.kind === '현금'; });
    return list.length === 1 ? list[0] : null;
  }
  /**
   * 카드값이면 신용카드의 갚을 돈을, 정해 둔 자동이체면 적금·투자 잔액을 바꾸고 얼마였는지 거래에 적어요.
   * opts.importMode: 지난 내역 넣기, opts.again: 고친 거래를 다시 셈할 때(예전에 바꿨던 계좌 { ID: 1 }). 돌려줌: 바뀐 계좌들(mv: 자동이체로 넣은 계좌)
   */
  function spread(state, acc, tx, opts) {
    var out = [], again = (opts && opts.again) || {};
    if (tx.status === VOID) return out;
    function put(a, to) { var v = round(to - (Number(a.balance) || 0)); if (!v) return; addTo(a, v); addSide(tx, a.id, v); if (out.indexOf(a) < 0) out.push(a); }
    if (tx.category === '카드대금') {
      if (acc && acc.kind === '신용카드') {
        // 카드사가 알려 준 결제: 그 금액은 이미 뺐으니, 덮지 않는 사용분까지 뺐으면 그만큼 되돌려요
        if (tx.dir === 'in' && !inSet(acc, tx)) put(acc, payTo(state, acc, round(acc.balance + tx.amount), tx.amount, tx.date));
        return out;
      }
      var cards = cardsForBill(state.accounts, tx.merchant);
      if (tx.dir !== 'out') { // 카드사가 통장으로 돌려준 돈: 더 낸 돈이 있던 카드에서 그만큼 지워요
        var back = cards.filter(function (c) { return Number(c.balance) < 0 && !inSet(c, tx); })[0];
        if (back) put(back, Math.min(0, back.balance + tx.amount));
        return out;
      }
      if (!cards.length || billFromCard(state, cards, tx.amount, tx.date)) return out; // 카드사 결제일 알림이 먼저 와서 이미 뺐으면 그대로 둬요
      splitBill(state, cards, tx).forEach(function (one) {
        if (cards.length > 1) addSide(tx, one.card.id, 0); // 어느 카드의 카드값인지 적어 둬요
        if (inSet(one.card, tx)) return;
        // 지난 통장 내역을 넣을 때: 그 뒤에 카드를 쓴 기록이나 맞춰 둔 갚을 돈이 이미 있으면, 그 카드값으로 갚은 사용분만 빼요
        // (석 달 치 카드값 출금을 한꺼번에 넣어도 이번 달에 쓴 돈까지 갚은 것이 되지 않게)
        var cut = opts && opts.importMode && one.card.balanceAt && one.card.balanceAt > tx.date ? Math.min(one.cut, coveredBy(state, one.card, tx)) : one.cut;
        if (cut > 0) put(one.card, payTo(state, one.card, one.card.balance, cut, tx.date));
      });
      return out;
    }
    var cash = cashTarget(state, acc, tx);
    if (cash) { if (!inSet(cash, tx)) put(cash, cash.balance + tx.amount); out.cash = cash; return out; }
    var end = endTarget(state, acc, tx);
    if (end) { if (!inSet(end, tx)) { put(end, 0); end.monthly = 0; } out.end = end; return out; } // 끝났으니 매달 넣는 돈도 '나갈 돈'에서 빼요
    var mv = acc && MT.Bills ? MT.Bills.moveTarget(state, acc, tx) : null;
    if (!mv) return out;
    out.mv = mv;
    // 적금 잔액을 마지막으로 맞춘 때보다 앞선 거래는 이미 잔액에 들어 있어서 더하지 않아요(예전에 앞날로 적힌 때는 없는 것으로 봐요)
    if (!fixedLater(mv, tx) && (!mv.balanceAt || mv.balanceAt > tx.created || tx.date > mv.balanceAt || again[mv.id])) { put(mv, mv.balance + tx.amount); mv.balanceAt = maxDate(mv.balanceAt > tx.created ? '' : mv.balanceAt, knownAt({}, tx)); }
    return out;
  }
  /** 카드값 출금 하나를 어느 카드에서 얼마씩 뺄지(한 회사 카드가 여럿일 때): [{ card, cut }] */
  function splitBill(state, cards, bill) {
    if (cards.length <= 1) return cards.map(function (c) { return { card: c, cut: bill.amount }; });
    var all = cards.map(function (c) { return { card: c, due: coveredBy(state, c, bill) }; });
    var same = all.filter(function (x) { return x.due === bill.amount; }), day = all.filter(function (x) { return onPayDay(x.card, bill.date); });
    if (same.length === 1) return [{ card: same[0].card, cut: bill.amount }];
    if (day.length === 1) return [{ card: day[0].card, cut: bill.amount }];
    var rest = bill.amount, out = (day.length ? day : all).map(function (x) { var v = Math.min(x.due, rest); rest -= v; return { card: x.card, cut: v }; });
    if (rest > 0) { // 적어 둔 사용분으로 설명되지 않는 돈은 갚을 돈이 많이 남은 카드부터
      out.sort(function (a, b) { return b.card.balance - b.cut - (a.card.balance - a.cut); });
      out.forEach(function (x) { var v = Math.min(Math.max(0, x.card.balance - x.cut), rest); x.cut += v; rest -= v; });
      out[0].cut += rest;
    }
    return out.filter(function (x) { return x.cut > 0; });
  }
  function companyHit(inst, text) { var re = CARD_CO[inst]; return !!(re && re.test(String(text || ''))); }
  /** 카드값 출금의 이름으로 어느 신용카드인지. '카드대금'처럼 회사 이름이 없으면, 신용카드가 하나뿐일 때만 그 카드 */
  function cardsForBill(accounts, merchant) {
    var credit = accounts.filter(function (a) { return a.kind === '신용카드'; }), hits = credit.filter(function (a) { return companyHit(a.institution, merchant); });
    if (hits.length || credit.length !== 1) return hits;
    return Object.keys(CARD_CO).some(function (k) { return companyHit(k, merchant); }) ? [] : credit;
  }
  /** 이 카드의 카드값을 낸 거래인지(통장에서 나간 것만) */
  function isBillOf(state, card, t) {
    if (t.category !== '카드대금' || t.status === VOID || t.dir !== 'out' || t.accountId === card.id) return false;
    var cs = cardsForBill(state.accounts, t.merchant);
    if (!cs.some(function (c) { return c.id === card.id; })) return false;
    var ids = cs.length > 1 ? sideOf(t) : [];
    return !ids.length || ids.some(function (x) { return x.id === card.id; });
  }

  function similar(a, b) {
    var x = MT.squash(MT.alias(a)), y = MT.squash(MT.alias(b));
    if (!x || !y) return false;
    if (x === y || x.indexOf(y) >= 0 || y.indexOf(x) >= 0) return true;
    var k = 0;
    while (k < x.length && k < y.length && x.charAt(k) === y.charAt(k)) k++;
    return k >= 3;
  }
  // 붙여넣기·캡처용 느슨한 비교: 캡처 가장자리에서 글자가 잘리거나 잘못 읽혀도(피클플러스 → 디클플러스) 같은 가게로 봐요.
  // 이어서 같은 부분이 4글자 이상이고 짧은 쪽 이름의 70% 이상이면 같다고 봐요. (스타벅스 성수점 ↔ 투썸 성수점은 다름)
  function looseSimilar(a, b) {
    if (similar(a, b)) return true;
    var x = MT.squash(MT.alias(a)), y = MT.squash(MT.alias(b));
    if (!x || !y) return false;
    var best = 0, prev = [], i, j;
    for (i = 1; i <= x.length; i++) {
      var row = [0];
      for (j = 1; j <= y.length; j++) {
        row[j] = x.charAt(i - 1) === y.charAt(j - 1) ? (prev[j - 1] || 0) + 1 : 0;
        if (row[j] > best) best = row[j];
      }
      prev = row;
    }
    return best >= 4 && best >= 0.7 * Math.min(x.length, y.length);
  }
  function minutesOf(d) { return T.toMs(d) / 60000; }
  function sameRaw(a, b) { return MT.squash(MT.normalizeText(a)) === MT.squash(MT.normalizeText(b)); }
  // 청구서 캡처로 넣으며 할인 뒤 금액으로 고친 거래는 메모에 할인 전 이용금액이 남아 있어요
  function origOf(t) {
    var m = /이용금액 ([\d,]+)원에서/.exec(String(t.memo || ''));
    return m ? Number(m[1].replace(/,/g, '')) : null;
  }
  // 붙여넣기로 넣은 거래 가운데 시각을 모르는 것(청구서 캡처 등)은 낮 12:00으로 들어 있어요
  function timeKnown(t) { return String(t.date).slice(11, 16) !== '12:00'; }
  // 이용내역 넣기에서 같은 날 같은 금액이라도 시각이 이만큼(분) 넘게 다르면 다른 거래예요.
  // 알림은 승인 시각보다 조금 늦게 올 수 있어서 넉넉히 보고, 직접 넣은 거래는 시각을 믿지 않아요.
  var IMPORT_GAP = 10;

  // 카드 명세에 가게 이름 대신 찍히는 간편결제·결제대행 회사 이름
  var PAY_NAME = /페이|pay|토스|toss|비바리퍼블리카|네이버|naver|카카오|kakao|파이낸셜|이니시스|나이스|nice|kcp|kicc|ksnet|다날|모빌리언스|갤럭시아|스마트로|헥토|세틀|결제대행/i;
  function findDuplicate(txs, p, tx, importMode, skip) {
    var tm = minutesOf(tx.date), g = groupOf(tx.institution);
    function sameRaws(t) { return !!p.raw && !!t.raw && String(t.raw).split(RAW_SEP).some(function (r) { return sameRaw(p.raw, r); }); } // 두 알림이 합쳐진 거래는 글도 둘이에요
    if (importMode && tx.balance != null) {
      // 통장 내역: 같은 날 같은 금액에 거래 뒤 잔액까지 같으면, 이름이 다르게 적혔어도 같은 거래예요
      for (var j = txs.length - 1; j >= 0; j--) {
        var b = txs[j];
        if (b.dir === tx.dir && b.amount === tx.amount && b.balance != null && b.balance !== '' && Number(b.balance) === Number(tx.balance) && !(skip && skip[b.id]) &&
          (!b.accountId || !tx.accountId || b.accountId === tx.accountId) && String(b.date).slice(0, 10) === String(tx.date).slice(0, 10)) return b;
      }
    }
    if (!importMode && p.raw && tx.balance != null) {
      // 시각이 없는 알림이 한참 뒤 다시 뜬 것(휴대폰을 껐다 켬, 두 번째 휴대폰): 그 통장의 마지막 거래와 글이 거래 뒤 잔액까지 똑같으면 같은 알림이에요
      for (var k = txs.length - 1; k >= 0; k--) {
        var last = txs[k];
        if (last.accountId !== tx.accountId) continue;
        if (last.raw && last.dir === tx.dir && last.amount === tx.amount && last.balance != null && last.balance !== '' && Number(last.balance) === Number(tx.balance) && (Math.abs(minutesOf(last.date) - tm) <= (p.dateFromMsg ? 10 : 1440) || (Math.abs(minutesOf(last.date) - tm) <= 1440 && sameRaws(last)))) return last;   // 이름이 다르게 적혔어도(문자와 앱) 거래 뒤 잔액까지 같으면 같은 거래예요
        break;
      }
    }
    if (!importMode && p.relay) {
      // 토스처럼 여러 회사 거래를 모아 알려 주는 앱이 늦게 다시 알린 것: 그 은행·카드가 직접 보낸 알림(시각이나 잔액·누적이 적혀 있어요)으로 이미 적은 거래예요
      for (var q = txs.length - 1; q >= 0; q--) {
        var o = txs[q];
        if (o.dir !== tx.dir || o.amount !== tx.amount || o.kind !== tx.kind || groupOf(o.institution) !== g) continue;
        var late = tm - minutesOf(o.date);
        if (late < -3 || late > 180) continue;
        if (!((o.balance != null && o.balance !== '') || /\d{1,2}:\d{2}|누적/.test(o.raw || ''))) continue;
        if (o.balance != null && o.balance !== '' && tx.balance != null && Number(o.balance) !== Number(tx.balance)) continue;
        if (late <= 10 || !o.merchant || !tx.merchant || looseSimilar(o.merchant, tx.merchant)) return o;
      }
    }
    // 끝까지 봐요(그 뒤로 거래가 많이 쌓였거나, 지난 내역 수백 줄을 맨 아래에 넣은 뒤에도 같은 거래가 한 번 더 들어가지 않게)
    for (var i = txs.length - 1; i >= 0; i--) {
      var t = txs[i], cards = t.kind === 'card' && tx.kind === 'card';
      if (t.dir !== tx.dir || (t.amount !== tx.amount && !(importMode && origOf(t) === tx.amount))) continue;
      if (skip && skip[t.id]) continue;
      // 서로 다른 카드로 나눠 낸 것은 같은 가게·같은 금액이어도 다른 거래예요. BC카드 알림은 은행 카드 알림과 함께 올 수 있어요
      if (cards && t.accountId && tx.accountId && t.accountId !== tx.accountId && (importMode || (t.institution !== 'BC카드' && tx.institution !== 'BC카드'))) continue;
      if (tx.kind === 'pay' && t.kind !== 'pay' && t.pair) continue; // 이미 페이 충전과 짝지어진 통장 출금은 그 뒤 페이로 쓴 것과 다른 거래예요
      if (importMode) {
        if (String(t.date).slice(0, 10) !== String(tx.date).slice(0, 10)) continue;
        if (tx.kind === 'card' && t.kind === 'bank' && t.accountId && tx.accountId && groupOf(t.institution) !== g) continue;
        var far = Math.abs(minutesOf(t.date) - tm), both = p.timeKnown && timeKnown(t) && t.source !== '직접입력', payOne = (t.kind === 'pay') !== (tx.kind === 'pay');
        if (both && far > IMPORT_GAP) continue;
        if (!t.merchant || !tx.merchant || looseSimilar(t.merchant, tx.merchant)) return t;
        // 이름이 달라도: 같은 계좌에서 같은 분에 나간 것이거나, 페이로 낸 것이 카드·통장 쪽에는 결제 회사 이름으로 찍힌 것
        if (both && far <= 2 && t.accountId && t.accountId === tx.accountId) return t;
        if (payOne && (!both || far <= 5) && PAY_NAME.test(t.kind === 'pay' ? tx.merchant : t.merchant)) return t;
        continue;
      }
      var dm = Math.abs(minutesOf(t.date) - tm);
      if (dm <= 10 && sameRaws(t)) return t;
      // 날짜만 있는 이용내역을 먼저 넣었는데 그날 아침의 알림이 늦게 온 것
      if (t.source === '붙여넣기' && !timeKnown(t) && t.kind === tx.kind && String(t.date).slice(0, 10) === String(tx.date).slice(0, 10) && tx.date <= String(t.created) && g && groupOf(t.institution) === g && t.merchant && tx.merchant && looseSimilar(t.merchant, tx.merchant)) return t;
      // 페이 알림 + 그 돈이 실제로 나간 카드/통장 알림 = 같은 거래. 카드 쪽에는 가게 대신 '네이버파이낸셜'처럼 결제 회사 이름이 찍히기도 해요.
      // 두 쪽 다 진짜 가게 이름인데 서로 다르면, 거의 동시에(1분 안) 온 것만 같은 거래로 봐요(몇 분 사이에 다른 가게에서 같은 금액을 쓴 것을 합치지 않게)
      if (dm <= 5 && (t.kind === 'pay') !== (tx.kind === 'pay') && t.kind !== 'manual' && tx.kind !== 'manual' &&
        (dm <= 1 || !t.merchant || !tx.merchant || PAY_NAME.test(t.merchant) || PAY_NAME.test(tx.merchant) || looseSimilar(t.merchant, tx.merchant))) return t;
      if (dm > 3) continue;
      // 같은 카드사 승인인데 승인 시각과 누적 금액까지 같으면, 앱과 문자가 가게 이름을 다르게 적었어도 같은 승인이에요('GOOGLE*YOUTUBE' · '구글페이먼트코리아')
      if (cards && t.institution === tx.institution && t.date === tx.date && p.cumulative != null && cumOf(t.raw) === p.cumulative) return t;
      if (cards && anotherSwipe(txs, i, t, p, tx)) continue;
      if (cards && t.institution !== tx.institution && t.institution !== 'BC카드' && tx.institution !== 'BC카드') continue;
      if (t.balance != null && t.balance !== '' && tx.balance != null && Number(t.balance) !== Number(tx.balance)) continue;
      if (t.merchant && tx.merchant) {
        if (similar(t.merchant, tx.merchant)) return t;
        if (t.kind === tx.kind) {
          // 페이 알림과 합쳐 가게 이름으로 바꿔 둔 거래에, 결제 회사 이름만 찍힌 카드 문자가 또 온 것
          if (dm <= 1 && PAY_NAME.test(tx.merchant) && g && groupOf(t.institution) === g && String(t.raw || '').split(RAW_SEP).some(function (r) { return MT.squash(r).indexOf(MT.squash(tx.merchant)) >= 0; })) return t;
          continue;
        }
      }
      var bankName = t.kind === 'bank' ? t.merchant : tx.merchant, cardInst = t.kind === 'card' ? t.institution : tx.kind === 'card' ? tx.institution : '';
      if (g && groupOf(t.institution) === g && (!t.merchant || !tx.merchant || /카드|체크/.test(bankName) || PAY_NAME.test(t.merchant) || PAY_NAME.test(tx.merchant))) return t;
      if (cardInst && (t.kind === 'bank' || tx.kind === 'bank') && /체크/.test(bankName) && companyHit(cardInst, bankName)) return t; // 다른 은행 통장에서 나간 체크카드: '롯데체크'
    }
    return null;
  }
  var RAW_SEP = '\n—\n'; // 한 거래에 알림이 둘 합쳐졌을 때 원문 사이
  var RE_SUM = /누적[^\d\n]{0,8}([\d,]{3,})/;
  function cumOf(raw) { var m = RE_SUM.exec(String(raw || '')); return m ? Number(m[1].replace(/,/g, '')) : null; }
  /** 3분 안에 같은 가게·같은 금액이지만 다시 긁은 것이 확실한 때: 그사이 취소가 있었거나, 누적 금액이 다르거나, 같은 카드의 승인 시각이 다름 */
  function anotherSwipe(txs, i, t, p, tx) {
    for (var j = i + 1; j < txs.length; j++) { var c = txs[j]; if (c.kind === 'card' && c.dir !== t.dir && c.amount === t.amount && c.accountId === t.accountId && c.date >= t.date && similar(c.merchant, t.merchant)) return true; }
    if (t.institution !== tx.institution) return false;
    var a = cumOf(t.raw), b = p.cumulative;
    if (a !== null && b != null && a !== b) return true;
    return !!(p.dateFromMsg && t.date !== tx.date && String(t.raw).indexOf(t.date.slice(11)) >= 0);
  }
  /** 같은 환불을 두 곳에서 며칠 차이로 알려 온 것: 체크카드 취소 → 통장 입금, 페이 환불 → 카드 취소 */
  function refundTwin(state, tx, isCancel) {
    for (var i = state.txs.length - 1; i >= 0; i--) {
      var t = state.txs[i];
      if (t.dir !== 'in' || t.amount !== tx.amount || t.type !== '지출' || t.kind === tx.kind || t.kind === 'manual') continue;
      if (Math.abs(minutesOf(t.date) - minutesOf(tx.date)) > 10 * 1440) continue;
      var near = !tx.merchant || !t.merchant || similar(t.merchant, tx.merchant), hit = false;
      // 신용카드 취소 뒤에 통장으로 들어온 돈은 카드사가 돌려준 돈이라 따로 적어요(카드의 '더 낸 돈'에서 지워요)
      if (tx.kind === 'bank' && t.kind === 'card') hit = (accById(state, t.accountId) || {}).kind !== '신용카드' && groupOf(t.institution) === groupOf(tx.institution) && (near || /카드|체크|취소|환급|환불/.test(tx.merchant));
      else if (isCancel && (tx.kind === 'pay') !== (t.kind === 'pay')) hit = near || PAY_NAME.test(t.merchant) || PAY_NAME.test(tx.merchant) || /환불|취소/.test(t.merchant + tx.merchant);
      if (!hit) continue;
      var same = function (dir) { return state.txs.filter(function (o) { return o.dir === dir && o.type === '지출' && o.amount === tx.amount; }).length; };
      if (same('out') <= same('in')) return t;
    }
    return null;
  }
  function findOriginal(txs, tx) {
    var other = null; // 가게 이름이 비슷한 결제를 먼저 찾고, 없을 때만 같은 계좌·같은 금액
    for (var i = txs.length - 1; i >= 0; i--) {
      var t = txs[i];
      if (t.dir !== 'out' || t.amount !== tx.amount) continue;
      if (similar(t.merchant, tx.merchant)) return t;
      if (!other && t.accountId && t.accountId === tx.accountId) other = t;
    }
    return other;
  }
  // 카드값은 통장 출금 알림과 카드사 결제일 알림이 둘 다 올 수 있어요. 같은 금액이 3일 안이면 같은 카드값이에요
  function sameBill(t, amount, date) {
    return t.category === '카드대금' && t.status !== '제외' && t.amount === amount && Math.abs(minutesOf(t.date) - minutesOf(date)) <= 3 * 1440;
  }
  function billFromBank(state, card, amount, date) {
    return state.txs.filter(function (t) {
      if (t.kind === 'card' || t.dir !== 'out' || !sameBill(t, amount, date)) return false;
      var cs = cardsForBill(state.accounts, t.merchant);
      return cs.some(function (c) { return c.id === card.id; });
    })[0] || null;
  }
  function billFromCard(state, cards, amount, date) {
    var ids = {};
    cards.forEach(function (c) { ids[c.id] = 1; });
    return state.txs.filter(function (t) { return t.kind === 'card' && t.dir === 'in' && ids[t.accountId] && sameBill(t, amount, date); })[0] || null;
  }

  var RE_WHO = /은행|뱅크|카드|페이|증권|통장|계좌|저축|적금|예금|토스|머니|농협|수협|신협|금고|우체국|키움|미래에셋|CMA|ISA|IRP|이체|송금|충전/i;
  /** 보낸 곳과 받은 곳의 이름이 둘 다 사람 이름처럼 적혔고 서로 다르면, 내 통장끼리 옮긴 것이 아니에요 */
  function strangers(a, b) { var x = String(a || '').trim(), y = String(b || '').trim(); return /^[가-힣]{2,4}$/.test(x) && /^[가-힣]{2,4}$/.test(y) && !RE_WHO.test(x) && !RE_WHO.test(y) && !similar(x, y); }
  /** 통장에서 '카카오페이'로 나간 돈과 카카오페이가 채워진 것처럼, 나간 곳 이름이 받은 페이인지 */
  var PAY_ALSO = { '네이버페이': /네이버\s*(?:페이|파이낸셜)/, '토스': /토스|비바리\s*퍼블리카/, '쿠페이': /쿠\s*페이|쿠팡\s*페이/, '페이코': /페이코|엔에이치엔\s*페이코/ };
  function toPay(m, inst) {
    if (!MT.institutions.pays.some(function (x) { return x[0] === inst; })) return false;
    return MT.squash(m).indexOf(MT.squash(inst)) >= 0 || !!(PAY_ALSO[inst] && PAY_ALSO[inst].test(m));
  }
  function findPair(txs, tx, importMode) {
    var tm = minutesOf(tx.date);
    function dayOnly(x) { return x.source === '붙여넣기' && !timeKnown(x); }
    function names(m, inst) { var b = MT.squash(String(inst || '').replace(/은행$/, '')); return !!b && MT.squash(m).indexOf(b) >= 0; }
    for (var i = txs.length - 1; i >= 0; i--) {
      var t = txs[i], sent = t.dir === 'out' ? t : tx;
      if (t.kind === 'card' || t.dir === tx.dir || t.amount !== tx.amount || t.pair) continue;
      if (t.accountId && tx.accountId && t.accountId === tx.accountId) continue;
      if (t.category === '카드대금' || t.locked || isOut(t)) continue;
      if (sent.type === '지출' && sent.category !== '송금' && sent.category !== '미분류' && !toPay(sent.merchant, (sent === t ? tx : t).institution)) continue; // 나간 쪽이 가게에서 쓴 돈이면(식비·쇼핑 등) 내 통장끼리 옮긴 돈이 아니에요
      var gap = Math.abs(minutesOf(t.date) - tm);
      if (gap > 10) {
        // 한쪽 내역에 시각이 없으면 같은 날로 보되, 이름이 같거나 서로 상대 은행 이름일 때만
        if (!(dayOnly(t) || dayOnly(tx)) || String(t.date).slice(0, 10) !== String(tx.date).slice(0, 10)) continue;
        if (!(t.merchant && tx.merchant && similar(t.merchant, tx.merchant)) && !(names(t.merchant, tx.institution) && names(tx.merchant, t.institution))) continue;
      } else if (gap > 1 && strangers(t.merchant, tx.merchant)) continue; // 1분 안이면 부부처럼 서로 주고받은 것일 수 있어요
      return t;
    }
    return null;
  }

  function classifyCtx(state) {
    return { rules: state.rules || [], categories: state.categories || [], myName: (state.settings || {}).myName || '',
      noCredit: !state.accounts.some(function (a) { return a.kind === '신용카드'; }) };
  }

  /**
   * 파서 결과 p 를 장부에 넣습니다. state = { txs, accounts, rules, categories, settings }
   * 돌려줌: { status: 'added' | 'duplicate', tx, changed: { txs: [바뀐 기존 거래], accounts: [바뀐/새 계좌] } }
   */
  function ingest(state, p, opts) {
    opts = opts || {};
    var now = opts.now || new Date();
    var cAcc = [], cTx = [];
    function touchA(a) { if (cAcc.indexOf(a) < 0) cAcc.push(a); }
    function touchT(t) { if (cTx.indexOf(t) < 0) cTx.push(t); }
    var made = null;
    /** 체크카드 쪽에 적어 둔 거래(t)의 돈이 실제로 드나든 통장 알림: 잔액이 안 적혀 있으면 통장에서 빼거나 더하고, 지우거나 고칠 때 되돌리게 거래에 적어 둬요 */
    function viaBank(t) {
      if (opts.noBalance) return;
      if (p.balance != null || !acc || acc.kind !== '입출금' || t.accountId === acc.id) { applyBalance(state, acc, p, t, false, touchA); return; }
      if (beforeSet(acc, t) || knownAfter(state, acc, t)) return;
      var v = tx.dir === 'in' ? tx.amount : -tx.amount;
      addTo(acc, v); if (!unknownBal(acc)) acc.balanceAt = maxDate(acc.balanceAt, knownAt(p, tx)); addSide(t, acc.id, v); touchT(t); touchA(acc);
    }
    /** 이미 있는 거래였을 때: 이 알림 때문에 방금 만든 계좌를 아무도 안 쓰면 도로 없애요 */
    function same(t, extra) {
      if (made && !made.balanceAt && !state.txs.some(function (x) { return x.accountId === made.id; })) {
        state.accounts.splice(state.accounts.indexOf(made), 1); cAcc = cAcc.filter(function (a) { return a !== made; });
      }
      var r = { status: 'duplicate', tx: t, changed: { txs: cTx, accounts: cAcc } };
      if (extra) r.moved = true;
      return r;
    }

    var acc = null, spayTx = p.kind === 'pay' && p.institution === SPAY;
    if (opts.accountId) acc = state.accounts.filter(function (a) { return a.id === opts.accountId; })[0] || null;
    if (!acc && spayTx) acc = spayAccount(state); // 삼성 월렛 계좌는 만들지 않아요
    if (!acc && !spayTx) {
      var fa = findAccount(state.accounts, p);
      if (fa) { acc = fa.acc; if (fa.keyAdded) touchA(acc); }
      else if (opts.autoAccounts !== false && p.institution) {
        acc = createAccount(p, now);
        // 같은 증권사의 종목·예수금이 캡처로 이미 들어 있으면, 알림이 만든 계좌는 순자산에 또 세지 않아요
        if (acc.kind === '투자' && (state.holdings || []).some(function (h) { return MT.squash(h.group).indexOf(MT.squash(p.institution)) >= 0; })) acc.include = false;
        state.accounts.push(acc); touchA(acc); made = acc;
      }
    }

    var cls = MT.classify(p, classifyCtx(state));
    var tx = {
      id: newId('T', now), date: p.date, type: cls.type, category: cls.category,
      merchant: MT.alias(p.merchant) || '', amount: round(p.amount), dir: p.dir, kind: p.kind,
      institution: p.institution || '', accountId: acc ? acc.id : '', accountName: acc ? acc.name : (p.institution || ''),
      balance: p.balance == null ? null : round(p.balance), installment: p.installment || '', memo: p.memo || '',
      status: '', source: opts.source || '', raw: p.raw || '', created: T.now(now), locked: false, pair: ''
    };
    if (p.category) { tx.category = p.category; tx.type = MT.categoryType(p.category, state.categories); tx.locked = true; }
    if (p.fx && p.warnings && p.warnings.indexOf('fx') >= 0) {
      tx.status = '확인필요';
      tx.memo = '해외결제 ' + p.fx.currency + ' ' + p.fx.value + ' (1' + p.fx.currency + '=' + p.fx.rate + '원으로 계산)';
    }
    if (spayTx && !acc) { tx.status = '확인필요'; tx.memo = tx.memo || SPAY_MEMO; }
    if (tx.kind === 'bank' && tx.dir === 'in' && !tx.locked && /환급|환불|취소/.test(tx.merchant) && cardsForBill(state.accounts, tx.merchant).some(function (c) { return companyHit(c.institution, tx.merchant) && Number(c.balance) <= -tx.amount; })) {
      tx.category = '카드대금'; tx.type = MT.categoryType('카드대금', state.categories); // 카드값을 낸 뒤 취소된 돈을 카드사가 통장으로 돌려준 것
    }
    if (p.cancel && !p.category) {
      var orig = findOriginal(state.txs, tx);
      if (orig) { tx.category = orig.category; tx.type = orig.type; }
    }
    if (p.billPaid && acc && acc.kind === '신용카드' && !opts.noDedup) {
      // 카드사가 '결제대금 N원이 출금되었습니다'라고 알려 줬는데, 통장 출금 알림으로 이미 받았으면 다시 빼지 않아요
      var bank = billFromBank(state, acc, tx.amount, tx.date);
      if (bank) return same(bank);
    }

    if (!opts.noDedup && !opts.importMode && tx.dir === 'in') {
      var twin = refundTwin(state, tx, !!p.cancel);
      if (twin) {
        if (twin.kind === 'pay' && tx.kind !== 'pay') {
          var twinIn = shareIn(state, twin);
          if (twinIn.acc && twinIn.v) { addTo(twinIn.acc, -twinIn.v); touchA(twinIn.acc); }
          twin.kind = tx.kind; twin.institution = tx.institution; twin.accountId = tx.accountId; twin.accountName = tx.accountName; touchT(twin);
        }
        if (tx.kind !== 'pay') viaBank(twin);
        return same(twin);
      }
    }
    if (!opts.noDedup && !opts.importMode && tx.kind === 'card' && tx.status === '확인필요' && p.fx) {
      // 이용내역(확정된 원화)을 먼저 넣었는데 달러 승인 알림이 나중에 온 것
      var won = state.txs.filter(function (t) { return t.source === '붙여넣기' && t.kind === 'card' && t.dir === tx.dir && (!t.accountId || !tx.accountId || t.accountId === tx.accountId) && Math.abs(minutesOf(t.date) - minutesOf(tx.date)) <= 2160 && Math.abs(t.amount - tx.amount) <= t.amount * 0.15 && t.merchant && tx.merchant && looseSimilar(t.merchant, tx.merchant); })[0];
      if (won) return same(won);
    }
    if (!opts.noDedup && !opts.importMode && tx.kind === 'bank' && tx.dir === 'out') {
      // 해외 체크카드: 카드 알림은 달러를 어림한 원화, 통장 알림은 실제 원화예요 → 한 줄로 두고 실제 금액으로 고쳐요
      var usd = state.txs.filter(function (t) { return t.kind === 'card' && t.dir === 'out' && t.status === '확인필요' && /^해외결제 /.test(t.memo) && groupOf(t.institution) === groupOf(tx.institution) && Math.abs(minutesOf(t.date) - minutesOf(tx.date)) <= 10 && Math.abs(t.amount - tx.amount) <= tx.amount * 0.15 && (!t.merchant || !tx.merchant || similar(t.merchant, tx.merchant) || /카드|체크/.test(tx.merchant)) && (accById(state, t.accountId) || {}).kind !== '신용카드'; })[0]; // 신용카드로 쓴 것은 통장에서 바로 나가지 않아요
      if (usd) { usd.amount = tx.amount; usd.status = ''; usd.memo = usd.memo.replace(RE_FX_GUESS, ''); touchT(usd); viaBank(usd); return same(usd); }
    }
    if (!opts.noDedup) {
      var dup = findDuplicate(state.txs, p, tx, opts.importMode, opts.skipIds);
      if (dup && dup.kind === 'pay' && tx.kind !== 'pay' && tx.kind !== 'manual') {
        // 페이 알림이 먼저 왔고 실제 돈은 카드/통장에서 나갔어요 → 기록을 카드/통장 쪽으로 옮깁니다
        // (페이 잔액이나, 삼성 월렛을 붙여 둔 카드에 들어 있던 몫을 먼저 되돌려요. 이용내역 넣기에서는 신용카드를 끝에 한 번에 셈해요)
        var was = shareIn(state, dup);
        if (was.acc && was.v && !(opts.importMode && was.acc.kind === '신용카드')) { addTo(was.acc, -was.v); touchA(was.acc); }
        if (isSpay(dup) && dup.status === '확인필요' && dup.memo === SPAY_MEMO) { dup.status = ''; dup.memo = ''; }
        dup.kind = tx.kind; dup.institution = tx.institution; dup.accountId = tx.accountId; dup.accountName = tx.accountName;
        dup.balance = tx.balance;
        if (tx.installment) dup.installment = tx.installment; // 페이 알림에는 할부가 안 적혀 있어요: 카드 알림의 '3개월'을 옮겨 적어야 카드값이 다달이 나뉘어요
        if (tx.raw) dup.raw = (dup.raw ? dup.raw + RAW_SEP : '') + tx.raw; // 같은 알림이 다시 떠도 알아보게 두 글을 다 적어 둬요
        if (!dup.merchant) { dup.merchant = tx.merchant; if (!dup.locked) { dup.category = tx.category; dup.type = tx.type; } }
        touchT(dup);
        if (!opts.noBalance) applyBalance(state, acc, p, dup, false, touchA);
        return same(dup, true);
      }
      if (dup) {
        var merged = false;
        if (tx.kind === 'pay' && dup.kind !== 'pay' && tx.merchant && /페이|pay|토스|toss/i.test(dup.merchant || '')) {
          // 카드 문자에는 'NAVERPAY'처럼만 찍히고, 페이 알림에 진짜 가게 이름이 있을 때
          dup.merchant = tx.merchant; merged = true;
          if (!dup.locked) { dup.category = tx.category; dup.type = tx.type; }
        }
        if ((dup.balance == null || dup.balance === '') && tx.balance != null) { dup.balance = tx.balance; merged = true; }
        // 삼성 월렛 알림에는 할부가 안 적혀 있어요: 뒤이어 온 카드 알림(이나 이용내역)의 '3개월'을 옮겨 적어요
        if (dup.kind === 'card' && tx.kind === 'card' && MT.Bills && MT.Bills.instN(tx) > 1 && MT.Bills.instN(dup) === 1) { dup.installment = tx.installment; merged = true; }
        if (!dup.merchant && tx.merchant) {
          dup.merchant = tx.merchant; merged = true;
          if (!dup.locked) { dup.category = tx.category; dup.type = tx.type; }
        }
        if (dup.source === '붙여넣기' && !timeKnown(dup) && !opts.importMode && !dup.balance) { dup.date = tx.date; merged = true; } // 날짜만 알던 줄에 알림의 시각을 적어요
        if (dup.kind === 'bank' && tx.kind === 'card' && p.check && dup.category === '카드대금' && !dup.locked) {
          // 통장에 'KB카드'로 찍혀 카드값으로 봤는데, 체크카드로 쓴 것이었어요
          applySide(state, dup, -1).forEach(touchA); dup.side = ''; dup.category = tx.category; dup.type = tx.type;
          if (tx.merchant) dup.merchant = tx.merchant;
          merged = true;
        }
        var dupAcc = accById(state, dup.accountId);
        // 체크카드 문자가 먼저 오고, 잔액이 없는 통장 출금 알림이 뒤에 온 것: 통장에서 한 번 빼요
        if (!opts.noBalance && !opts.importMode && p.balance == null && acc && acc.kind === '입출금' && dupAcc && dupAcc.kind === '체크카드' && String(dup.side || '').indexOf(acc.id + ':') < 0 && !beforeSet(acc, dup) && !knownAfter(state, acc, dup)) {
          var spent = tx.dir === 'in' ? tx.amount : -tx.amount; addTo(acc, spent); if (!unknownBal(acc)) acc.balanceAt = maxDate(acc.balanceAt, knownAt(p, tx)); addSide(dup, acc.id, spent); touchA(acc); merged = true;
        }
        if (merged) touchT(dup);
        if (!opts.noBalance) applyBalance(state, acc, p, dup, true, touchA);
        return same(dup);
      }
    }

    var noRel = !!opts.noRelative;
    if (!noRel && p.balance == null && acc && tx.dir === 'in' && acc.balanceAt && MT.Bills && MT.Bills.MOVE_ADDS[acc.kind]) {
      // 적금 쪽 입금 알림(잔액 없음)인데, 통장 출금 알림을 자동이체로 보고 이미 더해 뒀으면 다시 더하지 않아요
      var early = findPair(state.txs, tx);
      if (early && early.dir === 'out' && knownAt({}, early) === acc.balanceAt && early.category === '저축·투자') noRel = true;
    }
    if (!opts.noBalance) applyBalance(state, acc, p, tx, noRel, touchA);
    if (tx.category === '카드대금' && !opts.noBalance && (!p.billPaid || (acc && acc.kind === '신용카드'))) spread(state, acc, tx, opts).forEach(touchA);
    var pair = (tx.kind !== 'card' && !spayTx && tx.category !== '카드대금' && !tx.locked) ? findPair(state.txs, tx, opts.importMode) : null;
    if (pair) {
      // 적금·투자 계좌로 옮긴 돈은 '저축·투자', 그 밖에 내 통장끼리 옮긴 돈은 '내계좌이체'
      var pairAcc = state.accounts.filter(function (a) { return a.id === pair.accountId; })[0];
      var saving = function (a) { return !!a && (a.kind === '예적금' || a.kind === '투자'); };
      var cat = (pair.category === '저축·투자' || tx.category === '저축·투자' || saving(acc) || saving(pairAcc)) ? '저축·투자' : '내계좌이체';
      tx.category = cat; tx.type = '이체'; tx.pair = pair.id;
      pair.category = cat; pair.type = '이체'; pair.pair = tx.id;
      touchT(pair);
    } else if (!opts.noBalance && acc && !spayTx && tx.category !== '카드대금' && MT.Bills) {
      // 정해 둔 적금·투자 자동이체(나가는 통장·금액·날짜가 맞음)면 그 계좌에 넣은 돈으로, 현금을 찾은 것이면 지갑으로 옮긴 돈으로 봐요
      var to = spread(state, acc, tx, opts), into = to.mv || to.end ? '저축·투자' : to.cash ? '내계좌이체' : '';
      if (into) {
        if (!tx.locked) { tx.category = into; tx.type = MT.categoryType(into, state.categories); }
        if (!tx.memo) tx.memo = to.end ? (to.end.name || '적금') + ' 만기: 잔액과 매달 금액을 비웠어요' : ((to.mv || to.cash).name || into) + '에 넣은 돈';
        to.forEach(touchA);
      } else if (!opts.importMode && !tx.status && tx.dir === 'in' && MT.RE_SAVE_END.test(tx.merchant || '') && state.accounts.some(function (a) { return a.kind === '예적금' && a.id !== acc.id && Number(a.balance) > 0; })) {
        // 어느 적금이 끝난 것인지 하나로 정해지지 않을 때: 그대로 두면 순자산이 두 번 세어지니 한 번 봐 달라고 해요
        tx.status = '확인필요';
        if (!tx.memo) tx.memo = '끝난 적금이 있으면 자산 탭에서 그 계좌의 잔액과 매달 금액을 0원으로 고쳐 주세요';
      }
    }
    state.txs.push(tx);
    return { status: 'added', tx: tx, changed: { txs: cTx, accounts: cAcc } };
  }

  // 가맹점 이름에서 지점 이름을 떼어 규칙 낱말로 씁니다: '스타벅스 강남R점' → '스타벅스'
  function ruleKeyword(merchant) {
    var s = String(merchant || '').trim();
    var stem = s.replace(/\s+\S*(?:점|지점|본점|센터|역|호점|매장|직영)$/, '').trim();
    return stem.length >= 2 ? stem : s;
  }

  /** 이 거래가 다른 계좌까지 바꿔 둔 것을 되돌려요. 돌려줌: 바꿨던 계좌 { ID: 1 } */
  function lift(state, tx, touch) {
    var had = {};
    sideOf(tx).forEach(function (x) { had[x.id] = 1; });
    applySide(state, tx, -1).forEach(touch);
    tx.side = '';
    return had;
  }
  /** 고친 값으로 다른 계좌를 다시 바꿔요 */
  function settle(state, tx, had, touch) {
    var acc = accById(state, tx.accountId);
    if (tx.category === '카드대금' || (tx.category === '저축·투자' && !tx.pair) || (tx.category === '내계좌이체' && !tx.pair && cashTarget(state, acc, tx))) {
      spread(state, acc, tx, { again: had, importMode: tx.source === '붙여넣기' }).forEach(touch);
    } else if (tx.kind === 'card' && tx.status !== VOID && acc && acc.kind === '체크카드') {
      // 체크카드 결제로 한 번 뺐던 통장
      state.accounts.forEach(function (a) { if (had[a.id] && a.kind === '입출금' && !inSet(a, tx) && !knownAfter(state, a, tx)) { var v = tx.dir === 'in' ? round(tx.amount) : -round(tx.amount); addTo(a, v); addSide(tx, a.id, v); touch(a); } });
    }
  }

  /** 거래 고치기. patch: { category, memo, merchant, amount, date, dir, accountId }, opts.learn: 같은 가맹점 규칙 만들기 */
  function updateTx(state, id, patch, opts) {
    opts = opts || {};
    var tx = state.txs.filter(function (t) { return t.id === id; })[0];
    if (!tx) return null;
    var cTx = [tx], cAcc = [], rule = null, hold = tx.status === '확인필요', amt0 = tx.amount;
    function touch(a) { if (cAcc.indexOf(a) < 0) cAcc.push(a); }
    function news(k) { return patch[k] !== undefined && String(patch[k]) !== String(tx[k]); }
    // 카드값은 적힌 이름(카드사)으로 어느 카드의 것인지 정해요: 이름을 고치면 그 카드로 옮겨 가요
    var turn = ['amount', 'date', 'dir', 'status', 'accountId', 'category'].some(news) || (tx.category === '카드대금' && news('merchant'));
    var had = turn ? lift(state, tx, touch) : null;
    // 금액·날짜·들어온/나간 쪽·계좌·분류가 바뀌면 잔액에 들어 있던 몫도 새 값으로 바꿔요(해외결제 어림값을 명세서 금액으로 고칠 때 등)
    rebalance(state, tx, function () {
      ['memo', 'merchant', 'date', 'status'].forEach(function (k) { if (patch[k] !== undefined) tx[k] = patch[k]; });
      if (patch.amount !== undefined && round(patch.amount) > 0) tx.amount = round(patch.amount);
      if (patch.dir === 'in' || patch.dir === 'out') tx.dir = patch.dir;
      if (patch.accountId !== undefined) {
        var acc = accById(state, patch.accountId);
        tx.accountId = acc ? acc.id : ''; tx.accountName = acc ? acc.name : '';
      }
      if (patch.category) { tx.category = patch.category; tx.type = MT.categoryType(patch.category, state.categories); tx.locked = true; }
    }).forEach(touch);
    if (turn) settle(state, tx, had, touch);
    // 확인을 마친 거래의 안내 메모는 정리해요: 해외결제는 무엇이었는지만 남기고, 삼성 월렛 안내는 지워요
    if (hold && tx.status !== '확인필요' && patch.memo === undefined) {
      if (tx.memo === SPAY_MEMO) tx.memo = '';
      else if (/^해외결제 /.test(tx.memo || '')) tx.memo = tx.memo.replace(RE_FX_GUESS, tx.amount !== amt0 ? '' : ' (어림한 금액)');
    }
    if (patch.category && opts.learn && tx.merchant) {
      var kw = String(opts.keyword || ruleKeyword(tx.merchant)).trim();
      var dir = (tx.dir === 'in' && tx.type !== '지출') ? 'in' : 'out';
      for (var i = 0; i < state.rules.length; i++) {
        if (MT.squash(state.rules[i].keyword) === MT.squash(kw) && (state.rules[i].dir || 'any') === dir) { rule = state.rules[i]; break; }
      }
      if (rule) rule.category = patch.category;
      else { rule = { keyword: kw, category: patch.category, dir: dir, memo: '화면에서 지정' }; state.rules.push(rule); }
      var also = state.txs.filter(function (t) {
        if (t === tx || t.locked) return false;
        var tdir = (t.dir === 'in' && t.type !== '지출') ? 'in' : 'out';
        return tdir === dir && t.merchant && MT.hasWord(MT.alias(t.merchant), kw) && t.category !== patch.category;
      });
      if (also.length) {
        var hads = also.map(function (t) { return lift(state, t, touch); });
        rebalance(state, also, function () { also.forEach(function (t) { t.category = patch.category; t.type = tx.type; }); }).forEach(touch);
        also.forEach(function (t, k) { settle(state, t, hads[k], touch); cTx.push(t); });
      }
    }
    return { tx: tx, rule: rule, changed: { txs: cTx, accounts: cAcc } };
  }
  /** 짝이던 거래를 홀로 돌려놔요(짝을 지우거나 뺐을 때): 분류도 처음처럼 다시 정해요 */
  function unpair(state, tx, cTx) {
    var pr = tx.pair ? state.txs.filter(function (t) { return t.id === tx.pair; })[0] : null;
    if (!pr) return;
    pr.pair = '';
    if (!pr.locked) { var c = MT.classify(pr, classifyCtx(state)); pr.category = c.category; pr.type = c.type; }
    if (cTx.indexOf(pr) < 0) cTx.push(pr);
  }

  function deleteTx(state, id) {
    var idx = -1;
    for (var i = 0; i < state.txs.length; i++) if (state.txs[i].id === id) { idx = i; break; }
    if (idx < 0) return null;
    var tx = state.txs[idx], cTx = [];
    var cAcc = rebalance(state, tx, function () { state.txs.splice(idx, 1); });
    applySide(state, tx, -1).forEach(function (a) { if (cAcc.indexOf(a) < 0) cAcc.push(a); });
    unpair(state, tx, cTx);
    return { tx: tx, changed: { txs: cTx, accounts: cAcc } };
  }

  /** 지운 거래 되살리기(삭제 바로 뒤 '되돌리기'). deleteTx 가 바꾼 잔액·짝을 원래대로 돌립니다 */
  function restoreTx(state, tx) {
    if (!tx || !tx.id) return null;
    for (var i = 0; i < state.txs.length; i++) if (state.txs[i].id === tx.id) return null;
    var cTx = [], cAcc = rebalance(state, tx, function () { state.txs.push(tx); });
    applySide(state, tx, 1).forEach(function (a) { if (cAcc.indexOf(a) < 0) cAcc.push(a); });
    if (tx.pair) {
      var pr = state.txs.filter(function (t) { return t.id === tx.pair; })[0];
      if (pr && !pr.pair) { pr.pair = tx.id; if (!pr.locked) { pr.category = tx.category; pr.type = tx.type; } cTx.push(pr); }
      else if (!pr) tx.pair = '';
    }
    return { tx: tx, changed: { txs: cTx, accounts: cAcc } };
  }

  /**
   * 가져오기(붙여넣기·캡처)로 넣은 거래를 도로 빼요. 가져올 때 바꾼 것만 되돌려요:
   *  - 신용카드 미결제액: 카드값을 아직 안 낸 달의 사용분만 (가져올 때도 그것만 더했어요)
   *  - 카드값·자동이체 줄이 바꿔 둔 카드·적금 계좌
   *  - 내 계좌끼리 짝
   * 통장·페이·체크카드 잔액은 가져올 때 바꾸지 않았으니 그대로 둬요. 카드 앱에서 취소돼 이미 뺀 거래도 그대로예요.
   */
  function dropImported(state, txs, now) {
    var gone = {}, cTx = [];
    txs.forEach(function (t) { gone[t.id] = true; });
    var lists = state.accounts.filter(function (a) { return a.kind === '신용카드' && onlyLists(state, a, now); });
    var cAcc = rebalance(state, txs, function () {
      for (var i = state.txs.length - 1; i >= 0; i--) if (gone[state.txs[i].id]) state.txs.splice(i, 1);
    });
    txs.forEach(function (t) {
      applySide(state, t, -1).forEach(function (a) { if (cAcc.indexOf(a) < 0) cAcc.push(a); });
      if (!gone[t.pair]) unpair(state, t, cTx);
    });
    cAcc.forEach(function (a) { var v = lists.indexOf(a) >= 0 ? recount(state, a, now) : null; if (v !== null) a.balance = v; });
    return { removed: txs.slice(), changed: { txs: cTx, accounts: cAcc } };
  }

  /** 직접 입력: { date, dir, amount, merchant, category, accountId, memo } */
  function addManual(state, input, opts) {
    opts = opts || {};
    var acc = state.accounts.filter(function (a) { return a.id === input.accountId; })[0] || null;
    var kind = acc ? (acc.kind === '신용카드' || acc.kind === '체크카드' ? 'card' : acc.kind === '페이' ? 'pay' : 'bank') : 'manual';
    var p = {
      kind: kind, institution: acc ? acc.institution : '', dir: input.dir === 'in' ? 'in' : 'out', amount: round(input.amount),
      merchant: String(input.merchant || '').trim(), date: input.date || T.now(opts.now), balance: null,
      installment: '', raw: '', memo: input.memo || '', category: input.category || '', check: acc ? acc.kind === '체크카드' : false
    };
    if (!(p.amount > 0)) return null;
    return ingest(state, p, {
      now: opts.now, source: opts.source || '직접입력', accountId: acc ? acc.id : '', autoAccounts: false,
      noDedup: !opts.importMode, importMode: opts.importMode, noBalance: !!opts.noBalance
    });
  }

  // ---- 캡처로 읽은 잔액 맞추기 -----------------------------------------------------
  function atOr(at, now) { return /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(String(at || '')) && String(at) <= now ? String(at) : now; }
  /**
   * 은행 화면에서 읽은 잔액들을 한 번에 맞춰요. list 의 한 줄: { id, balance, key, at } 있는 계좌 · { name, kind, institution, balance, key, at } 새 계좌.
   *  key '우리|6789'(여럿이면 배열): 계좌번호 끝자리를 적어 둬서 다음 알림과 캡처가 이 계좌로 이어지게 해요(balance 없이 key 만 보내도 돼요)
   *  at 사진을 찍은 때: 그때의 잔액으로 봐요. 그 뒤에 알림으로 바뀐 계좌는 옛 잔액으로 덮지 않고 late 로 알려 줘요(at 이 없으면 지금 잔액으로 보고 넣어요)
   * 하나라도 잘못됐으면 아무것도 바꾸지 않고 { error }.
   * 돌려줌: { list: [{ acc, created, late, now, at, was: 되돌릴 때 쓸 전 값 }] }
   */
  function setBalances(state, list, opts) {
    var now = T.now((opts && opts.now) || new Date()), byId = {}, seen = {}, jobs = [], err = '';
    state.accounts.forEach(function (a) { byId[a.id] = a; });
    function has(ks) { return state.accounts.filter(function (a) { return ks.some(function (k) { return (a.keys || []).indexOf(k) >= 0; }); })[0] || null; }
    (list || []).forEach(function (x, i) {
      x = x || {};
      var who = (i + 1) + '번째 계좌' + (x.name ? '(' + x.name + ')' : ''), only = x.balance === undefined || x.balance === null, n = Number(x.balance), keys = [].concat(x.key || []).map(String).filter(function (k) { return /^[^|]{1,20}\|\d{3,}$/.test(k); }).slice(0, 4);
      if (err) return;
      if (!only && (String(x.balance).trim() === '' || !isFinite(n))) { err = who + ': 잔액을 확인해 주세요.'; return; }
      var a = x.id ? byId[x.id] || null : has(keys); // 새 계좌라도 그 사이에 알림이 와서 같은 번호의 계좌가 생겼으면 그 계좌를 맞춰요(두 개가 되지 않게)
      if (x.id && !a) { err = who + ': 가계부에서 찾지 못했어요. 그새 지워진 것 같으니, 창을 닫고 사진을 다시 골라 주세요.'; return; }
      if (a && (a.kind === '신용카드' || a.kind === '체크카드')) { err = who + ': 카드에는 통장 잔액을 넣을 수 없어요.'; return; }
      if (a && seen[a.id]) { err = '‘' + a.name + '’ 계좌에 두 번 넣으려고 했어요. 하나만 골라 주세요.'; return; }
      if (a) seen[a.id] = 1;
      else if (only) { err = who + ': 잔액을 확인해 주세요.'; return; }
      jobs.push({ x: x, a: a, only: only, n: round(n), keys: keys, at: atOr(x.at, now) });
    });
    if (err) return { error: err };
    return {
      list: jobs.map(function (j) {
        var a = j.a, was = a ? { balance: a.balance, balanceAt: a.balanceAt || '', setAt: a.setAt || '', keys: (a.keys || []).slice() } : null, late = false;
        if (!a) {
          var kind = KINDS.indexOf(j.x.kind) >= 0 && !/카드$/.test(j.x.kind) ? j.x.kind : '입출금', inst = String(j.x.institution || '').trim().slice(0, 40);
          a = { id: newId('A', (opts && opts.now) || new Date()), name: String(j.x.name || '').trim().slice(0, 100) || inst || kind, kind: kind, institution: inst, keys: [], balance: 0, balanceAt: '', include: true, memo: '캡처로 추가' };
          state.accounts.push(a);
        }
        j.keys.forEach(function (k) { if (!has([k])) a.keys = (a.keys || []).concat([k]); });
        if (!j.only) {
          var v = a.kind === '대출' ? Math.abs(j.n) : j.n;
          late = !!was && !!j.x.at && String(a.balanceAt || '') > j.at;
          if (!late) { a.balance = v; a.balanceAt = a.setAt = j.at; }
        }
        return { acc: a, created: !was, late: late, now: a.balance, at: a.balanceAt || '', was: was };
      })
    };
  }
  /**
   * 되돌리기. undo: setBalances 가 돌려준 것에서 { id, created, now, at, was }. 맞춘 값 그대로인 계좌만 되돌리고,
   * 그 사이에 알림이 와서 또 바뀌었거나 거래가 붙은 새 계좌는 그대로 둬요(kept)
   */
  function unsetBalances(state, undo) {
    var res = { restored: [], removed: [], kept: [] };
    (undo || []).forEach(function (u) {
      var a = state.accounts.filter(function (x) { return u && x.id === u.id; })[0];
      if (!a) return;
      if (round(a.balance) !== round(u.now) || String(a.balanceAt || '') !== String(u.at || '')) { res.kept.push(a); return; }
      if (u.created) {
        if (state.txs.some(function (t) { return t.accountId === a.id; })) { res.kept.push(a); return; }
        state.accounts = state.accounts.filter(function (x) { return x !== a; });
        res.removed.push(a);
      } else if (u.was) {
        a.balance = round(u.was.balance); a.balanceAt = String(u.was.balanceAt || ''); a.setAt = String(u.was.setAt || '');
        a.keys = (u.was.keys || []).map(String);
        res.restored.push(a);
      }
    });
    return res;
  }

  // ---- 합계 ------------------------------------------------------------------
  function pad(n) { return T.pad(n); }
  function startDayOf(settings) {
    var d = parseInt((settings || {}).monthStartDay, 10);
    return d >= 1 && d <= 28 ? d : 1;
  }
  function periodBounds(now, startDay, offset) {
    var p = T.kst(now || new Date()), y = p.y, m = p.m;
    if (p.d < startDay) m -= 1;
    m += offset || 0;
    while (m < 1) { m += 12; y--; }
    while (m > 12) { m -= 12; y++; }
    var ny = y, nm = m + 1;
    if (nm > 12) { nm = 1; ny++; }
    return { from: y + '-' + pad(m) + '-' + pad(startDay), to: ny + '-' + pad(nm) + '-' + pad(startDay), y: y, m: m };
  }
  function addDays(dateStr, n) { return T.fromMs(T.toMs(dateStr + ' 00:00') + n * 86400000).slice(0, 10); }
  function daysBetween(a, b) { return Math.round((T.toMs(b + ' 00:00') - T.toMs(a + ' 00:00')) / 86400000); }

  function flow(t) {
    if (isOut(t)) return { inc: 0, exp: 0 };
    if (t.type === '지출') return { inc: 0, exp: t.dir === 'out' ? t.amount : -t.amount };
    if (t.type === '수입') return { inc: t.dir === 'in' ? t.amount : -t.amount, exp: 0 };
    return { inc: 0, exp: 0 };
  }
  function summarizePeriod(txs, from, to) {
    var inc = 0, exp = 0, transfer = 0, n = 0, byCat = {}, incCat = {}, perDay = {};
    txs.forEach(function (t) {
      var d = String(t.date).slice(0, 10);
      if (d < from || d >= to) return;
      n++;
      var f = flow(t);
      inc += f.inc; exp += f.exp;
      // 내 계좌끼리 옮긴 돈은 나간 쪽·들어온 쪽 두 줄로 기록돼요. 짝이 있는 것은 나간 쪽만 세어 한 번만 더해요
      if (t.type === '이체' && !isOut(t) && !(t.pair && t.dir === 'in') && !(t.kind === 'card' && t.category === '카드대금' && txs.some(function (o) { return o !== t && o.kind !== 'card' && o.category === '카드대금' && o.amount === t.amount && Math.abs(daysBetween(String(o.date).slice(0, 10), d)) <= 3; }))) transfer += t.amount;
      if (t.type === '지출' && !isOut(t)) {
        var c = byCat[t.category] || (byCat[t.category] = { name: t.category, amount: 0, count: 0 });
        c.amount += f.exp; c.count++;
        perDay[d] = (perDay[d] || 0) + f.exp;
      } else if (t.type === '수입' && !isOut(t)) {
        var ic = incCat[t.category] || (incCat[t.category] = { name: t.category, amount: 0, count: 0 });
        ic.amount += f.inc; ic.count++;
      }
    });
    var daily = [], cum = 0, len = daysBetween(from, to);
    for (var i = 0; i < len; i++) {
      var ds = addDays(from, i), v = perDay[ds] || 0;
      cum += v;
      daily.push({ date: ds, amount: v, cum: cum });
    }
    function sorted(o) { return Object.keys(o).map(function (k) { return o[k]; }).filter(function (x) { return x.amount > 0; }).sort(function (a, b) { return b.amount - a.amount; }); }
    return { from: from, to: to, income: inc, expense: exp, net: inc - exp, transfer: transfer, count: n, byCat: sorted(byCat), incomeByCat: sorted(incCat), daily: daily };
  }
  /**
   * 기간 안의 거래를 카드·통장별로 모아요(내역 탭의 '카드·통장별').
   * 돌려줌: [{ id(계좌ID), name(거래에 적힌 이름), expense(지출, 환불은 뺌), income(수입), moveIn·moveOut(이체로 들어온·나간 돈), count(거래 수) }] — 많이 쓴 곳부터
   */
  function byAccount(txs, from, to) {
    var map = {}, list = [];
    (txs || []).forEach(function (t) {
      var d = String(t.date).slice(0, 10);
      if (d < from || d >= to) return;
      var id = String(t.accountId || ''), key = id || 'n:' + String(t.accountName || '');
      var a = map[key];
      if (!a) { a = map[key] = { id: id, name: String(t.accountName || ''), expense: 0, income: 0, moveIn: 0, moveOut: 0, count: 0 }; list.push(a); }
      var f = flow(t);
      a.expense += f.exp; a.income += f.inc; a.count++;
      if (t.type === '이체' && !isOut(t)) { if (t.dir === 'in') a.moveIn += t.amount; else a.moveOut += t.amount; }
    });
    function vol(x) { return x.income + x.moveIn + x.moveOut; }
    return list.sort(function (x, y) { return y.expense - x.expense || vol(y) - vol(x) || y.count - x.count || (x.name < y.name ? -1 : x.name > y.name ? 1 : 0); });
  }
  /** 순자산: 계좌 잔액 + 보유 자산(주식·코인·금·부동산 등 평가금액) − 갚을 돈 */
  function totals(accounts, holdings, day) {
    var assets = 0, liabilities = 0;
    (accounts || []).forEach(function (a) {
      if (a.include === false || a.kind === '체크카드' || unknownBal(a)) return;
      var b = Number(a.balance) || 0;
      if (a.kind === '신용카드' && b < 0) assets += -b; // 카드사에 더 낸 돈(다음 카드값에서 빼 줌)
      else if (LIABILITY[a.kind]) liabilities += Math.abs(b);
      else if (b < 0) liabilities += -b;
      else assets += b;
    });
    var hold = holdings && holdings.length && MT.Assets ? MT.Assets.total(holdings, day) : 0;
    assets += hold;
    return { assets: assets, liabilities: liabilities, net: assets - liabilities, holdings: hold };
  }
  function summarize(state, opts) {
    opts = opts || {};
    var now = opts.now || new Date(), sd = startDayOf(state.settings);
    var cur = periodBounds(now, sd, opts.offset || 0), prev = periodBounds(now, sd, (opts.offset || 0) - 1);
    var a = summarizePeriod(state.txs, cur.from, cur.to), b = summarizePeriod(state.txs, prev.from, prev.to);
    var today = T.now(now).slice(0, 10);
    var dayIndex = Math.min(Math.max(daysBetween(cur.from, today), 0), a.daily.length - 1);
    var prevSame = b.daily.length ? b.daily[Math.min(dayIndex, b.daily.length - 1)].cum : 0;
    return { totals: totals(state.accounts, state.holdings, today), cur: a, prev: b, curMonth: cur.m, prevMonth: prev.m, dayIndex: dayIndex, prevSameDay: prevSame, isCurrent: !opts.offset };
  }

  /** 이 카드의 카드값이 마지막으로 나간 때(결제일 전에 미리 낸 것은 빼고) */
  function lastBillDate(state, acc) {
    var d = '';
    state.txs.forEach(function (t) { if (t.category === '카드대금' && t.date > d && isBillOf(state, acc, t) && !prepaid(state, acc, t.date, t.amount)) d = t.date; });
    return d;
  }

  /** 카드값 맞춰보기: 마지막 카드값 출금과 그 전 달에 기록된 사용액 비교 */
  function cardCheck(state, acc, extra) {
    if (!acc || acc.kind !== '신용카드') return null;
    if (MT.Bills && MT.Bills.config(acc)) return MT.Bills.checkLast(state, acc, extra); // 결제일을 정한 카드는 그 사용 기간으로 맞춰 봐요
    var last = state.txs.filter(function (t) { return isBillOf(state, acc, t); }).sort(function (x, y) { return x.date < y.date ? -1 : 1; }).pop();
    if (!last || cardsForBill(state.accounts, last.merchant).length !== 1) return null; // 한 회사 카드가 여럿이면 어느 카드 몫인지 결제일 없이는 몰라요
    var y = +last.date.slice(0, 4), m = +last.date.slice(5, 7) - 1;
    if (m < 1) { m = 12; y--; }
    var from = y + '-' + pad(m) + '-01', ny = m === 12 ? y + 1 : y, nm = m === 12 ? 1 : m + 1, to = ny + '-' + pad(nm) + '-01', used = 0;
    // 할부는 그 달 몫만 세요. 합계에서만 뺀 거래(돌려받을 돈 등)도 카드사는 그대로 청구하니 세요
    if (MT.Bills) used = MT.Bills.charges({ pay: 14, start: 1 }, MT.Bills.cardTxs(state, acc, extra), { from: from, to: addDays(to, -1) }).amount;
    return { billDate: last.date, billAmount: last.amount, recorded: used, gap: last.amount - used, from: from, to: to, month: m, label: m + '월분' };
  }

  MT.Ledger = {
    KINDS: KINDS, LIABILITY: LIABILITY, ingest: ingest, updateTx: updateTx, deleteTx: deleteTx, restoreTx: restoreTx, dropImported: dropImported, addManual: addManual,
    summarize: summarize, summarizePeriod: summarizePeriod, byAccount: byAccount, totals: totals, periodBounds: periodBounds, cardCheck: cardCheck, lastBillDate: lastBillDate,
    companyHit: companyHit, cardsForBill: cardsForBill,
    flow: flow, similar: similar, looseSimilar: looseSimilar, origOf: origOf, timeKnown: timeKnown, IMPORT_GAP: IMPORT_GAP, newId: newId, groupOf: groupOf, ruleKeyword: ruleKeyword, addDays: addDays, daysBetween: daysBetween,
    spayAccount: spayAccount, assignSpay: assignSpay, SPAY_MEMO: SPAY_MEMO, VOID_MEMO: VOID_MEMO, VOID: VOID, OUT_ONLY: OUT_ONLY, isOut: isOut, unpaidPart: unpaidPart, owed: owed, shareIn: shareIn, rebalance: rebalance, sideOf: sideOf, isBillOf: isBillOf, unknownBal: unknownBal, recount: recount, freshOwed: freshOwed, onlyLists: onlyLists, groupOf: groupOf,
    setBalances: setBalances, unsetBalances: unsetBalances, sameNo: sameNo, noKeys: noKeys
  };
})(MT);

;
/*
 * 실시간 가계부 — 이용내역 붙여넣기
 * 카드사 앱/홈페이지의 이용내역이나 은행 엑셀을 복사해 붙여넣으면 줄마다 거래로 바꿉니다.
 * 머리줄(거래일자, 가맹점, 이용금액, 출금, 입금, 잔액...)이 있으면 그것을 따르고,
 * 없으면 칸 모양(날짜·숫자·글자)으로 짐작합니다. 알림이 안 오는 카드(롯데카드 등)를 채울 때 씁니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';
  var T = MT.time;

  var H = {
    date: /거래\s*일시|거래\s*일자|이용\s*일시|이용\s*일자|승인\s*일시|승인\s*일자|거래일|이용일|승인일|일자|일시|날짜|date/i,
    time: /^(?:(?:거래|승인|이용|사용|결제)\s*)?(?:시간|시각)$|time/i,
    merchant: /가맹점|이용처|사용처|이용\s*하신\s*곳|상호|거래처|적요|내용|기재\s*내용|받는\s*분|보낸\s*분|merchant|description/i,
    // '출금계좌'·'입금은행'·'입금자명'·'입출금구분'은 금액 칸이 아니에요
    out: /^(?!.*(?:계좌|은행|번호|통장|구분|종류|입출금|[처자인]명?$)).*(?:출금|찾으신|지급|인출|withdraw)/i,
    inn: /^(?!.*(?:계좌|은행|번호|통장|구분|종류|입출금|[처자인]명?$)).*(?:입금|맡기신|deposit)/i,
    billed: /결제\s*원금|청구\s*금액|결제\s*하실\s*금액|결제\s*예정\s*금액|할인\s*후\s*금액/,
    amount: /이용\s*금액|승인\s*금액|결제\s*금액|거래\s*금액|금액|amount/i,
    balance: /잔액|잔고|balance/i,
    inst: /할부|결제\s*방법|이용\s*구분/,
    state: /상태|취소|승인\s*구분|구분|거래\s*종류/,
    // 은행 내역에서 상대 이름이 들어 있는 칸(적요 칸에는 '체크카드'·'타행이체'처럼 방법만 적힌 은행이 많아요)
    party: /보낸|받는|의뢰인|수취인|송금인|입금자|거래처|기재\s*내용|내용|상호|가맹점|이용처|사용처/
  };

  function cellsOf(line) {
    var c = line.indexOf('\t') >= 0 ? line.split('\t') : line.split(/\s{2,}|\s*\|\s*/);
    return c.map(function (x) { return String(x).replace(/^["\s]+|["\s]+$/g, ''); });
  }
  function isMoney(s) { return /^[-+]?\(?[\d,]+(?:\.\d+)?\)?\s*원?$/.test(String(s).trim()) && /\d/.test(s); }
  function money(s) {
    var t = String(s).trim(), neg = /^-|^\(.*\)$/.test(t);
    var n = Number(t.replace(/[^\d.]/g, ''));
    return isFinite(n) ? (neg ? -n : n) : null;
  }
  function parseDate(s, now) {
    var t = String(s || '').trim(), m, ref = T.kst(now || new Date());
    if ((m = /^(20\d{2})\s*[.\-\/년]\s*(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})(?:\s*일)?(?:\s*\([^)]*\))?(?:\s+(\d{1,2}):(\d{2})(?::\d{2})?)?/.exec(t))) {
      return { y: +m[1], m: +m[2], d: +m[3], h: m[4] ? +m[4] : null, mi: m[5] ? +m[5] : null };
    }
    if ((m = /^(20\d{2})(\d{2})(\d{2})(?:\s*(\d{2}):?(\d{2}))?$/.exec(t))) return { y: +m[1], m: +m[2], d: +m[3], h: m[4] ? +m[4] : null, mi: m[5] ? +m[5] : null };
    if ((m = /^(\d{2})[.\-\/](\d{1,2})[.\-\/](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?$/.exec(t))) return { y: 2000 + +m[1], m: +m[2], d: +m[3], h: m[4] ? +m[4] : null, mi: m[5] ? +m[5] : null };
    if ((m = /^(\d{1,2})[.\-\/](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?$/.exec(t))) {
      var y = ref.y;
      if (Date.UTC(y, +m[1] - 1, +m[2]) - Date.UTC(ref.y, ref.m - 1, ref.d) > 2 * 86400000) y--;
      return { y: y, m: +m[1], d: +m[2], h: m[3] ? +m[3] : null, mi: m[4] ? +m[4] : null };
    }
    return null;
  }
  function parseTime(s) { var m = /(\d{1,2}):(\d{2})/.exec(String(s || '')); return m ? { h: +m[1], mi: +m[2] } : null; }

  function headerMap(cells) {
    var map = { party: [] }, score = 0;
    cells.forEach(function (c, i) {
      var k = String(c).replace(/\s+/g, '');
      if (!k || k.length > 14) return;
      if (/기록\s*사항/.test(k)) map.party.unshift(i);   // 농협: '거래내용'에는 '체크·전자금융' 같은 방법만, 상대 이름은 '거래기록사항'에 있어요
      else if (H.party.test(k)) map.party.push(i);
      if (/취소여부/.test(k)) map.isVoid = i;
      if (map.date === undefined && H.date.test(k)) { map.date = i; score++; return; }
      if (map.time === undefined && H.time.test(k)) { map.time = i; return; }
      if (map.balance === undefined && H.balance.test(k)) { map.balance = i; score++; return; }
      if (map.out === undefined && H.out.test(k)) { map.out = i; score++; return; }
      if (map.inn === undefined && H.inn.test(k)) { map.inn = i; score++; return; }
      if (map.billed === undefined && H.billed.test(k)) { map.billed = i; return; }
      if (map.amount === undefined && H.amount.test(k)) { map.amount = i; score++; return; }
      if (map.inst === undefined && H.inst.test(k)) { map.inst = i; return; }
      if (map.merchant === undefined && H.merchant.test(k)) { map.merchant = i; score++; return; }
      if (map.state === undefined && H.state.test(k)) { map.state = i; return; }
    });
    return score >= 2 && map.date !== undefined ? map : null;
  }

  // 카드 청구서의 '이용금액 → 할인 뒤 결제금액'. 실제로 내는 돈은 할인 뒤 금액이에요 (롯데카드 청구할인 등).
  // 둘째 금액이 첫째보다 크지 않고 절반 이상일 때만 할인으로 봐요. 할부 줄은 둘째가 이번 달 낼 원금이라 쓰지 않아요.
  function billedOf(a, b, inst) {
    if (b === null || b === undefined || !a || inst) return null;
    var x = Math.abs(a), y = Math.abs(b);
    return y > 0 && y < x && y >= x * 0.5 ? y : null;
  }
  function comma(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
  function isInstallment(v) { v = String(v || '').trim(); return !!v && !/^일시불$/.test(v) && /\d/.test(v); }

  var SKIP_TEXT = /^(?:일시불|할부|국내|해외|승인|정상|완료|매입|취소|체크|신용|본인|가족|\d+개월|원|KRW)$/;

  // 캡처 사진 여러 장을 한 번에 읽으면 화면이 장 사이에 이 줄을 넣어요.
  // 장마다 따로 읽고, 앞 장과 겹쳐 찍힌 거래는 한 번만 넣어요.
  var PART_LINE = '--- 다음 캡처 ---';
  var RE_PART = /^\s*-{2,}\s*다음\s*캡처\s*-{2,}\s*$/;

  /**
   * 붙여넣은 표 → 줄 목록 [{ date, dir, amount, merchant, balance, installment, cancel, raw, key }]
   * opts: { now, kind: 'card' | 'bank' } — 카드 이용내역이면 모두 지출, 은행이면 출금/입금 칸으로 구분
   * 여러 장 캡처면 { parts: 장 수, overlap: 겹쳐서 한 번만 센 건수 } 도 돌려줘요.
   * 날짜별 목록 화면(롯데카드 '이용금액' 등)이면 dayList: true, 넣지 않을 줄은 dropped 에 까닭과 함께 담아요.
   * 장마다 읽은 결과는 sheets: [{ rows: 읽은 거래 수, from, to }] 에 있어요.
   */
  function parseTable(text, opts) {
    opts = opts || {};
    var parts = [], cur = [];
    String(text || '').replace(/\r\n?/g, '\n').split('\n').forEach(function (l) {
      if (RE_PART.test(l)) { parts.push(cur.join('\n')); cur = []; } else cur.push(l);
    });
    parts.push(cur.join('\n'));
    parts = parts.filter(function (p) { return p.trim(); });
    var tbs = parts.map(function (p) { return parseOne(p, opts); });
    var days = tbs.filter(function (t) { return t.dayList; }), plain = tbs.filter(function (t) { return !t.dayList; });
    var res;
    if (!days.length) {
      if (tbs.length <= 1) res = tbs[0] || { rows: [], skipped: 0, header: false };
      else {
        var rows = [], pool = [], overlap = 0, skipped = 0, capture = false, header = false;
        tbs.forEach(function (tb) {
          var used = [], fresh = [];
          skipped += tb.skipped; capture = capture || !!tb.capture; header = header || tb.header;
          tb.rows.forEach(function (r) {
            // 앞 장들에서 이미 읽은 거래(같은 날·같은 금액·비슷한 가게)면 겹쳐 찍힌 것이에요.
            // 한 장 안에서는 짝을 한 번씩만 지어서, 같은 장에 똑같은 거래가 두 번 있으면 둘 다 남아요.
            for (var i = 0; i < pool.length; i++) {
              if (!used[i] && sameRow(pool[i], r)) { used[i] = true; overlap++; return; }
            }
            rows.push(r); fresh.push(r);
          });
          pool = pool.concat(fresh);
        });
        res = { rows: rows, skipped: skipped, header: header, capture: capture, parts: tbs.length, overlap: overlap };
      }
    } else {
      res = stitchDays(days);
      // 날짜별 목록과 다른 모양(청구서 캡처 등)이 섞였으면, 목록에 이미 있는 거래는 빼고 붙여요
      plain.forEach(function (tb) {
        tb.rows.forEach(function (r) {
          if (res.rows.some(function (o) { return sameRow(o, r); })) { res.overlap++; return; }
          res.rows.push(r);
        });
      });
      res.parts = tbs.length;
    }
    if (!isBank(opts)) { lone(res); daySum(res); }
    notYet(res, opts);
    // 장마다 읽은 거래 수와 날짜 (날짜 없는 위쪽 줄은 여러 장을 맞춘 뒤에 정해져요)
    res.sheets = tbs.map(function (t) {
      var ds = t.rows.map(function (r) { return t.dayList ? r.day || '' : String(r.date).slice(0, 10); }).filter(function (d) { return d; }).sort();
      return { rows: t.rows.length, from: ds[0] || '', to: ds[ds.length - 1] || '' };
    });
    keyRows(res.rows);
    if (res.dropped) keyRows(res.dropped);
    return res;
  }

  /** 카드: 날짜 머리글 밑에 적힌 '그날 합계'가 거래로 읽힌 것. 그날 첫 줄 금액이 나머지 합과 같고 이름이 없거나 '총 2건'이면 빼고, 이름이 한 칸 밀렸으면 되돌려요 */
  function daySum(res) {
    var by = {}, order = [];
    res.rows.forEach(function (r) { var d = String(r.date).slice(0, 10); if (!by[d]) { by[d] = []; order.push(d); } by[d].push(r); });
    var hit = order.filter(function (d) { var l = by[d], s = 0; l.slice(1).forEach(function (r) { s += r.amount; }); return l.length > 1 && l[0].amount === s && (!l[0].merchant || /^총?\s*\d+\s*건$/.test(l[0].merchant) || !l[1].merchant); });
    if (hit.length < Math.max(1, 0.6 * order.length)) return;
    hit.forEach(function (d) { var l = by[d], gone = l[0]; if (l[0].merchant && !/^총?\s*\d+\s*건$/.test(l[0].merchant)) { l[0].amount = l[1].amount; gone = l[1]; } res.rows.splice(res.rows.indexOf(gone), 1); });
  }

  /** 카드: '취소'라고만 적힌 한 줄(금액은 +)은 그 결제가 없던 일이 된 것이에요. 승인 줄이 따로 있을 때만 환불로 세고, 없으면 넣지 않아요 */
  function lone(res) {
    var used = [];
    var gone = res.rows.filter(function (r) { if (!r.cancel || !r.undone) return false; var i = -1; res.rows.some(function (o, k) { if (o !== r && !o.cancel && o.dir === 'out' && o.amount === r.amount && used.indexOf(k) < 0 && MT.Ledger.looseSimilar(o.merchant || '', r.merchant || '')) { i = k; return true; } return false; }); if (i >= 0) { used.push(i); return false; } return true; });
    if (!gone.length) return;
    res.rows = res.rows.filter(function (r) { return gone.indexOf(r) < 0; });
    res.dropped = (res.dropped || []).concat(gone.map(function (r) { return { reason: 'cancel', date: r.date, time: r.timeKnown ? r.date.slice(11) : '', merchant: r.merchant, amount: r.amount, raw: r.raw || '', dir: 'out' }; }));
  }

  /** 아직 오지 않은 날(예금 만기일, 다음 납입일)은 거래가 아니라서 빼 둬요. 자정 무렵과 시차를 생각해 하루는 봐줘요 */
  function notYet(res, opts) {
    var k = MT.time.kst(opts.now || new Date()), last = MT.time.fromMs(MT.time.toMs(k.y + '-' + MT.time.pad(k.m) + '-' + MT.time.pad(k.d) + ' 12:00') + 86400000).slice(0, 10);
    var late = res.rows.filter(function (r) { return String(r.date || '').slice(0, 10) > last; });
    if (!late.length) return;
    res.rows = res.rows.filter(function (r) { return late.indexOf(r) < 0; });
    res.dropped = (res.dropped || []).concat(late.map(function (r) {
      return { reason: 'future', date: r.date, time: r.timeKnown ? r.date.slice(11) : '', merchant: r.merchant, amount: r.amount, raw: r.raw || '', dir: r.dir };
    }));
  }

  // 화면과 서버가 같은 글을 읽어 같은 줄을 가리킬 수 있게 줄마다 이름표를 붙여요 (고른 줄만 넣기)
  function keyRows(rows) {
    var n = {};
    rows.forEach(function (r) {
      var k = String(r.date || '') + '|' + r.amount + '|' + MT.squash(r.merchant || '');
      n[k] = (n[k] || 0) + 1;
      r.key = k + '#' + n[k];
    });
  }

  function sameRow(a, b) {
    if (String(a.date).slice(0, 10) !== String(b.date).slice(0, 10) || a.dir !== b.dir || a.amount !== b.amount) return false;
    if (a.orig && b.orig && a.orig !== b.orig) return false;
    if (known(a.balance) && known(b.balance) && a.balance !== b.balance) return false; // 통장 내역은 잔액까지 같아야 같은 거래예요
    // 캡처 가장자리에서 글자가 잘려 다르게 읽힐 수 있어서 느슨하게 비교해요 (피클플러스 → 디클플러스)
    return !MT.squash(a.merchant) || !MT.squash(b.merchant) || MT.Ledger.looseSimilar(a.merchant, b.merchant);
  }

  function known(v) { return v !== null && v !== undefined && v !== ''; }
  /** 통장·페이 내역인지. 카드 목록과 달리 '-'가 나간 돈이고 잔액이 있어요 */
  function isBank(opts) { return opts.kind === 'bank' || opts.kind === 'pay'; }

  function parseOne(text, opts) {
    var lines = String(text || '').split('\n').filter(function (l) { return l.trim(); });
    if (looksDayList(lines)) return fromDayList(lines, opts);
    var map = null, rows = [], skipped = 0, bank = isBank(opts);
    var head = lines.some(function (l) { return !!headerMap(cellsOf(l)); });
    if (bank && !head) {
      // 머리줄 없는 통장 내역: 칸이 나뉜 표면 칸 자리로, 아니면(앱 화면 캡처) 줄마다 무엇이 있는지 보고 읽어요
      var tab = fromBankTable(lines, opts), list = tab ? null : MT.BankList.parse(lines, opts);
      if (tab) return tab;
      if (list.rows.length) return list;
    }
    lines.forEach(function (line) {
      var cells = cellsOf(line);
      if (!map) { var hm = headerMap(cells); if (hm) { map = hm; return; } }
      var r = map ? fromMapped(cells, map, opts) : fromGuess(cells, opts);
      if (r) { r.raw = line.trim(); rows.push(r); } else skipped++;
    });
    if (map && bank) { bankDirs(rows); return { rows: rows, skipped: skipped, header: true }; }
    if (!map) {
      // 표 모양으로 못 읽었으면, 캡처 사진에서 뽑은 글처럼 칸이 줄마다 흩어진 모양으로 다시 읽어 봐요
      var rec = fromRecords(lines, opts);
      // 다른 카드사 앱의 날짜별 목록('12월 20일' 머리글 아래 가게·금액, 결제 방법 글자 없음)
      if (!bank && (!rec.length && !rows.length || Math.max(rec.length, rows.length) < 2 && lines.some(function (l) { return RE_DAY_KO.test(l.replace(/\s+/g, ' ').trim()) || RE_DAY_REL.test(l.trim()); }))) { // 하나도 못 읽었으면(날짜가 '12/18'·'26.12.18'·'12.18(금)'·'12월 18일 10:11') 통장 목록 읽는 법으로 한 번 더
        var any = MT.BankList.parse(lines, opts);
        if (any.rows.length > Math.max(rec.length, rows.length)) return any;
      }
      // 마지막 날짜에 이름이나 금액이 없으면 '이름이 먼저, 날짜가 뒤'인 화면을 한 칸씩 밀려 읽은 것이에요. 은행 목록 해석기로 다시 읽어요
      if (!bank && rec.shift) { var again = MT.BankList.parse(lines, opts); if (again.rows.length >= rec.length && again.rows.every(function (r) { return r.merchant && r.amount; })) return again; rec.forEach(function (r) { r.doubt = r.doubt || 'shift'; }); }
      if (rec.length > rows.length) return { rows: rec, dropped: rec.fx && rec.fx.length ? rec.fx : undefined, skipped: 0, header: false, capture: true };
    }
    return { rows: rows, skipped: skipped, header: !!map };
  }

  /** 표로 읽은 통장 줄의 입금/출금을 정하고(말 → 부호 → 잔액), 모르는 줄은 확인받게 표시해요 */
  function bankDirs(rows) {
    var open = rows.filter(function (r) { return !r.sureDir; });
    if (open.length) MT.BankList.settle(rows, 'amount', 'balance');
    rows.forEach(function (r) {
      if (!r.dir) { r.dir = 'out'; r.doubt = 'dir'; }
      delete r.word; delete r.sign; delete r.sureDir; delete r.byList;
    });
  }
  /**
   * 머리줄 없이 칸만 나뉜 통장 내역(은행 엑셀에서 가운데만 복사한 것 등). 숫자 칸이 셋이면 출금·입금·잔액, 둘이면 금액·잔액이에요.
   * 날짜가 있는 줄이 두 줄 이상이고 칸 수가 비슷할 때만 읽어요. 아니면 null
   */
  function fromBankTable(lines, opts) {
    var tabbed = lines.filter(function (l) { return /\t|\|/.test(l) && cellsOf(l).length >= 4; });
    if (!tabbed.length || tabbed.length < lines.length * 0.6) return null;
    var list = [], skipped = lines.length - tabbed.length;
    tabbed.forEach(function (l) {
      var c = cellsOf(l), di = -1, dt = null;
      for (var i = 0; i < c.length && di < 0; i++) { dt = parseDate(c[i], opts.now); if (dt) di = i; }
      if (di < 0) { skipped++; return; }
      list.push({ c: c, di: di, dt: dt, raw: l.trim() });
    });
    if (!list.length) return null;
    // 숫자가 들어 있는 칸 자리 (비었거나 0 이거나 '-' 인 것은 다른 줄에 숫자가 있으면 숫자 칸)
    var width = 0, cols = [], n = list.length;
    list.forEach(function (x) { width = Math.max(width, x.c.length); });
    for (var k = 0; k < width; k++) {
      var num = 0, other = 0;
      list.forEach(function (x) {
        var v = k === x.di ? '날짜' : String(x.c[k] === undefined ? '' : x.c[k]).trim();
        if (v === '' || v === '-') return;
        if (isMoney(v) && !/^0\d/.test(v) && (/[,원]/.test(v) || /^[-+]?\d{1,9}$/.test(v))) num++; else other++;
      });
      if (num && !other) cols.push(k);
    }
    if (!cols.length) return null;
    var val = function (x, k) { var v = k === undefined ? null : money(String(x.c[k] === undefined ? '' : x.c[k]).trim()); return v; };
    // 두 칸 가운데 하나에만 돈이 있으면 출금·입금 칸이에요
    var split = function (a, b) { return list.every(function (x) { return !val(x, a) !== !val(x, b); }); };
    var outAt, inAt, amtAt, balAt;
    if (cols.length >= 3 && split(cols[0], cols[1])) { outAt = cols[0]; inAt = cols[1]; balAt = cols[2]; }
    else if (cols.length === 2 && n > 1 && split(cols[0], cols[1])) { outAt = cols[0]; inAt = cols[1]; }
    else { amtAt = cols[0]; balAt = cols[1]; }
    var rows = list.map(function (x) {
      var o = outAt === undefined ? 0 : val(x, outAt), i2 = inAt === undefined ? 0 : val(x, inAt), a = o || i2 || val(x, amtAt) || 0;
      var tm = null, words = '', texts = [];
      x.c.forEach(function (v, k) {
        v = String(v || '').trim();
        if (k === x.di || !v || cols.indexOf(k) >= 0) return;
        if (!tm && /^\d{1,2}:\d{2}(?::\d{2})?$/.test(v)) { tm = parseTime(v); return; }
        var w = v.replace(/\s+/g, '');
        if (MT.BankList.W_OUT.test(w)) words = words || 'out'; else if (MT.BankList.W_IN.test(w)) words = words || 'in';
        if (/[가-힣A-Za-z]/.test(v)) texts.push(v);
      });
      var name = texts.filter(function (t) { return !MT.BankList.isWord(t); })[0] || texts.filter(function (t) { return !/^(?:출금|입금|지급)$/.test(t); })[0] || '';
      return {
        date: finish(x.dt, tm, opts), dir: '', amount: Math.round(Math.abs(a)), orig: null, cancel: false, merchant: name, balance: balAt === undefined ? null : val(x, balAt), installment: '',
        word: o ? 'out' : i2 ? 'in' : words, sign: a < 0 ? -1 : /^\+/.test(String(x.c[amtAt] || '')) ? 1 : 0, byCol: outAt !== undefined, timeKnown: x.dt.h !== null || !!tm, raw: x.raw
      };
    }).filter(function (r) { return r.date && r.amount > 0; });
    if (!rows.length) return null;
    // 출금 칸이 왼쪽이라고 보고 읽었는데 잔액이 거꾸로 움직이면 두 칸을 바꿔요(입금 칸이 왼쪽인 은행)
    if (outAt !== undefined && balAt !== undefined) {
      var ch = MT.BankList.chain(rows, 'amount', 'balance'), ok = 0, no = 0;
      rows.forEach(function (r, i) { if (ch.dir[i]) { if (ch.dir[i] === r.word) ok++; else no++; } });
      if (no > ok) rows.forEach(function (r) { r.word = r.word === 'out' ? 'in' : 'out'; });
    }
    rows.forEach(function (r) { delete r.byCol; });
    bankDirs(rows);
    return { rows: rows, skipped: skipped, header: false };
  }

  function finish(dt, tm, opts) {
    if (!dt) return null;
    var h = dt.h, mi = dt.mi;
    if (h === null && tm) { h = tm.h; mi = tm.mi; }
    if (h === null) { h = 12; mi = 0; }
    if (dt.m < 1 || dt.m > 12 || dt.d < 1 || dt.d > 31) return null;
    return dt.y + '-' + T.pad(dt.m) + '-' + T.pad(dt.d) + ' ' + T.pad(h) + ':' + T.pad(mi);
  }

  function fromMapped(c, map, opts) {
    var when = parseDate(c[map.date], opts.now), clock = map.time !== undefined ? parseTime(c[map.time]) : null;
    var date = finish(when, clock, opts);
    if (!date) return null;
    var out = map.out !== undefined ? money(c[map.out]) : null;
    var inn = map.inn !== undefined ? money(c[map.inn]) : null;
    var amt = map.amount !== undefined ? money(c[map.amount]) : null;
    var stateTxt = map.state !== undefined ? String(c[map.state] || '') : '';
    var cancel = /취소|환불/.test(stateTxt) || c.some(function (v, i) { return i !== map.merchant && (map.party || []).indexOf(i) < 0 && RE_ROW_CANCEL.test(String(v || '').trim()); }) || map.isVoid !== undefined && /^(?:Y|예)$/i.test(String(c[map.isVoid] || '').trim());
    var dir, amount;
    if (isBank(opts)) return bankRow();
    if (out || inn) { if (out > 0) { dir = 'out'; amount = out; } else { dir = 'in'; amount = inn; } }
    else if (amt !== null && amt !== 0) {
      dir = (amt < 0 || cancel) ? 'in' : 'out'; amount = Math.abs(amt); if (amt < 0) cancel = true;
    } else return null;
    var minus = amt < 0;
    if (!(amount > 0)) return null;
    var inst = map.inst !== undefined ? String(c[map.inst] || '').trim() : '';
    var billed = map.billed !== undefined ? billedOf(amount, money(c[map.billed]), isInstallment(inst)) : null;
    var orig = null;
    if (billed) { orig = Math.round(amount); amount = billed; }
    return {
      date: date, dir: dir, amount: Math.round(amount), orig: orig, cancel: cancel && dir === 'in', undone: cancel && !minus && dir === 'in',
      merchant: map.merchant !== undefined ? String(c[map.merchant] || '').trim() : '',
      balance: map.balance !== undefined ? money(c[map.balance]) : null,
      installment: map.inst !== undefined ? String(c[map.inst] || '').trim() : ''
    };
    // 통장 줄: 출금·입금 칸이 있으면 그대로, 금액 칸 하나면 '거래구분' 글자나 부호로 (모르면 나중에 잔액으로)
    function bankRow() {
      var a = out || inn || amt, word = out > 0 ? 'out' : inn > 0 ? 'in' : '';
      if (!a) return null;
      if (!word) c.forEach(function (v, i) {
        var w = String(v || '').replace(/\s+/g, '');
        if (word || i === map.date || !w) return;
        if (MT.BankList.W_OUT.test(w)) word = 'out'; else if (MT.BankList.W_IN.test(w)) word = 'in';
      });
      // 이름: 보낸/받는 분·내용 칸이 먼저, 비었거나 '체크카드'처럼 방법만 적혔으면 다른 글 칸
      var names = (map.party || []).concat(map.merchant !== undefined ? [map.merchant] : []).map(function (i) { return String(c[i] || '').trim(); }).filter(String);
      var name = names.filter(function (v) { return !MT.BankList.isWord(v) && /[가-힣A-Za-z]/.test(v); })[0] || names[0] || '';
      return {
        date: date, dir: '', amount: Math.round(Math.abs(a)), orig: null, cancel: false, merchant: name, balance: map.balance !== undefined && String(c[map.balance] || '').trim() ? money(c[map.balance]) : null, installment: '',
        word: word, sign: word ? 0 : a < 0 ? -1 : /^\s*\+/.test(String(c[map.amount] || '')) ? 1 : 0, timeKnown: when.h !== null || !!clock
      };
    }
  }

  function fromGuess(c, opts) {
    var di = -1, dt = null, i;
    for (i = 0; i < c.length; i++) { dt = parseDate(c[i], opts.now); if (dt) { di = i; break; } }
    if (di < 0) return null;
    var tm = null, nums = [], texts = [], cancel = false, inst = '';
    for (i = 0; i < c.length; i++) {
      if (i === di) continue;
      var v = String(c[i] || '').trim();
      if (!v) continue;
      if (!tm && /^\d{1,2}:\d{2}(?::\d{2})?$/.test(v)) { tm = parseTime(v); continue; }
      if (isMoney(v)) { nums.push(money(v)); continue; }
      if (/취소|환불/.test(v) && v.length <= 6) { cancel = true; continue; }
      if (/^(?:일시불|\d{1,2}\s*개월)$/.test(v)) { inst = v; continue; }
      if (SKIP_TEXT.test(v) || /^\d+$/.test(v)) continue;
      texts.push(v);
    }
    if (!nums.length) return null;
    var amt = nums[0];
    var dir = (amt < 0 || cancel) ? 'in' : 'out';
    if (isBank(opts)) dir = amt < 0 ? 'out' : /^\s*\+/.test(c.filter(isMoney)[0] || '') ? 'in' : 'out';
    return {
      date: finish(dt, tm, opts), dir: dir, amount: Math.round(Math.abs(amt)), cancel: !isBank(opts) && dir === 'in', undone: !isBank(opts) && cancel && amt > 0,
      merchant: texts[0] || '', balance: isBank(opts) && nums.length > 1 ? nums[nums.length - 1] : null, installment: inst
    };
  }

  // ---- 캡처 사진에서 뽑은 글 (갤럭시 '텍스트 추출', 구글 렌즈 등) ------------------------------
  // 표의 칸이 줄마다 흩어져 나와요:  12.3 / 카카오T일반택시_0 / 10,000 / 9,900
  // 날짜가 나올 때마다 새 거래를 시작하고, 다음 날짜까지 나온 글은 가게 이름, 금액은 첫 번째 것(이용금액)을 씁니다.
  // 소계·합계 줄이 나오면 그 거래를 닫고 다음 날짜까지는 무시해요.
  var RE_TOTAL = /소계|합계|총(?:액|계|금액|이용)|결제(?:예정|하실)|청구(?:금액|예정)|납부(?:금액|하실)/;
  var RE_REC_DATE = /^(?:20\d{2}[.\-\/]\d{1,2}[.\-\/]\d{1,2}|\d{1,2}[.\-]\d{1,2})\.?$/;
  var RE_REC_MONEY = /^[-+]?\(?\d{1,3}(?:,\d{3})+\)?원?$|^[-+]?\d+원$/;
  var RE_REC_SKIP = /^(?:이용일자?|이용일시|이용가맹점|가맹점명?|이용금액|결제원금|청구금액|결제금액|할부개월|할부|회차|수수료|이자|혜택|적립|포인트|구분|상세내역|청구요약|회원안내|이용내역|TOP|원)$/i;

  var FX = '(?:US\\$|USD|\\$|EUR|€|JPY|¥|￥|GBP|£|CNY|HKD|SGD|THB|VND|TWD|AUD|CAD)', RE_FX = new RegExp('\\(?\\s*' + FX + '\\s*\\d[\\d,]*(?:\\.\\d+)?\\s*\\)?|\\(?\\s*\\d[\\d,]*(?:\\.\\d+)?\\s*(?:' + FX + '|달러|유로|위안|엔)(?![A-Za-z가-힣])\\s*\\)?', 'g');
  var RE_UNDER = /^(?:부분\s*취소|(?:즉시|청구|현장)?\s*할인|포인트|적립|캐시백|수수료|\d{1,2}\s*개월\s*(?:\(\s*\d+\s*(?:회차?)?\s*\))?|\d+\s*회차|이번\s*달)(?:\s*(?:사용|차감|금액|예정|적립|청구))*\s*[-−+]?[\d,]+\s*(?:원|P|점)?$/;
  function stripFx(s) { RE_FX.lastIndex = 0; s = String(s).replace(RE_FX, ' '); RE_FX.lastIndex = 0; return s; }
  // '머니 16,100원 + 포인트 500원'처럼 한 결제를 무엇으로 냈는지 적은 줄도 딸린 줄이에요
  function isUnder(s) { s = String(s).replace(/\s+/g, ' ').trim(); return RE_UNDER.test(s.replace(/(\d\s?(?:원|P|점))\s*(?:사용|차감|적립|할인|부과)$/, '$1')) && !/[-−+]\s?\d/.test(s) || /^\S{1,8}\s?[\d,]+\s?(?:원|P|점)\s?[+·ㆍ\/]\s?\S{1,8}\s?[\d,]+\s?(?:원|P|점)$/.test(s); }
  function fromRecords(lines, opts) {
    var recs = [], cur = null;
    lines.forEach(function (line) {
      var flat = line.replace(/\s+/g, '');
      if (RE_PERIOD.test(line) || RE_ASOF.test(line)) return; // 화면 제목 '12.01 ~ 12.16 이용금액'의 날짜는 거래 날짜가 아니에요
      if (RE_TOTAL.test(flat)) { cur = null; return; }
      if (RE_REC_SKIP.test(flat)) return;
      if (cur && RE_UNDER.test(line.trim())) return;
      if (RE_FX.test(line)) { RE_FX.lastIndex = 0; line = line.replace(RE_FX, ' '); if (cur) cur.fx = true; } RE_FX.lastIndex = 0;
      if (!line.trim()) return;
      line.trim().split(/\s+/).forEach(function (w) {
        if (RE_REC_DATE.test(w)) {
          var dt = parseDate(w.replace(/\.$/, ''), opts.now);
          if (dt && dt.m >= 1 && dt.m <= 12 && dt.d >= 1 && dt.d <= 31) { cur = { dt: dt, texts: [], nums: [], tm: null, cancel: false, inst: '' }; recs.push(cur); return; }
        }
        if (!cur) return;
        if (/^\d{1,2}:\d{2}(?::\d{2})?$/.test(w)) { if (!cur.tm) cur.tm = parseTime(w); return; }
        if (RE_REC_MONEY.test(w)) { cur.nums.push(money(w)); return; }
        if (/^(?:취소|환불|(?:승인|매입|결제|전체|거래|이용)취소)/.test(w)) { cur.cancel = true; return; }
        if (/^(?:일시불|\d{1,2}개월)$/.test(w)) { cur.inst = w; return; }
        if (/^\d{1,2}\/\d{1,2}$/.test(w)) { cur.inst = w; return; } // 할부 회차(1/3)
        if (SKIP_TEXT.test(w) || RE_REC_SKIP.test(w)) return;
        // 휴대폰 아래 단추(|||, <)나 화면 가장자리 조각처럼 글자·숫자가 없는 것, 영어 한 글자는 가게 이름이 아니에요
        if (!/[가-힣ㄱ-ㅎㅏ-ㅣᄀ-ᇿA-Za-z0-9]/.test(w) || /^[A-Za-z]$/.test(w)) return;
        // '공영주차 900'처럼 쉼표도 '원'도 없는 1,000원 미만: 다른 금액이 끝내 안 나오면 이 숫자를 금액으로 보고 물어봐요
        if (!cur.small && cur.texts.length && /^[1-9]\d0$/.test(w)) { cur.small = Number(w); cur.smallAt = cur.texts.length; }
        cur.texts.push(w);
      });
    });
    // 날짜·가게가 먼저 다 나오고 금액이 뒤에 몰려 나온 경우(칸을 세로로 읽은 경우)
    var n = recs.length, last = recs[n - 1];
    if (n >= 2 && recs.slice(0, -1).every(function (r) { return !r.nums.length; }) && last.nums.length >= n) {
      var pool = last.nums.slice(), pairs = pool.length >= 2 * n;
      // 금액이 '이용금액, 청구금액' 짝으로 나왔는지(둘째가 첫째보다 조금 작거나 같음) 봐요
      for (var i = 0; pairs && i < n; i++) pairs = pool[2 * i + 1] <= pool[2 * i] && pool[2 * i + 1] >= pool[2 * i] * 0.8;
      recs.forEach(function (r, k) { r.nums = pairs ? [pool[2 * k], pool[2 * k + 1]] : pool.length >= 2 * n ? [pool[k], pool[n + k]] : [pool[k]]; });
    }
    recs.forEach(function (r) { if (!r.nums.length && r.small && !r.fx) { r.nums = [r.small]; r.texts = r.texts.slice(0, r.smallAt); r.ask = true; } });
    var shift = n >= 2 && (!last.texts.length || !last.nums.length) && recs.slice(0, -1).every(function (r) { return r.texts.length && r.nums.length; });
    var done = recs.filter(function (r) { return r.nums.length && r.nums[0]; }).map(function (r) {
      var amt = r.nums[0], bank = isBank(opts), dir = bank ? (amt < 0 ? 'out' : 'in') : (amt < 0 || r.cancel) ? 'in' : 'out';
      var billed = !bank ? billedOf(amt, r.nums[1], isInstallment(r.inst)) : null;
      return {
        date: finish(r.dt, r.tm, opts), dir: dir, amount: Math.round(billed || Math.abs(amt)), orig: billed ? Math.round(Math.abs(amt)) : null, timeKnown: !!r.tm, cancel: !bank && dir === 'in', undone: !bank && r.cancel && amt > 0,
        // 왼쪽이 잘린 가게 이름은 앞에 떨어진 자모가 붙어 읽혀요 (ᅡ카오T일반택시 → 카오T일반택시)
        merchant: r.texts.join(' ').replace(/^[|:·\-\s]+|[|:·\-\s]+$/g, '').replace(/^[ᄀ-ᇿ㄰-㆏]+\s*/, ''), balance: null, installment: r.inst, doubt: r.ask ? 'small' : '',
        raw: [r.dt.m + '.' + r.dt.d].concat(r.texts, r.nums.map(String)).join(' ')
      };
    }).filter(function (r) { return r.date; });
    done.shift = shift; done.fx = recs.filter(function (r) { return r.fx && !r.nums.length; }).map(function (r) { return { reason: 'foreign', date: finish(r.dt, r.tm, opts), time: '', merchant: r.texts.join(' '), amount: null, raw: r.texts.join(' '), dir: 'out' }; }); return done;
  }

  // ---- 날짜별 이용내역 목록 (롯데카드 LOCA '12.01 ~ 12.16 이용금액' 화면 등) --------------------------
  //   12월 15일 화요일            ← 날짜 머리글: 그 아래 거래는 모두 이 날짜
  //   카카오T일반택시_0   10,000원  ← 가게 · 금액
  //   09:00 | 일시불              ← 시각 · 결제 방법
  //   LIKIT ALL 카드(*123)        ← 카드
  //   취소                        ← 있으면 취소된 결제 (가승인·선승인은 늘 취소돼요)
  // 구글이 읽은 글에서는 금액이 시각·카드 줄 뒤로 밀려 나오기도 하고, 상태표시줄·광고·화면에 떠 있는 LOCA 단추 글자가 끼어들어요.
  // 사진 맨 위에서 날짜 머리글보다 먼저 나온 거래는 날짜가 앞 사진에 있어서, 여러 장을 맞춰 본 뒤에 날짜를 정해요.
  var WDAY = '(?:\\s*\\(?\\s*[월화수목금토일]\\s*(?:요일)?\\s*\\)?)';
  var RE_DAY_KO = new RegExp('^(?:(20\\d{2})\\s*년\\s*)?(\\d{1,2})\\s*월\\s*(\\d{1,2})\\s*일' + WDAY + '?(?:\\s*(?:총\\s*)?\\d+\\s*건)?(?:\\s*[-−+]?\\s*\\d{1,3}(?:,\\d{3})*\\s*원)?$');
  var RE_DAY_NUM = new RegExp('^(?:(20\\d{2})\\s*[.\\-\\/]\\s*)?(\\d{1,2})\\s*[.\\-\\/]\\s*(\\d{1,2})\\s*\\.?' + WDAY + '(?:\\s*(?:총\\s*)?\\d+\\s*건)?(?:\\s*[-−+]?\\s*\\d{1,3}(?:,\\d{3})*\\s*원)?$');
  var RE_DAY_REL = /^(오늘|어제)$/;
  var RE_ROW_TIME = /^(\d{1,2}):(\d{2})(?::\d{2})?(?!\d)\s*(.*)$/;
  var RE_ROW_AMT = /^([-−+])?\s*(\d{1,3}(?:,\d{3})+|\d{1,3}(?:\.\d{3})+|\d{1,8})\s*원$|^([-−+])?\s*(\d{1,3}(?:,\d{3})+)$/;
  var RE_ROW_SHOP_AMT = /^(.*[가-힣A-Za-z)].*?)\s+([-−+]?\s*\d{1,3}(?:,\d{3})+)\s*원$/;
  var RE_ROW_CARD = /카드\s*[(\[]\s*\*?\s*\d{3,4}\s*[)\]]|[(\[]\s*\*\s*\d{3,4}\s*[)\]]|^[\/(]?\s*\*\s*\d{2,4}\s*\)?$|^LIKIT\b/i;
  var RE_ROW_CANCEL = /^(?:(?:승인|매입|결제|전체|거래|이용)\s*)?취\s*소(?:\s*(?:완료|됨|승인))?$|^환불(?:\s*완료)?$/;
  var RE_TAIL_CANCEL = /(?:^|[\s|·])(?:(?:(?:승인|매입|결제|전체|거래|이용)\s*)?취\s*소(?:\s*(?:완료|됨))?|환불(?:\s*완료)?)(?=$|[\s|·])/;
  var RE_PREAUTH = /[가선]\s*승\s*인|[가선]\s*[승숭스능]\s*[인이]$|_\s*[가선]\s*승/;
  var RE_PERIOD = /\d{1,2}\s*[.\-\/]\s*\d{1,2}(?:\s*[~∼〜]\s*|\s+[\-–]\s+)(?:(?:20)?\d{2}\s*[.\-\/]\s*)?\d{1,2}\s*[.\-\/]\s*\d{1,2}/;
  var RE_ASOF = /\d{1,2}\s*[.\-\/월]\s*\d{1,2}\s*일?(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?\s*기준/; // '2026.12.23 14:30 기준'
  var RE_UI = /^(?:분할\s*납부(?:\s*신청)?|할부\s*전환(?:\s*신청)?|영수증(?:\s*보기)?|상세\s*보기|더\s*보기|보기|이벤트|광고|TOP|맨\s*위로|이용\s*내역|이용\s*금액|결제\s*예정\s*금액|전체|국내|해외|일시불|할부)$/i;
  var RE_AD = /포인트\s*적립|캐시백|최대\s*[\d.]+\s*%|\d+(?:\.\d+)?\s*%\s*(?:적립|할인)|쇼핑머니백|무이자\s*할부\s*안내/;

  function looksDayList(lines) {
    var heads = 0, times = 0;
    lines.forEach(function (l) {
      var s = l.replace(/\s+/g, ' ').trim();
      if (RE_DAY_KO.test(s) || RE_DAY_NUM.test(s)) heads++;
      else if (RE_ROW_TIME.test(s) && /일시불|할부|개월|일시/.test(s)) times++;
    });
    return times >= 2 || (heads >= 1 && times >= 1);
  }

  // 이름이 영문 두 글자뿐인 가게(편의점 CU, 통신요금 KT …). 상태표시줄 조각(5G, HD, il)처럼 버리면 그 거래의 이름이 빠지고 금액이 옆 거래로 밀려요
  var RE_SHOP2 = /^(?:CU|KT|LG|SK|GS|NC|AK|CJ|LF)$/;
  // 상태표시줄(KT 9:41 …, 5G, hill95, HD 595), 아이콘을 글자로 잘못 읽은 것, 단추·광고 글
  function rowNoise(s) {
    var t = s.replace(/\s+/g, '');
    if (!/[가-힣A-Za-z0-9]/.test(t)) return true;
    if (/^[가-힣]$/.test(t) || (/^[A-Za-z]{1,2}$/.test(t) && !RE_SHOP2.test(t))) return true;
    if (t.length <= 8 && /^(?:\d?G\+?|LTE\+?|HD|VoLTE|hill|ill|lll|il|Wi-?Fi|\d{1,3}%?)+$/i.test(t)) return true;
    if (/^(?:KT|SKT|LG\s*U\s*\+?|U\+|LGU\+?|SK\s*telecom|olleh)(?:\s|$)/i.test(s) && /\d{1,2}:\d{2}/.test(s)) return true;
    return RE_UI.test(s) || RE_AD.test(s) || RE_PERIOD.test(s);
  }
  // 화면 아래에 떠 있는 LOCA 단추가 글자를 가려요: 'LOCA', 'A LOCA', '18:26 유 LOCA', '카카오T A LOCA'
  function stripFloat(s) {
    return s.replace(/(?:^|\s)(?:\S{1,2}\s+)?LOCA(?:\s+\S{1,2})?(?=\s|$)/g, ' ').replace(/\s+/g, ' ').trim();
  }
  // 가게 이름 다듬기: 떨어진 자모, 카카오T 뒤 번호(_0, _3), 밑줄, '주식회사'
  function cleanShop(s) {
    return String(s || '').replace(/^[ᄀ-ᇿ㄰-㆏]+\s*/, '').replace(/[|:·]+/g, ' ').replace(/_\s*\d+$/, '')
      .replace(/_/g, ' ').replace(/주식회사|\(주\)|㈜/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function fromDayList(lines, opts) {
    var ref = T.kst(opts.now || new Date());
    var out = { rows: [], headers: [], dayList: true, skipped: 0, header: false, capture: true };
    var day = null, cur = null, last = null, noAmt = null, adLeft = 0;
    // 기간 글이 첫 날짜·첫 거래보다 위에 있을 때만 화면 제목이에요. 가운데나 아래의 '12.1 ~ 12.31 무이자 할부'는 광고예요
    var pi = -1, fi = -1; lines.forEach(function (l, i) { var x = l.replace(/\s+/g, ' ').trim(); if (pi < 0 && RE_PERIOD.test(l)) pi = i; if (fi < 0 && (RE_DAY_KO.test(x) || RE_DAY_NUM.test(x) || RE_ROW_TIME.test(x) && /일시불|할부|개월/.test(x))) fi = i; });
    var started = pi < 0 || fi >= 0 && fi < pi;
    function dayOf(y, m, d) {
      if (!(m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
      if (!y) { y = ref.y; if (Date.UTC(y, m - 1, d) - Date.UTC(ref.y, ref.m - 1, ref.d) > 2 * 86400000) y--; }
      return y + '-' + T.pad(m) + '-' + T.pad(d);
    }
    function open() {
      cur = { day: day, time: null, merchant: '', amount: null, sign: 1, cancel: false, preauth: false, inst: '', card: false, suspect: false, bits: [] };
      out.rows.push(cur);
      return cur;
    }
    function close() {
      if (cur) { noAmt = cur.amount === null ? cur : null; last = cur; }
      cur = null;
    }
    function setDay(d) { close(); noAmt = null; day = d; out.headers.push(d); adLeft = 0; }   // 새 날짜 아래의 금액은 그 위 글(화면 제목 등)의 것이 아니에요
    function shop(s, hadFloat) {
      if (cur && !cur.merchant && !cur.time) { /* 금액이 가게 이름보다 먼저 나온 줄 */ }
      else if (cur && cur.merchant && !cur.time && cur.amount === null && !cur.card) {
        // 가게 이름이 두 줄로 나뉜 경우만 이어 붙이고, 아니면 앞 글(광고 등)을 버려요
        if (/^[(\[]/.test(s) || /[_\-(]$/.test(cur.merchant)) s = cur.merchant + (/^[(\[]/.test(s) ? '' : ' ') + s;
      } else { close(); open(); }
      cur.merchant = s;
      cur.preauth = RE_PREAUTH.test(s);
      if (hadFloat) cur.suspect = true; // 가게·금액 줄이 단추에 가려졌어요: 금액이 틀릴 수 있어요
      cur.bits.push(s);
      noAmt = null;
    }
    function amount(v, sign, raw) {
      if (cur && cur.amount === null) { cur.amount = v; cur.sign = sign; cur.bits.push(raw); return; }
      if (!cur && noAmt) { noAmt.amount = v; noAmt.sign = sign; noAmt.bits.push(raw); noAmt = null; return; }
      close(); open(); cur.amount = v; cur.sign = sign; cur.bits.push(raw);
    }
    lines.forEach(function (line) {
      var s = String(line).replace(/[\uFEFF\u200B]/g, '').replace(/\s+/g, ' ').trim(), m;
      if (!s) return;
      if (!started) { if (RE_PERIOD.test(s)) started = true; return; } // 제목 위(상태표시줄)는 버려요
      var hadFloat = false;
      if (/LOCA/.test(s)) {
        s = stripFloat(s);
        if (!s) { if (cur && cur.merchant && !cur.time) cur.suspect = true; return; }
        hadFloat = true;
      }
      if ((m = RE_DAY_KO.exec(s)) || (m = RE_DAY_NUM.exec(s))) {
        var dd = dayOf(m[1] ? +m[1] : 0, +m[2], +m[3]);
        if (dd) { setDay(dd); return; }
      }
      if ((m = RE_DAY_REL.exec(s))) { setDay(T.fromMs(T.toMs(ref.y + '-' + T.pad(ref.m) + '-' + T.pad(ref.d) + ' 12:00') - (m[1] === '어제' ? 86400000 : 0)).slice(0, 10)); return; }
      if (RE_TOTAL.test(s.replace(/\s+/g, ''))) return;
      if (cur && RE_UNDER.test(s)) return;
      if (RE_FX.test(s)) { RE_FX.lastIndex = 0; s = s.replace(RE_FX, ' ').trim(); if (!s) return; } RE_FX.lastIndex = 0;
      if ((m = RE_ROW_TIME.exec(s)) && +m[1] < 24 && +m[2] < 60) {
        if (!cur || cur.time) { close(); open(); }
        cur.time = T.pad(+m[1]) + ':' + m[2];
        var im = /(\d{1,2})\s*개월/.exec(m[3] || '');
        if (im) cur.inst = im[1] + '개월';
        if (RE_TAIL_CANCEL.test(m[3] || '')) cur.cancel = true;
        cur.bits.push(s);
        adLeft = 0;
        return;
      }
      if ((m = RE_ROW_AMT.exec(s))) {
        var v = Number(String(m[2] || m[4]).replace(/[,.]/g, ''));
        if (v > 0) amount(v, /[-−]/.test(m[1] || m[3] || '') ? -1 : 1, s);
        return;
      }
      if (/^[^\d가-힣A-Za-z]*[\d,.]+\s*원$/.test(s)) { if (cur) cur.suspect = true; return; } // 앞자리가 가려진 금액(,400원)
      if (RE_ROW_CARD.test(s)) { if (cur) cur.card = true; return; }
      if (RE_ROW_CANCEL.test(s)) {
        // 방금 가게 이름만 나온 새 줄이면 '취소'는 바로 위 거래 것이에요
        var tgt = cur && (cur.time || cur.card || cur.amount !== null) ? cur : last;
        if (tgt) tgt.cancel = true;
        return;
      }
      if (/^혜택$/.test(s)) { adLeft = 3; return; }
      if (RE_AD.test(s)) { adLeft = 0; return; }
      if (rowNoise(s)) return;
      if (adLeft > 0) { adLeft--; return; } // 광고 글 ('쇼핑머니백에서 호텔스닷컴')
      if ((m = RE_ROW_SHOP_AMT.exec(s))) {
        shop(m[1].trim(), hadFloat);
        var am = RE_ROW_AMT.exec(m[2].replace(/\s+/g, '') + '원');
        if (am) amount(Number(String(am[2]).replace(/[,.]/g, '')), /[-−]/.test(am[1] || '') ? -1 : 1, m[2]);
        return;
      }
      shop(s, hadFloat);
    });
    close();
    out.rows = out.rows.filter(function (r) { return r.merchant || r.amount !== null; });
    // 맨 위 제목('신한카드', '최근 1개월')은 거래가 아니에요: 날짜도 금액도 시각도 나오기 전의 글
    while (out.rows.length && !out.rows[0].day && !out.rows[0].time && !out.rows[0].card && out.rows[0].amount === null) out.rows.shift();
    return out;
  }

  // 두 줄이 같은 거래인지 (점수가 높을수록 확실): 3 = 시각·금액까지 같음, 2 = 금액·가게가 같음, 1 = 시각이 같고 한쪽이 가려짐
  function sameTx(a, b) {
    if (a.day && b.day && a.day !== b.day) return 0;
    var both = !!(a.time && b.time);
    if (both && a.time !== b.time) return 0;
    if ((!a.day || !b.day) && !both) return 0; // 날짜를 모르는 줄은 시각까지 같아야 해요
    if (known(a.bal) && known(b.bal) && a.bal !== b.bal) return 0; // 통장 내역은 잔액까지 같아야 같은 거래예요
    var shopOk = !a.merchant || !b.merchant || MT.Ledger.looseSimilar(a.merchant, b.merchant);
    if (a.amount !== null && a.amount === b.amount) return both ? 3 : shopOk ? 2 : 0;
    if (both && shopOk && (a.suspect || b.suspect || a.amount === null || b.amount === null)) return 1;
    return 0;
  }
  function rowQuality(r) { return (r.suspect ? 0 : 16) + (r.amount !== null ? 8 : 0) + (r.time ? 4 : 0) + (r.merchant ? 4 : 0) + (r.card ? 2 : 0) + (r.cancel ? 1 : 0); }
  // 같은 거래를 두 장에서 읽었으면 더 깨끗하게 읽힌 쪽을 남겨요. 취소 표시는 한 장에만 보여도 취소예요.
  // 가려진 줄은 깨끗하게 읽힌 다른 사진과 합쳐질 때만 믿어요 (같은 사진을 두 번 넣으면 같은 틀린 금액이 두 번 나와요)
  function mergeRow(a, b) {
    if (rowQuality(b) > rowQuality(a)) {
      a.merchant = b.merchant || a.merchant; a.inst = b.inst || a.inst; a.suspect = b.suspect; a.bits = b.bits;
      if (b.amount !== null) { a.amount = b.amount; a.sign = b.sign; }
    } else {
      if (!a.merchant) a.merchant = b.merchant;
      if (a.amount === null) { a.amount = b.amount; a.sign = b.sign; }
      if (!a.inst) a.inst = b.inst;
    }
    if (!a.day) { a.day = b.day; a.guess = b.guess; a.gap = b.gap; } else if (b.day) { a.guess = a.guess && b.guess; a.gap = a.guess && (a.gap || b.gap); }
    a.time = a.time || b.time;
    if (!known(a.bal) && known(b.bal)) a.bal = b.bal;
    if (a.unsure && b.dir && !b.unsure) { a.dir = b.dir; a.sign = b.sign; a.unsure = false; }
    a.cancel = a.cancel || b.cancel; a.preauth = a.preauth || b.preauth; a.card = a.card || b.card;
  }

  function stitchDays(parts) {
    var heads = [];
    parts.forEach(function (p) { heads = heads.concat(p.headers); });
    // 1) 머리글보다 위에 있어 날짜가 없는 줄에 날짜 붙이기
    parts.forEach(function (p, pi) {
      var lead = p.rows.filter(function (r) { return !r.day; });
      if (!lead.length) return;
      var first = p.headers.length ? p.headers[0] : '', found = {};
      // 다른 사진에 시각까지 같은 거래가 날짜와 함께 있으면 그 날짜예요 (이 사진 첫 머리글보다 뒤 날짜만)
      lead.forEach(function (r) {
        parts.forEach(function (q, qi) {
          if (qi === pi) return;
          q.rows.forEach(function (o) {
            if (o.day && (!first || o.day > first) && sameTx(o, r)) found[o.day] = (found[o.day] || 0) + 1;
          });
        });
      });
      var ds = Object.keys(found).sort(function (a, b) { return first ? (a < b ? -1 : 1) : found[b] - found[a]; });
      var d = ds[0] || null, sure = !!d, gap = false;
      if (!d && first) {
        // 목록은 최근 날짜가 위에 있어서, 이 사진 첫 머리글 바로 위 날짜예요
        var newer = heads.filter(function (h) { return h > first; }).sort();
        d = newer[0] || null;
        // 앞 사진이 그 날짜 머리글로 끝났으면(아래 거래가 안 보이면) 바로 이어지는 화면이라 확실해요
        var bottom = d && parts.some(function (q, qi) {
          return qi !== pi && q.headers[q.headers.length - 1] === d && !q.rows.some(function (o) { return o.day === d; });
        });
        if (bottom) sure = true;
        // 아니면, 이틀 넘게 떨어져 있을 때는 그 사이 날짜를 찍은 사진이 빠졌을 수도 있어요
        else gap = !!d && T.toMs(d + ' 00:00') - T.toMs(first + ' 00:00') > 86400000;
        if (d && !sure) {
          // 그날 다른 사진에서 읽은 거래보다 늦은 시각이면 사이에 빠진 화면이 있어서 날짜를 몰라요
          var times = [], top = lead.filter(function (r) { return r.time; })[0];
          parts.forEach(function (q, qi) {
            if (qi === pi) return;
            q.rows.forEach(function (o) { if (o.day === d && o.time) times.push(o.time); });
          });
          times.sort();
          // 목록은 같은 날 안에서도 최근 시각이 위라서, 위쪽 줄은 그날 다른 사진의 어느 거래보다도 이르거나 같아야 해요
          if (top && times.length && top.time > times[0]) d = null;
        }
      }
      lead.forEach(function (r) { r.day = d; r.guess = !!d && !sure; r.gap = gap; });
    });
    // 2) 사진끼리 겹친 줄은 한 번만 (확실한 짝부터, 한 장 안에서는 짝을 한 번씩만)
    var all = [], overlap = 0;
    parts.forEach(function (p) {
      var pool = all.slice(), pairs = [], usedR = {}, usedO = {};
      p.rows.forEach(function (r, ri) {
        pool.forEach(function (o, oi) { var s = sameTx(o, r); if (s) pairs.push([s, ri, oi]); });
      });
      pairs.sort(function (x, y) { return y[0] - x[0] || x[1] - y[1] || x[2] - y[2]; });
      pairs.forEach(function (x) {
        if (usedR[x[1]] || usedO[x[2]]) return;
        usedR[x[1]] = usedO[x[2]] = true;
        mergeRow(pool[x[2]], p.rows[x[1]]);
        overlap++;
      });
      p.rows.forEach(function (r, ri) { if (!usedR[ri]) all.push(r); });
    });
    // 3) 넣을 줄과 뺄 줄 나누기
    var rows = [], dropped = [];
    all.forEach(function (r) {
      var shopName = cleanShop(r.merchant), date = r.day ? r.day + ' ' + (r.time || '12:00') : '';
      var raw = [r.day ? +r.day.slice(5, 7) + '.' + +r.day.slice(8, 10) : '', r.time || '', r.merchant, r.amount !== null ? comma(r.amount) + '원' : '', r.inst, r.cancel ? '취소' : '']
        .filter(function (x) { return x; }).join(' ');
      var why = r.preauth ? 'preauth' : r.cancel ? 'cancel' : r.amount === null ? 'noamount' : !r.day ? 'nodate' : '';
      if (why) {
        if (why === 'noamount' && !shopName && !(known(r.bal) && r.time)) return;
        dropped.push({ reason: why, date: date, time: r.time || '', merchant: shopName, amount: r.amount, raw: raw, dir: r.sign < 0 ? 'in' : 'out' });
        return;
      }
      rows.push({
        date: date, dir: r.sign < 0 ? 'in' : 'out', amount: r.amount, orig: null, cancel: r.sign < 0 && !r.dir, merchant: shopName,
        balance: known(r.bal) ? r.bal : null, installment: r.inst || '', raw: raw, timeKnown: !!r.time, guess: !!r.guess,
        // 단추에 가려 금액이 틀릴 수 있는 줄, 사이 화면이 빠져 날짜가 틀릴 수 있는 줄은 화면에서 먼저 확인받아요
        // 들어온 돈인지 나간 돈인지 화면에 안 나온 줄도요
        doubt: r.suspect ? 'covered' : r.guess && r.gap ? 'date' : r.unsure ? 'dir' : ''
      });
    });
    return { rows: rows, dropped: dropped, skipped: 0, header: false, capture: true, dayList: true, overlap: overlap, parts: parts.length };
  }

  /**
   * 줄 목록을 장부에 넣기 (계좌 지정). 같은 날·같은 금액·비슷한 가맹점은 중복으로 봅니다.
   * 시각을 아는 줄(날짜별 목록)은 시각이 10분 넘게 다르면 다른 거래로 봐요.
   * opts.voids: 카드 앱에서 취소된 결제 — 가계부에 이미 들어 있으면 '제외'로 돌려요.
   * opts.flip: { 이름표: true } — 화면에서 들어온 돈 ↔ 나간 돈을 바꾼 줄
   * 돌려줌 rows: 줄마다 { key, status: 'added' | 'duplicate' | 'fixed', tx }, voided: [{ key, tx }]
   */
  function importRows(state, rows, opts) {
    opts = opts || {};
    var acc = state.accounts.filter(function (a) { return a.id === opts.accountId; })[0] || null;
    var kind = acc ? (acc.kind === '신용카드' || acc.kind === '체크카드' ? 'card' : acc.kind === '페이' ? 'pay' : 'bank') : (opts.kind || 'card');
    var res = { added: [], duplicates: 0, changedTxs: [], changedAccounts: [], rows: [], voided: [] };
    var credit = !!acc && acc.kind === '신용카드';
    if (opts.flip) rows = rows.map(function (r) {
      if (!opts.flip[r.key]) return r;
      var o = {}; for (var k in r) if (Object.prototype.hasOwnProperty.call(r, k)) o[k] = r[k];
      o.dir = r.dir === 'in' ? 'out' : 'in'; return o;
    });
    // 통장 내역은 오래된 것부터 넣어요: 맨 나중 거래의 잔액이 지금 잔액이 되게
    if (kind !== 'card') rows = MT.BankList.oldFirst(rows);
    // 신용카드 '갚을 돈'은 줄마다 바꾸지 않고, 넣기 전과 뒤에 '아직 안 낸 사용분'을 세어 달라진 만큼 끝에 한 번 바꿔요(취소·할부가 어떤 차례로 나와도 같게)
    var L = MT.Ledger, nowAt = T.now(opts.now), cards = state.accounts.filter(function (a) { return a.kind === '신용카드'; }).map(function (a) {
      var last = L.lastBillDate(state, a);
      return { acc: a, last: last, was: L.owed(state, a, last), lists: a === acc && L.onlyLists(state, a, opts.now) };
    });
    // 한 번 짝지어진 기존 거래와 이번에 새로 넣은 거래는 다시 중복 상대가 되지 않게 합니다
    // (같은 날 같은 가게에서 같은 금액을 두 번 쓴 경우도 둘 다 남도록)
    var used = {};
    function touchT(t) { if (res.changedTxs.indexOf(t) < 0) res.changedTxs.push(t); }
    function touchA(a) { if (res.changedAccounts.indexOf(a) < 0) res.changedAccounts.push(a); }
    /** 이미 적힌 거래를 이용내역대로 고쳐요. 통장·페이·체크카드로 낸 것은 통장·페이 잔액에 들어 있던 몫도 함께 고쳐요(신용카드는 맨 끝에 한 번에 셈해요) */
    function fix(t, patch) {
      var own = state.accounts.filter(function (a) { return a.id === t.accountId; })[0], k;
      if (own && own.kind !== '신용카드') L.updateTx(state, t.id, patch).changed.accounts.forEach(touchA);
      else for (k in patch) t[k] = patch[k];
      touchT(t);
    }
    rows.forEach(function (r) {
      // 할인 전 이용금액으로 이미 들어온 거래가 있으면(삼성 월렛 알림 등) 새로 넣지 않고 금액을 결제금액으로 고쳐요
      if (r.orig && r.orig !== r.amount) {
        var day = String(r.date).slice(0, 10), mer = MT.alias(r.merchant) || r.merchant;
        var hit = state.txs.filter(function (t) {
          return !used[t.id] && t.dir === r.dir && t.amount === r.orig && String(t.date).slice(0, 10) === day &&
            (!t.merchant || !mer || MT.Ledger.looseSimilar(t.merchant, mer)) && (!acc || !t.accountId || t.accountId === acc.id);
        })[0];
        if (hit) {
          var diff = hit.amount - r.amount, lone = !hit.accountId && acc;
          if (lone && hit.memo === MT.Ledger.SPAY_MEMO) { hit.memo = ''; if (hit.status === '확인필요') hit.status = ''; }
          fix(hit, { amount: r.amount, memo: (hit.memo ? hit.memo + ' · ' : '') + '이용금액 ' + comma(r.orig) + '원에서 ' + comma(diff) + '원 할인' });
          if (lone) { hit.accountId = acc.id; hit.accountName = acc.name; } // 어느 카드인지 몰랐던 거래(삼성 월렛)는 이 카드로 붙여요
          used[hit.id] = 1; res.duplicates++;
          res.rows.push({ key: r.key, status: 'fixed', tx: hit });
          return;
        }
      }
      // 달러로 온 승인 문자를 환율로 어림해 둔 거래면, 새로 넣지 않고 확정된 원화 금액으로 고쳐요
      var fday = String(r.date).slice(0, 10), fmer = MT.alias(r.merchant) || r.merchant;
      var fxHit = state.txs.filter(function (t) {
        return !used[t.id] && t.status === '확인필요' && /^해외결제 .*으로 계산\)/.test(t.memo || '') && t.dir === r.dir && t.amount !== r.amount && Math.abs(T.toMs(String(t.date).slice(0, 10) + ' 00:00') - T.toMs(fday + ' 00:00')) <= 86400000 && // 해외 결제는 이용일이 하루 다르게 찍히기도 해요
          Math.abs(t.amount - r.amount) <= 0.15 * r.amount && (!acc || !t.accountId || t.accountId === acc.id) && (!t.merchant || !fmer || MT.Ledger.looseSimilar(t.merchant, fmer));
      })[0];
      if (fxHit) {
        fix(fxHit, { amount: r.amount, status: '', memo: fxHit.memo.replace(/\s*\([^()]*원으로 계산\)\s*$/, '') });
        used[fxHit.id] = 1; res.duplicates++; res.rows.push({ key: r.key, status: 'fixed', tx: fxHit });
        return;
      }
      // 단추에 가려 금액을 믿기 어려운 줄: 같은 날 같은 시각(분까지)에 비슷한 가게 거래가 이미 있으면 그 거래예요
      if (r.doubt === 'covered' && r.timeKnown) {
        var cov = state.txs.filter(function (t) {
          return !used[t.id] && t.dir === r.dir && String(t.date).slice(0, 16) === String(r.date).slice(0, 16) && (!acc || !t.accountId || t.accountId === acc.id) &&
            (!t.merchant || !r.merchant || MT.Ledger.looseSimilar(t.merchant, r.merchant));
        })[0];
        if (cov) { used[cov.id] = 1; res.duplicates++; res.rows.push({ key: r.key, status: 'duplicate', tx: cov }); return; }
      }
      var p = {
        kind: kind, institution: acc ? acc.institution : (opts.institution || ''), dir: r.dir, amount: r.amount,
        merchant: r.merchant, date: r.date, balance: kind !== 'card' && known(r.balance) ? r.balance : null, installment: r.installment || '',
        cancel: !!r.cancel, check: acc ? acc.kind === '체크카드' : false, raw: r.raw || '', timeKnown: !!r.timeKnown
      };
      var out = MT.Ledger.ingest(state, p, {
        now: opts.now, source: '붙여넣기', accountId: acc ? acc.id : '', autoAccounts: false, importMode: true,
        noBalance: credit, noRelative: kind !== 'card', skipIds: used
      });
      used[out.tx.id] = 1;
      if (out.status === 'added') {
        if (r.orig && r.orig !== r.amount) out.tx.memo = (out.tx.memo ? out.tx.memo + ' · ' : '') + '이용금액 ' + comma(r.orig) + '원에서 ' + comma(r.orig - r.amount) + '원 할인';
        res.added.push(out.tx);
      } else res.duplicates++;
      res.rows.push({ key: r.key, status: out.status, tx: out.tx });
      out.changed.txs.forEach(touchT);
      out.changed.accounts.forEach(touchA);
    });
    // 카드 앱에서 취소된 결제: 예전에 넣어 둔 거래가 있으면 합계에서 빼요(지우지 않고 '제외'로 둬요)
    (opts.voids || []).forEach(function (v) {
      if (!v || !v.date || !(v.amount > 0)) return;
      var day = String(v.date).slice(0, 10), vm = T.toMs(v.date) / 60000;
      var hit = state.txs.filter(function (t) {
        if (used[t.id] || t.status === '제외' || t.dir !== (v.dir || 'out') || String(t.date).slice(0, 10) !== day) return false;
        if (t.amount !== v.amount && MT.Ledger.origOf(t) !== v.amount) return false;
        if (v.time && MT.Ledger.timeKnown(t) && t.source !== '직접입력' && Math.abs(T.toMs(t.date) / 60000 - vm) > MT.Ledger.IMPORT_GAP) return false;
        if (acc && t.accountId && t.accountId !== acc.id) return false;
        return !t.merchant || !v.merchant || MT.Ledger.looseSimilar(t.merchant, v.merchant);
      })[0];
      if (!hit) return;
      // 취소 알림이 이미 따로 적혀 있으면(그 뒤에 같은 계좌·같은 금액·비슷한 가게에서 들어온 돈) 또 빼지 않아요
      var undo = state.txs.filter(function (c) {
        return c !== hit && !used[c.id] && c.dir !== hit.dir && c.status !== '제외' && c.accountId === hit.accountId && c.amount === hit.amount && String(c.date) >= String(hit.date) &&
          (!c.merchant || !hit.merchant || L.looseSimilar(c.merchant, hit.merchant));
      })[0];
      if (undo) { used[hit.id] = used[undo.id] = 1; return; }
      fix(hit, { status: '제외', memo: (hit.memo ? hit.memo + ' · ' : '') + MT.Ledger.VOID_MEMO });
      used[hit.id] = 1;
      res.voided.push({ key: v.key, tx: hit });
    });
    cards.forEach(function (c) {
      var a = c.acc, diff = L.owed(state, a, c.last) - c.was, again = c.lists && (res.added.length || diff) ? L.recount(state, a, opts.now) : null;
      if (diff) { a.balance = Math.round(a.balance + diff); touchA(a); }
      if (again !== null && again !== a.balance) { a.balance = again; touchA(a); }
      if (a === acc && diff && res.added.length) {
        var newest = res.added.reduce(function (d, t) { return t.date > d ? t.date : d; }, '');
        if (newest > nowAt) newest = nowAt;
        if (!a.balanceAt || a.balanceAt > nowAt || newest > a.balanceAt) a.balanceAt = newest;
      }
    });
    return res;
  }

  // ---- 예전 버전이 잘못 넣은 줄 찾기 -----------------------------------------------------------
  // 12월 16일 전 버전은 롯데카드 앱 '이용금액' 목록 캡처를 청구서처럼 읽었어요. 맨 위 기간(12.01 ~ 12.16)을 거래 날짜로 보고,
  // 그 아래 글(날짜 머리줄·가게·카드 이름 줄)을 통째로 가게 이름에 붙였어요. 그래서 그때 들어간 줄은
  //  - 가게 이름에 카드 이름(LIKIT ALL 카드(*123))이나 날짜 머리줄(12월 15일 화요일)이 섞여 있거나
  //  - 같은 번에 함께 들어간, 가게 이름이 빈 줄이에요.
  // 같은 번 = 같은 등록시각(분까지)·같은 계좌로 들어온 붙여넣기. 그런 줄이 하나도 없는 번(청구서 등)은 건드리지 않아요.
  var RE_OLD_LIST = /LIKIT|카드\s*[(\[]\s*\*\s*\d|\d{1,2}\s*월\s*\d{1,2}\s*일\s*[월화수목금토일]\s*요일/i;
  function oldListJunk(state, opts) {
    opts = opts || {};
    var since = opts.since || '2026-12-15';
    function mine(t) { return t.source === '붙여넣기' && String(t.created || '') >= since; }
    function batch(t) { return String(t.created || '').slice(0, 16) + '|' + (t.accountId || ''); }
    function junkName(t) { return RE_OLD_LIST.test(String(t.merchant || '')); }
    var bad = {};
    state.txs.forEach(function (t) { if (mine(t) && junkName(t)) bad[batch(t)] = true; });
    return state.txs.filter(function (t) {
      return mine(t) && bad[batch(t)] && (junkName(t) || !String(t.merchant || '').trim());
    });
  }

  /**
   * 화면에 '오늘·어제·그제'로 적힌 날짜 머리글을 사진을 찍은 날(ms)로 바꿔 적어요(며칠 뒤에 넣어도 날짜가 밀리지 않게).
   * 돌려줌: { text, loose: 언제 찍었는지 몰라 그대로 둔 머리글 수 }
   */
  var REL_DAY = /^([ \t]*)(오늘|어제|그제)(?=$|[\s|·,(])(?![^\n]*\d{1,2}\s*(?:월|[.\-\/])\s*\d{1,2})/gm;
  function dayWords(text, ms) {
    var loose = 0;
    var out = String(text || '').replace(REL_DAY, function (all, sp, w) {
      if (!ms) { loose++; return all; }
      var d = T.kst(new Date(ms - { '오늘': 0, '어제': 1, '그제': 2 }[w] * 86400000));
      return sp + d.y + '년 ' + d.m + '월 ' + d.d + '일';
    });
    return { text: out, loose: loose };
  }
  MT.Importer = { dayWords: dayWords, stripFx: stripFx, isUnder: isUnder, parseTable: parseTable, importRows: importRows, oldListJunk: oldListJunk, PART_LINE: PART_LINE, rowNoise: rowNoise };
})(MT);

;
/*
 * 실시간 가계부 — 은행·페이 거래내역 화면 읽기
 * 은행 앱의 거래내역을 캡처하거나 복사한 글에서 날짜·시각·들어온/나간 돈·잔액·내용을 뽑아요.
 * 은행마다 놓인 순서가 달라서, 줄마다 무엇이 들어 있는지(날짜·시각·금액·잔액·'입금/출금' 말·내용) 먼저 봐요.
 * 거래마다 금액은 하나뿐이라 금액 줄을 기둥으로 세우고, 그 사이에 낀 줄(이름·시각)이 앞 거래의 것인지 뒤 거래의 것인지는
 * 화면 전체가 가장 잘 들어맞는 쪽으로 정해요(이름이나 시각이 빠지거나 두 번 들어간 거래가 가장 적고, 잔액이 이어지는 쪽).
 * 입금/출금은 이어진 잔액의 늘고 줆(두 줄 넘게 맞을 때) → 화면의 말(출금·입금) → 부호(-, +) 순서로 정하고, 그래도 모르면 확인받게 표시해요.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';
  var T = MT.time;

  var WD = '(?:\\s*[(\\[]?\\s*[월화수목금토일]\\s*(?:요일)?\\s*[)\\]]?(?=$|[\\s|·,]))?';
  var DAY = '\\s*(?:일(?!요일))?\\.?' + WD;
  // 연도까지 있는 날짜, 두 자리 연도(26.12.20), 줄 맨 앞의 월·일, 'N월' 머리글과 'N일' 머리글
  var RE_FULL = new RegExp('(20\\d{2})\\s*[.\\-\\/년]\\s*(\\d{1,2})\\s*[.\\-\\/월]\\s*(\\d{1,2})(?!\\d)' + DAY);
  var RE_YY = new RegExp('^\\s*(2\\d)[.\\-\\/](\\d{1,2})[.\\-\\/](\\d{1,2})(?!\\d)' + DAY + '(?=$|[\\s|·])');
  var RE_MD = new RegExp('^\\s*(\\d{1,2})\\s*(?:[.\\/]|월)\\s*(\\d{1,2})(?!\\d)' + DAY + '(?=$|[\\s|·])');
  var RE_MDT = /(^|[\s|·(])(\d{1,2})\s?[.\/\-]\s?(\d{1,2})\.?(?=\s+\d{1,2}:\d{2})/; // 바로 뒤에 시각이 오는 월·일은 줄 가운데 있어도, '12-20'처럼 적혀도 날짜예요
  var RE_DASH = new RegExp('^\\s*(0[1-9]|1[0-2])-(0[1-9]|[12]\\d|3[01])' + WD + '(?=$|[\\s|·])'); // 줄 맨 앞의 '12-20'
  var RE_REL = /^\s*(오늘|어제|그제)(?=$|[\s|·])/;
  var RE_MONTH = /^(?:(20\d{2})\s*년\s*)?(\d{1,2})\s*월$/;
  var RE_ONLYDAY = new RegExp('^(\\d{1,2})\\s*일(?!요일)' + WD + '$');
  var RE_SPAN = /\d{1,2}\s*[.\-\/월]\s*\d{1,2}\s*일?\s*[~∼〜]\s*(?:20\d{2}\s*[.\-\/년]\s*)?\d{1,2}\s*[.\-\/월]\s*\d{1,2}/;
  var NUM = '\\d{1,3}(?:[,.]\\s?\\d{3})+|\\d{1,10}', GROUPED = '\\d{1,3}(?:,\\s?\\d{3})+';
  // 한 줄에서 찾는 것들: 시각 | 잔액·출금가능금액 | 계좌번호 | 금액(부호·원 표시·원·쉼표 가운데 하나는 있어야 해요)
  var RE_PIECE = new RegExp(
    '((?:오전|오후)\\s*)?(\\d{1,2}):(\\d{2})(?::\\d{2})?(?!\\d)' +
    '|(?:거래\\s*후\\s*)?(?:잔\\s*[액고]|(?:출금|이체|사용)\\s*가능\\s*(?:금액|잔액)?)\\s*[:：]?\\s*([-−–]?\\s*[₩￦]?\\s*(?:' + NUM + '))\\s*원?' +
    '|(\\d{2,6}-[\\d*]{2,6}-[\\d*]{2,8}(?:-\\d{1,3})?)' +
    '|([-−–+])?\\s*[₩￦]?\\s*(' + NUM + ')\\s*원(?![가-힣]*권)' +
    '|([-−–+])\\s*[₩￦]?\\s*(' + GROUPED + '|\\d{3,9})(?![\\d.:\\-\\/])' +
    '|[₩￦]\\s*(' + NUM + ')' +
    '|(' + GROUPED + ')(?![\\d,.])', 'g');
  // 돈이 나갔는지 들어왔는지 말해 주는 낱말: '출금', '체크카드출금', '이체입금', '지급'…
  var W_OUT = /^(?:[가-힣A-Z]{0,8}출금(?:이체|완료|금?액)?|지급(?:금?액)?|인출|찾으신\s*금액|보낸\s*돈|나간\s*돈|결제\s*완료|송금\s*완료|이체\s*출금)$/;
  var W_IN = /^(?:[가-힣A-Z]{0,8}입금(?:이체|완료|금?액)?|맡기신\s*금액|받은\s*돈|들어온\s*돈|이체\s*입금)$/;
  // 어떻게 옮겼는지만 말해 주는 낱말. 가게나 사람 이름이 따로 있으면 쓰지 않아요
  var W_HOW = /^(?:체크카드|체크|신용카드|카드|카드결제|결제|모바일(?:뱅킹)?|인터넷(?:뱅킹)?|스마트(?:폰|뱅킹)?|전자금융|타행(?:이체|송금)?|당행(?:이체|송금)?|계좌이체|즉시이체|간편이체|자동이체|대체|이체|송금|오픈뱅킹|펌뱅킹|폰뱅킹|CMS|FB|ATM|CD|지로|현금|자동화기기|적요|일반|기타|간편결제|간편송금|\d{1,2}개월|일시불)$/i;
  // 어떻게 냈는지일 수도, 받는 곳일 수도 있는 말. 같은 거래에 다른 이름이 있으면 쓰지 않아요
  var W_PAY = /^(?:카카오\s*페이|네이버\s*페이|토스(?:\s*페이)?|삼성\s*(?:페이|월렛)|페이코|PAYCO|쿠팡\s*페이|제로\s*페이|애플\s*페이|카카오\s*뱅크|케이\s*뱅크|토스\s*뱅크|[가-힣A-Z]{1,6}은행|영업점|창구)$/i;
  // '출금'·'입금'이라고만 적힌 말. '추가입금'·'체크카드출금'처럼 다른 말에 붙은 것보다 믿을 만해요
  var W_EXACT = /^(?:(?:출금|입금|지급)(?:\s*금?액)?|인출|찾으신\s*금액|맡기신\s*금액|보낸\s*돈|나간\s*돈|받은\s*돈|들어온\s*돈)$/;
  // 단추·아래 메뉴에 나오는 낱말. 두 낱말 넘게 모두 이런 말뿐이면 단추 줄이에요('이체 충전', '홈 상품 자산 혜택 전체')
  var MENU = /^(?:이체|충전|카드|결제|송금|대출|투자|가입|지출|수입|소비|금융|마이|MY|메뉴|뱅킹|증권|주식|입금|출금|편집|예적금|펀드|해지|추천|쇼핑|생활|고객센터|로그아웃|최신순|최근순|순|최근|내역|거래내역)$/i;
  // 거래가 아닌 화면 글자(단추·거르기·제목)
  var UI = /^(?:전체|입출금|이체하기|보내기|채우기|충전하기|가져오기|조회|검색|(?:최근|전체|상세|입출금)?\s*거래\s*내역(?:\s*조회)?|(?:최근\s*)?입출금\s*내역|상세|상세\s*보기|최근\s*\d+\s*(?:일|주일|개월|년)|\d+\s*(?:주일|개월)|직접\s*입력|최신\s*순|과거\s*순|오래된\s*순|(?:입출금|저축|내|급여|생활비)?\s*통장|계좌\s*(?:관리|상세|정보|번호)|내\s*계좌|메모(?:\s*(?:입력|추가|하기))?|메모를\s.*|홈|자산|상품|혜택|이벤트|알림|설정|총\s*\d+\s*건|\d+\s*건|원화|KRW|한도\s*계좌|거래\s*후\s*잔액|잔액(?:\s*(?:숨기기|보기))?|숨기기|복사|공유|관리|더\s*보기|닫기|확인|취소|원|건|TOP|맨\s*위로)$/i;
  // '적요 스타벅스', '거래구분 체크카드'처럼 앞에 붙은 이름표
  var RE_LABEL = /^(?:적요|거래\s*내용|내용|거래\s*처|가맹점\s*명?|받는\s*분|받으시는\s*분|보낸\s*분|보내는\s*분|거래\s*구분|거래\s*방법|거래\s*일시|거래\s*일자|거래\s*금액|이용\s*금액)\s*[:：]?\s+(?=\S)/;
  var RE_BRANCH = /^(?:취급|거래|처리)\s*(?:점|은행|기관)\s*[:：]?\s+\S/;
  var RE_CANCEL = /^(?:승인\s*|결제\s*|거래\s*)?취\s*소(?:\s*(?:완료|됨|승인))?$/;
  var RE_INST = /^(\d{1,2})\s*개월(?:\s*할부)?$/;
  var RE_CARDNO = /카드\s*[(\[]\s*\*?\s*\d{3,4}\s*[)\]]|^[(\[]?\s*\*{0,4}\s*\d{3,4}\s*[)\]]$/;
  var RE_SUM = /합계|소계|총\s*(?:입금|출금|액|금액|지출|수입|잔액)|(?:이번|지난)\s*달|한\s*달|월\s*(?:지출|수입)|이용\s*한도|한도\s*금액|청구\s*금액|결제\s*예정/;

  // 예금·적금·대출의 계좌 정보 줄('가입일 2026.06.22', '계약금액 0원'): 날짜와 금액이 있어도 거래가 아니에요
  var RE_INFO = /(?:가입|만기|신규|개설|최종\s*거래|(?:다음|납입|상환)\s*(?:납입|이자|상환|결제)?\s*(?:예정)?|이자\s*지급|대출\s*(?:실행|만기))\s*일(?:자)?(?=$|[\s:\d|])|(?:계약|목표|월\s*납입|납입\s*예정|상환\s*예정|누적\s*납입|대출\s*(?:원금|한도))\s*금?액|\d+\s*회\s*적립\s*금액|(?:적용|약정|기본)\s*금리|세금\s*우대|재예치|질권|관리점|연체\s*적립|(?:출금|입금|이체|결제|납부|납입|상환|청구|지급)\s*예정/;

  function toNum(s) { var n = Number(String(s).replace(/[^\d]/g, '')); return isFinite(n) ? n : null; }
  function ymd(y, m, d) { return y + '-' + T.pad(m) + '-' + T.pad(d); }

  /** 한 줄에 든 것: { day, time, amts: [{ v, sign }], bal, word 출금·입금 말, hint '체크카드출금'처럼 붙은 말, how 옮긴 방법, texts 이름, pays 결제 수단이나 이름, cancel, inst } (날짜 머리글이면 head: true) */
  function pieces(line, ctx) {
    var s = String(line).replace(/[\uFEFF\u200B]/g, '').replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 65248); }).replace(/\s+/g, ' ').trim();
    var o = { day: '', time: '', amts: [], bal: null, word: '', hint: '', how: '', texts: [], pays: [], cancel: false, inst: '', head: false, empty: true }, m, lost = 0;
    var bar = /\s(?:검색|조회|필터|편집)$/.test(s) && !/\d{1,3}(?:[,.]\d{3})+|\d\s?원/.test(s); // 검색 단추가 있는 줄의 글자는 이름이 아니에요
    s = s.replace(/\s+(?:검색|조회|필터|편집)$/, '');
    if (!s || RE_SPAN.test(s) || RE_SUM.test(s) || RE_INFO.test(s) || /\d{1,2}\s*[.\-\/월]\s*\d{1,2}\s*일?(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?\s*기준/.test(s)) return o;
    // 사진에서 쉼표가 '7,.600'처럼 두 번 찍히거나 '원'이 '1,3002]'·'1,30021'처럼 숫자로 읽힌 금액: 바로잡되, 잔액으로 다시 확인해요(blur)
    s = s.replace(/(\d)\s?[,.]\s?[,.]\s?(?=\d{3}(?!\d{2}))/g, function (all, d) { o.blur = true; return d + ','; })
      .replace(/(^|[^\d,.])(\d{4,8}(?:[,.]\d{3})+)(?!\d)/g, function (all, a, n) { o.blur = true; return a + n.replace(/\D/g, '').replace(/\B(?=(\d{3})+$)/g, ','); }) // '2136,123원'
      .replace(/(^|[^\d,.])(\d{1,3}(?:[,.]\d{3})+)\d{1,2}\s?(?:원|[\])}!|]{1,2})?(?=$|\s)/g, function (all, a, n) { o.blur = true; return a + n + '원'; })
      .replace(/([-+]\s?|(?:잔액|출금|입금)\s)(\d{1,3})2\s?[\])}!|](?=$|\s)/g, function (all, a, n) { o.blur = true; return a + n + '원'; }); // '+9002]' = +900원
    // '잔액 1,7724,345원'처럼 자릿수가 깨진 잔액: 값은 모르지만 잔액 줄이에요. 두 숫자로 쪼개 읽지 않게 통째로 빼요
    s = s.replace(/(거래\s*후\s*)?잔\s*[액고]\s*[:：]?\s*(\d[\d,. ]*\d)(?=\s*(?:원|$|[\])}!|]))/, function (all, pre, n) {
      if (/^(?:\d{1,3}(?:[,.]\s?\d{3})*|\d{1,10})$/.test(n)) return all;
      o.bal = NaN; o.blur = true; return ' | ';
    });
    if ((m = RE_MONTH.exec(s)) && +m[2] >= 1 && +m[2] <= 12) { ctx.y = m[1] ? +m[1] : 0; ctx.m = +m[2]; return o; }
    if ((m = RE_ONLYDAY.exec(s)) && ctx.m) { o.day = dayOf(ctx, ctx.y, ctx.m, +m[1]); if (o.day) { o.head = true; o.empty = false; return o; } }
    if ((m = RE_FULL.exec(s))) { o.day = dayOf(ctx, +m[1], +m[2], +m[3]); }
    else if ((m = RE_YY.exec(s))) { o.day = dayOf(ctx, 2000 + +m[1], +m[2], +m[3]); }
    else if ((m = RE_MD.exec(s) || RE_DASH.exec(s))) { o.day = dayOf(ctx, 0, +m[1], +m[2]); }
    else if ((m = RE_REL.exec(s))) { o.day = T.fromMs(T.toMs(ctx.today + ' 12:00') - { '오늘': 0, '어제': 1, '그제': 2 }[m[1]] * 86400000).slice(0, 10); }
    if (!o.day && (m = RE_MDT.exec(s))) { o.day = dayOf(ctx, 0, +m[2], +m[3]); lost = m[1].length; }
    // '12월 212)'처럼 '일'만 뭉개진 날짜
    if (!o.day && (m = /^(\d{1,2})월\s?(?:([12]\d|3[01])|([1-9]))[27?]?[\])}!|]?(?=$|[\s|·ㆍ])/.exec(s))) { o.day = dayOf(ctx, 0, +m[1], +(m[2] || m[3])); o.blur = !!o.day; }
    if (o.day) s = (s.slice(0, m.index + lost) + ' | ' + s.slice(m.index + m[0].length)).trim();
    var rest = '', at = 0;
    if (/^[-+]\s?\d{1,2}$/.test(s)) s += '원'; // 부호와 숫자뿐인 줄
    RE_PIECE.lastIndex = 0;
    while ((m = RE_PIECE.exec(s)) !== null) {
      if (!m[0].length) { RE_PIECE.lastIndex++; continue; }
      if (m[8] && m.index > 0 && /[^\s|(]/.test(s.charAt(m.index - 1))) continue; // 'CU-12345점'의 -12345 는 금액이 아니에요
      rest += s.slice(at, m.index) + ' | '; at = m.index + m[0].length;
      if (m[2] !== undefined) {
        var h = +m[2], mi = +m[3];
        if (m[1] && /오후/.test(m[1]) && h < 12) h += 12;
        if (m[1] && /오전/.test(m[1]) && h === 12) h = 0;
        if (h < 24 && mi < 60 && !o.time) o.time = T.pad(h) + ':' + T.pad(mi);
      } else if (m[4] !== undefined) {
        // '출금가능금액'은 이 거래의 잔액이 아니에요
        if (!/가능/.test(m[0]) && o.bal === null) o.bal = (/[-−–]/.test(m[4]) ? -1 : 1) * toNum(m[4]);
      } else if (m[5] === undefined) {
        var sg = m[6] || m[8] || '', v = toNum(m[7] || m[9] || m[10] || m[11]);
        if (v !== null) o.amts.push({ v: v, sign: /[-−–]/.test(sg) ? -1 : sg === '+' ? 1 : 0 });
      }
    }
    rest += s.slice(at);
    rest.split(/\s*[|·•ㆍ∣>›]+\s*/).forEach(function (t) {
      t = t.replace(/^[\s,:;.\-–_~*]+|[\s,:;\-–_~*]+$/g, '').trim();
      if (RE_BRANCH.test(t)) return;
      t = t.replace(RE_LABEL, '');
      if (o.amts.length) t = t.replace(/\s+0$/, ''); // 출금 칸과 입금 칸이 따로인 줄의 빈 칸
      var tagged = /^\[\s*([^\]]{1,12})\s*\]\s*(.+)$/.exec(t); // '[체크카드] 스타벅스'
      if (tagged && isWord(tagged[1])) { o.how = o.how || tagged[1]; t = tagged[2]; }
      if (!t || /^#/.test(t) || /^제?\s*\d{1,3}\s*회\s*차?$/.test(t)) return; // '#카페' 같은 꼬리표나 '7회차'는 이름이 아니에요
      var bare = /^(?:(.+?)\s+)?(출금|입금|지급)\s*(\d{1,9})$/.exec(t); // '출금 500', '쿠팡 출금 925'
      if (bare) { o.word = o.word || (bare[2] === '입금' ? 'in' : 'out'); o.amts.push({ v: +bare[3], sign: 0 }); t = bare[1] || ''; if (!t) return; }
      // '출금 배달의민족', '배달의민족 입금'처럼 붙어 나온 말은 떼어 내요
      var lead = /^(출금|입금|지급)\s+(.+)$/.exec(t), tail = /^(.+?)\s+(출금|입금)$/.exec(t);
      if (lead && !isWord(lead[2])) { o.word = o.word || (lead[1] === '입금' ? 'in' : 'out'); t = lead[2]; }
      else if (tail) { o.word = o.word || (tail[2] === '입금' ? 'in' : 'out'); t = tail[1]; }
      var tag = /^(.+?)\s+\d{1,3}$/.exec(t); // '자동이체 825'처럼 원도 쉼표도 없는 작은 잔액이 붙은 것
      if (tag && (W_HOW.test(tag[1].replace(/\s+/g, '')) || W_PAY.test(tag[1]))) t = tag[1];
      var n = t.replace(/\s+/g, '');
      if (W_OUT.test(n) || W_IN.test(n)) {
        var io = W_OUT.test(n) ? 'out' : 'in';
        if (W_EXACT.test(t)) o.word = o.word || io; else { o.hint = o.hint || io; o.how = o.how || t; }
        return;
      }
      if (RE_CANCEL.test(t)) { o.cancel = true; return; }
      if (RE_INST.test(t)) { o.inst = RE_INST.exec(t)[1] + '개월'; return; }
      if (W_HOW.test(n)) { o.how = o.how || t; return; }
      if (UI.test(t) || /^(?=\D?\d)[\dA-Za-z]{2}$/.test(t) || /^20\d{2}\s*년/.test(t) || RE_CARDNO.test(t) || !/[가-힣A-Za-z]/.test(t) || /^[A-Za-z]$/.test(t) || /^[ㄱ-ㅎㅏ-ㅣ가-힣]$/.test(t)) return;
      if (MT.Importer.rowNoise(t)) return;
      var ws = t.split(' ');
      if (ws.length > 1 && ws.every(function (w) { return UI.test(w) || MENU.test(w) || W_HOW.test(w); })) return;
      (W_PAY.test(t) ? o.pays : o.texts).push(t);
    });
    // '전체 입금 출금'처럼 거르기 단추가 한 줄에 나온 것
    if (/^(?:(?:전체|입금|출금|입출금|이체)[\s|·]*){2,}$/.test(String(line).trim())) { o.word = o.hint = o.how = ''; o.texts = []; }
    if (bar && !o.time) { o.word = o.hint = o.how = ''; o.texts = []; o.pays = []; }
    o.head = !!o.day && !o.time && !o.amts.length && !o.texts.length && !o.pays.length && !o.hint && !o.word && !o.how;
    o.empty = !o.day && !o.time && !o.amts.length && o.bal === null && !o.word && !o.hint && !o.how && !o.texts.length && !o.pays.length && !o.cancel && !o.inst;
    return o;
  }
  function isWord(t) { var n = String(t).replace(/\s+/g, ''); return W_OUT.test(n) || W_IN.test(n) || W_HOW.test(n); }
  function dayOf(ctx, y, m, d) {
    if (!(m >= 1 && m <= 12 && d >= 1 && d <= 31)) return '';
    if (!y) {
      y = +ctx.today.slice(0, 4);
      if (T.toMs(ymd(y, m, d) + ' 00:00') - T.toMs(ctx.today + ' 00:00') > 2 * 86400000) y--;
    }
    return ymd(y, m, d);
  }

  /**
   * 은행·페이(카드도) 목록 화면 읽기. 돌려줌은 이용내역 해석기의 날짜별 목록과 같은 모양이에요:
   * { rows: [{ day, time, merchant, amount, sign, dir, bal, … }], headers: [날짜], dayList: true }
   */
  /**
   * 결제 밑에 딸린 줄('할인 1,000원', '포인트 500원 사용')이 있으면 그 줄을 빼고 한 번 더 읽어 견줘요.
   * 나머지 거래가 그대로이고 거래마다 제 시각(없으면 잔액)이 있으면 딸린 줄은 거래가 아니에요. 가릴 수 없으면 확인받아요.
   * '캐시백 1,000원'처럼 이름과 금액이 한 줄인 진짜 거래는 제 시각이나 잔액이 따로 있어서 그대로 남아요.
   */
  function parse(lines, opts) {
    var had = lines, full;
    lines = lines.map(function (l) { return MT.Importer.stripFx(l); }); // 'USD 11.99', '(JPY 3,200)'는 원화가 아니에요
    full = parseAll(lines, opts);
    if (!(opts && opts.kind === 'card')) fxOnly(had, lines, full, opts);
    var rest = lines.filter(function (l) { return !MT.Importer.isUnder(l); }), subs = lines.length - rest.length;
    if (!subs || opts && opts.kind === 'card') return full;
    var again = parseAll(rest, opts), marks = 0, bals = 0;
    lines.forEach(function (l) { if (/(?:^|\D)\d{1,2}:\d{2}(?!\d)/.test(l)) marks++; if (/잔\s*[액고]/.test(l) && /\d/.test(l)) bals++; });
    var kept = again.rows.length && again.rows.length < full.rows.length && again.rows.every(function (r) {
      return full.rows.some(function (o) { return o.day === r.day && o.amount === r.amount && o.merchant === r.merchant; });
    });
    if (kept && (marks || bals) && again.rows.length >= (marks || bals)) return again;
    full.rows.forEach(function (r) { if (!r.time && r.bal === null && /^(?:할인|즉시\s*할인|포인트|적립|캐시백|수수료)/.test(r.merchant || '')) r.unsure = true; });
    return full;
  }
  /** 외화 금액만 있고 원화 금액이 없는 거래는 말없이 빠지지 않게 '금액을 못 읽었어요'로 남겨요 */
  function fxOnly(had, lines, out, opts) {
    var ref = T.kst(opts && opts.now || new Date()), ctx = { today: ymd(ref.y, ref.m, ref.d), y: 0, m: 0 }, name = '', day = '';
    lines.forEach(function (l, i) {
      var p = pieces(l, ctx);
      if (p.day) { day = p.day; if (p.head) name = ''; }
      if (p.texts.length) name = p.texts[0];
      if (had[i] === l || !name || !day) return;
      if (out.rows.some(function (r) { return r.day === day && String(r.merchant || '').indexOf(name) >= 0; })) return;
      out.rows.push({ day: day, time: null, merchant: name, amount: null, sign: 1, dir: 'out', cancel: false, preauth: false, inst: '', card: false, suspect: false, bits: [had[i]], bal: null, unsure: false });
    });
  }
  function parseAll(lines, opts) {
    opts = opts || {};
    var ref = T.kst(opts.now || new Date()), ctx = { today: ymd(ref.y, ref.m, ref.d), y: 0, m: 0 }, card = opts.kind === 'card';
    var out = { rows: [], headers: [], dayList: true, skipped: 0, header: false, capture: true, bank: !card };
    // 통장 하나의 화면이면 위쪽(계좌 이름·번호·잔액·단추)은 거래가 아니에요
    var cut = card || !MT.Balances ? 0 : MT.Balances.listAt(lines), top = [];
    var ps = lines.map(function (l) { var p = pieces(l, ctx); p.src = String(l).replace(/\s+/g, ' ').trim(); return p; });
    // 이름이 날짜보다 먼저 나오는 화면이면 바로 윗줄이 첫 거래의 이름이에요
    var above = cut ? ps[cut - 1] : null;
    // 거래가 '출금'이나 '출금 4,500원'으로 시작하고 날짜는 뒤에 나오는 화면이면, 그 말이 있는 줄부터가 첫 거래예요
    var words = [];
    for (var q = cut - 1; cut && q >= 0 && q >= cut - 3 && !ps[q].head && ps[q].bal === null; q--) if (ps[q].word) words.push(q);
    if (words.length === 1) cut = words[0];
    else if (above && above.amts.length && (above.word || above.amts[0].sign) && above.bal === null) cut--;
    else if (above && !above.empty && !above.head && !above.amts.length && above.bal === null && !/(?:통장|예금|계좌)$/.test(above.src)) top = [above];
    ps = ps.slice(cut);
    blurred(ps, ctx);
    ps = ps.filter(function (p) { return !p.empty; });
    heads(ps);
    var recs = columns(ps, card, top) || best(ps, top, card, cut > 0), day = '', live = recs.filter(function (r) { return r.x; }).length;
    // 금액이 안 읽힌 거래가 많으면 거래 목록이 아니라 계좌 목록 같은 다른 화면이에요
    if ((recs.length - live) * 2 > live) recs = recs.filter(function (r) { return r.x; });
    ps.forEach(function (p) {
      if (!p.day || (!p.head && out.headers[out.headers.length - 1] === p.day)) return;
      out.headers.push(p.day);
    });
    recs.forEach(function (r) {
      var own = r.ps.filter(function (p) { return p.day; })[0];
      day = own ? own.day : r.lost ? (out.headers[0] || '') : r.first ? r.day : day;
      r.day = day; r.own = !!own; r.late = !!own && !!own.blur && !own.amts.length && own.bal === null;
    });
    if (!card) unsureDays(recs, cut > 0, ps.some(function (p) { return p.head; }));
    // 이름 줄이 첫 거래의 앞에만 있고 나머지 거래는 그 자리에 이름이 없으면, 그 줄은 화면 제목이에요
    var title = recs.length > 1 && !recs.slice(1).some(function (r) { return r.ks.some(function (k, i) { return k === 'N' && !r.after[i]; }); });
    var rows = recs.map(function (r, i) { return rowOf(r, i, card, title && !i); }).filter(function (r) { return (r.amt > 0 && (r.day || ((r.time || r.sign || r.bal !== null) && r.name))) || (r.amt === null && r.day); });
    var ch = settle(rows, 'amt', 'bal');
    if (!card) refill(rows, ch);
    rows = rows.filter(function (r) { return !r.gone || r.name || r.time || r.linked; });
    rows.forEach(function (r) {
      var isIn = card ? r.sign < 0 : r.dir === 'in';
      out.rows.push({
        day: r.day || null, time: r.time || null, merchant: r.name, amount: r.amt, sign: isIn ? -1 : 1, dir: card ? '' : isIn ? 'in' : 'out', cancel: card && r.cancel, preauth: false,
        inst: r.inst, card: false, suspect: r.odd, bits: r.bits, bal: card ? null : r.bal, unsure: !card && (!r.dir || (!!r.byList && r.faint)), guess: r.lost || r.late, gap: r.lost || r.late
      });
    });
    return out;
  }

  /**
   * 날짜 줄 하나가 통째로 안 읽히면 그 거래에 바로 위 거래의 날짜가 붙어요. 그런 거래는 날짜를 확인받게 표시해요(r.late).
   * 거래마다 날짜가 적힌 화면이면 날짜가 없는 거래가, 날짜 머리글 화면이면 같은 날 안에서 시각이 거꾸로 가는 곳부터가 그래요.
   */
  function unsureDays(recs, whole, headed) {
    var n = recs.length, own = recs.filter(function (r) { return r.own; }).length, i, k;
    // 통장 화면의 맨 위 거래에 날짜가 없으면 그 날짜 줄이 안 읽힌 것이에요. 아래 거래의 날짜로 두고 확인받아요
    for (i = 0; whole && i < n && !recs[i].day; i++) for (k = i + 1; k < n && !recs[i].day; k++) if (recs[k].day) { recs[i].day = recs[k].day; recs[i].late = true; }
    function time(r) { var p = r.ps.filter(function (x) { return x.time; })[0]; return p ? p.time : ''; }
    if (own * 2 >= n || (own && !headed)) {
      for (i = 0; i < n; i++) {
        if (recs[i].own || !recs[i].day) continue;
        for (k = i + 1; k < n && !recs[k].own; k++);
        if (k >= n || recs[k].day !== recs[i].day) recs[i].late = true; // 위와 아래의 날짜가 같으면 그 사이도 그날이에요
      }
      return;
    }
    // 목록이 최근 것부터인지 오래된 것부터인지: 날짜 머리글의 순서
    var first = recs[0] && recs[0].day, last = n ? recs[n - 1].day : '', down = first > last ? 1 : first < last ? -1 : 0;
    for (i = 1; i < n && down; i++) {
      if (recs[i].own || !recs[i].day || recs[i].day !== recs[i - 1].day) continue;
      var a = time(recs[i - 1]), b = time(recs[i]);
      if (recs[i - 1].late || (a && b && (down > 0 ? b > a : b < a))) recs[i].late = true;
    }
  }

  function moved(r) { return r.dir === 'in' ? r.amt : -r.amt; }
  /**
   * 잔액으로 검산: 앞선 거래의 잔액(old)에서 이 금액만큼 움직이면 이 잔액이 되어야 해요.
   * 다른 줄들은 이어지는데(firm) 여기만 안 맞으면 숫자 하나가 잘못 읽힌 것이에요. 잔액 쪽이 틀렸으면 잔액만 고치고,
   * 금액 쪽이 틀렸으면(숫자가 비슷하고 위아래 잔액이 맞음) 셈한 금액으로 바꿔 확인받아요.
   */
  function proof(r, old, next, older, firm) {
    var d = r.bal - old.bal;
    if (Math.abs(d) === r.amt) { r.dimBal = false; return; }
    var want = next && next.amt !== null && next.bal !== null && next.dir ? next.bal - moved(next) : null; // 바로 뒤 거래로 셈한 이 거래의 잔액
    if (want !== null && want !== r.bal && Math.abs(want - old.bal) === r.amt) { r.bal = want; r.dimBal = false; r.dir = want > old.bal ? 'in' : 'out'; return; }
    // 걸러 본 목록('입금만 보기')은 잔액이 안 이어지는 것이 정상이에요. 숫자 하나 차이일 때만 확인받아요
    if (!firm) { if (r.blur || apart(r.amt, Math.abs(d)) < 2) r.odd = true; return; }
    var firmOld = !older || older.bal === null || old.amt === null || Math.abs(old.bal - older.bal) === old.amt;
    if (!firmOld && r.dir && older && Math.abs(r.bal - moved(r) - older.bal) === old.amt) return; // 앞선 거래의 잔액이 잘못 읽힌 것(그 차례에 고쳐요)
    r.odd = true;
    if ((want === null || want === r.bal) && firmOld && apart(r.amt, Math.abs(d)) <= (Math.abs(d) > 999 ? 2 : 1)) { r.amt = Math.abs(d); r.dir = d > 0 ? 'in' : 'out'; }
  }
  /** 두 금액이 숫자 몇 개만큼 다른지(잘못 읽히거나 빠지거나 붙은 숫자의 수, 6,639 ↔ 6,396 은 2) */
  function apart(a, b) {
    a = String(a); b = String(b);
    if (b === '0' || Math.abs(a.length - b.length) > 1) return 9;
    var row = [], i, j;
    for (j = 0; j <= b.length; j++) row[j] = j;
    for (i = 1; i <= a.length; i++) {
      var last = row[0]; row[0] = i;
      for (j = 1; j <= b.length; j++) { var up = row[j]; row[j] = Math.min(up + 1, row[j - 1] + 1, last + (a.charAt(i - 1) === b.charAt(j - 1) ? 0 : 1)); last = up; }
    }
    return row[b.length];
  }

  /**
   * 금액 줄이 안 읽힌 거래: 바로 앞선 거래와의 잔액 차이가 그 금액이에요. 셈한 것이라 확인받아요(그 차이도 모르면 금액 없음).
   * '잔액'이라는 말이 없는 화면에서는 금액 줄이 빠지면 잔액이 금액 자리로 밀려요. 부호도 잔액도 없는 금액은 그래서 확인받고, 잔액이 이어지면 바로잡아요.
   */
  function refill(rows, ch) {
    var a = rows[0], z = rows[rows.length - 1], order = a && z && a.day && z.day ? (a.day + a.time > z.day + z.time ? 1 : a.day + a.time < z.day + z.time ? -1 : 0) : 0;
    var step = ch.newestFirst === null ? order : ch.newestFirst ? 1 : -1, held = rows.some(function (r) { return r.bal !== null; });
    var pairs = rows.filter(function (r, i) { return r.bal !== null && step && rows[i + step] && rows[i + step].bal !== null; }).length, firm = ch.links > 1 && ch.links >= pairs * 0.6;
    rows.forEach(function (r, i) {
      var old = step ? rows[i + step] : null, next = step ? rows[i - step] : null;
      if (r.amt !== null && r.bal !== null && old && old.bal !== null) proof(r, old, next, rows[i + 2 * step], firm);
      else if (r.blur) r.odd = true; // 뭉개져 읽힌 금액인데 검산할 잔액이 없어요
      if (r.dimBal) {
        // 뭉개진 잔액은 바로 뒤 거래로 셈한 값과 같거나, 그 값에서 앞선 거래의 잔액까지 이 금액만큼 움직였을 때만 써요
        var back = next && next.amt !== null && next.bal !== null && next.dir ? next.bal - moved(next) : null;
        if (back !== r.bal) { r.bal = back !== null && old && old.bal !== null && Math.abs(back - old.bal) === r.amt ? back : null; if (r.bal !== null) { r.dir = back > old.bal ? 'in' : 'out'; r.odd = r.odd && !r.blur; } }
      }
      if (r.amt !== null && r.bal === null && !r.dimBal && !r.sign && !r.word && held) {
        r.odd = true;
        if (next && next.amt !== null && next.bal !== null && next.dir && next.bal + (next.dir === 'in' ? -next.amt : next.amt) === r.amt) { r.bal = r.amt; r.amt = null; }
      }
      if (r.amt !== null) return;
      r.odd = r.gone = true;
      // 바로 위 거래의 잔액에서 그 금액을 되돌린 값이 이 잔액이면, 이름이 안 읽혔어도 거래가 하나 있던 자리예요
      r.linked = !!(next && next.amt !== null && next.bal !== null && next.dir && next.bal + (next.dir === 'in' ? -next.amt : next.amt) === r.bal);
      if (r.bal === null || !old || old.bal === null || old.bal === r.bal) return;
      r.amt = Math.abs(r.bal - old.bal); r.dir = r.bal > old.bal ? 'in' : 'out';
      // '예금이자 222'처럼 원도 쉼표도 없는 작은 금액이 이름 뒤에 붙어 있었으면, 잔액 차이와 같으니 확실해요
      var end = /^(.+?)\s+(\d{1,3})$/.exec(r.name);
      if (end && +end[2] === r.amt) { r.name = end[1]; r.odd = false; }
    });
  }

  /**
   * '12월 18일' 머리글이 '122 182]'처럼 뭉개져 읽힌 줄: 그냥 두면 그 아래 거래에 위 날짜가 조용히 붙어요.
   * 위아래 머리글 사이에 드는 날짜로 하나로 정해지면 그 날짜로, 아니면 위 날짜로 두고, 어느 쪽이든 확인받아요(blur).
   */
  function blurred(ps, ctx) {
    var known = ps.filter(function (p) { return p.day; });
    if (!known.some(function (p) { return /월\s*\d{1,2}\s*일/.test(p.src); })) return;
    var down = known[0].day >= known[known.length - 1].day;
    ps.forEach(function (p, i) {
      // 줄 전체가 날짜이거나, 날짜 뒤에 시각이 있는 줄
      var m = !p.day && !p.amts.length && p.bal === null && !/[가-힣]{2}/.test(p.src) && /^(\d{1,2})(\S{1,2})\s(\d\S{1,3})(?=$|\s*[-·ㆍ]?\s*\d{1,2}:\d{2})/.exec(p.src);
      if (!m) return;
      var up = ps.slice(0, i).filter(function (x) { return x.day; }).pop(), dn = ps.slice(i + 1).filter(function (x) { return x.day; })[0], fit = {};
      if (!up && !dn) return;
      var hi = down ? up : dn, lo = down ? dn : up;
      [2, 1].forEach(function (n) {
        var d = m[3].slice(0, n), rest = m[3].length - n;
        if (!/^\d+$/.test(d) || rest < 1 || rest > 2) return;
        var v = dayOf(ctx, 0, +m[1] <= 12 ? +m[1] : +m[1].charAt(0), +d);
        if (v && (!hi || v <= hi.day) && (!lo || v >= lo.day)) fit[v] = 1;
      });
      fit = Object.keys(fit);
      if (fit.length !== 1 && !p.empty && !p.time) return;
      p.day = fit.length === 1 ? fit[0] : up ? up.day : dn.day;
      p.head = !p.time; p.blur = true; p.empty = false; p.texts = [];
    });
  }

  /** 날짜 옆에 하루 합계가 적힌 머리글('12월 20일 -50,000원'): 아래에 거래가 더 있으면 합계는 버려요 */
  function heads(ps) {
    ps.forEach(function (p, i) {
      if (!p.day || p.time || p.texts.length || p.pays.length || !p.amts.length) return;
      for (var k = i + 1; k < ps.length && !ps[k].day; k++) if (ps[k].amts.length) { p.head = true; p.amts = []; return; }
    });
  }

  /**
   * 줄마다 갈래 붙이기: H 날짜 머리글 · X 거래 금액 · B 잔액 · T 시각(과 날짜) · N 이름 · W 옮긴 방법·입출금 말 · C 취소·할부.
   * '잔액'이라는 말 없이 금액 아래에 부호 없이 나온 금액은 잔액이에요. far: 금액과 잔액 사이에 이름이나 여러 줄이 끼는 화면, how: '모바일 95,500원'처럼 옮긴 방법 옆의 금액이 0 바로 윗줄이 금액일 때만 잔액, 1 늘 잔액, 2 늘 거래
   */
  function kinds(ps, card, far, how) {
    var open = null, between = 0, under = {}, first = -1; // open: 아직 잔액이 안 나온 금액 줄, between: 그 뒤의 줄 수
    function form(p) { return (p.time ? 't' : '') + (p.how || p.pays.length ? 'h' : ''); }
    var ks = ps.map(function (p, i) {
      if (p.head) { open = null; return 'H'; }
      if (p.amts.length) {
        var named = p.texts.length > 0, said = p.word || p.hint || p.amts[0].sign;
        if (open && !card && p.bal === null && p.amts.length === 1 && !said && !named && (far || between < 2) && ((!p.pays.length && !p.how) || how === 1 || (!how && open === ps[i - 1] && (open.amts[0].sign || open.word)))) { open = null; under[form(p)] = (under[form(p)] || 0) + 1; return 'B'; }
        open = p.bal === null && p.amts.length < 2 ? p : null; between = 0;
        if (first < 0) first = i;
        return 'X';
      }
      if (p.bal !== null) { open = null; return 'B'; }
      between++;
      if (p.time || p.day) { if (p.texts.length && !far) open = null; return 'T'; }
      if (p.texts.length || p.pays.length) { if (!far) open = null; return 'N'; }
      return p.word || p.hint || p.how ? 'W' : 'C';
    });
    // 내려서 찍은 사진의 맨 위: 금액은 잘리고 잔액 줄만 남은 거래. 아래의 잔액 줄들과 모양이 같으면 거래가 아니에요
    var f = ps[first];
    if (f && !card && !f.texts.length && !f.word && !f.hint && !f.amts[0].sign && f.amts.length === 1 && (form(f) || !first) && under[form(f)] > (first ? 1 : 0)) ks[first] = 'B';
    return ks;
  }

  /** 금액 줄마다 거래 하나. tail: { N, T, W } 이름·시각·말이 금액 뒤에 나오는 화면인지 */
  function split(ps, ks, tail, whole) {
    var recs = [], cur = null, wait = [], day = '', dim = false, left = 0, i, j; // dim: 날짜 머리글이 뭉개져 읽혔어요
    function give(r, p, k, after) { r.ps.push(p); r.ks.push(k); r.after.push(!!after); }
    function room(r, k, p) { return !r.ks.some(function (x, n) { return x === k || (k === 'T' && ((p.time && r.ps[n].time) || (p.day && r.ps[n].day))) || (k === 'N' && x === 'X' && r.ps[n].texts.length); }); }
    for (i = 0; i < ps.length; i++) {
      var p = ps[i], k = ks[i];
      if (k === 'H') { left += wait.length; wait = []; cur = null; day = p.day; dim = !!p.blur; continue; }
      if (k === 'X') {
        var r = { ps: [], ks: [], after: [], x: p, day: day, dim: dim, first: !cur, closed: false };
        wait.forEach(function (w) { give(r, w.p, w.k); });
        wait = []; give(r, p, 'X'); recs.push(r); cur = r;
        continue;
      }
      if (k === 'B' && (!cur || cur.closed)) {
        // 금액 없이 잔액부터 나온 거래: 금액이 안 읽혔어요. 그 이름을 다음 거래에 붙이지 않게 따로 둬요(내려서 찍은 사진의 맨 위면 잘린 것이라 버려요)
        if (recs.length || day || whole) {
          var g = { ps: [], ks: [], after: [], x: null, day: day, dim: dim, first: !cur, closed: true };
          wait.forEach(function (w) { give(g, w.p, w.k); });
          give(g, p, 'B'); recs.push(g); cur = g;
        }
        wait = [];
        continue;
      }
      if (k === 'B') {
        // 잔액이 나오면 금액과 잔액 사이의 줄은 모두 이 거래의 것이에요
        wait.forEach(function (w) { give(cur, w.p, w.k, true); });
        wait = []; give(cur, p, 'B', true); cur.closed = true;
        continue;
      }
      if (cur && !wait.length && (k === 'C' || (tail[k] && room(cur, k, p)))) { give(cur, p, k, true); continue; }
      wait.push({ p: p, k: k });
    }
    for (j = 0; j < wait.length; j++) if (wait[j].k !== 'C') left++;
    return { recs: recs, left: left };
  }

  /** 나누는 방법마다 얼마나 잘 들어맞는지 보고 가장 나은 것 */
  function best(ps, top, card, whole) {
    var win = null, high = -1e9, tail, far, how, lead, v;
    // 이름이 금액과 한 줄에 있고 시각만 따로 적힌 화면은, 증거가 같으면 시각이 아래에 있는 쪽이에요('스타벅스 -4,500원' / '14:20 | 체크카드')
    var onX = 0, bare = 0, dated = 0;
    ps.forEach(function (p) { if (p.amts.length && p.texts.length + p.pays.length) onX++; if (p.time && !p.day && !p.amts.length) bare++; if (p.time && p.day) dated++; });
    var under = onX && bare > dated;
    for (var o = 0; o < (card ? 1 : 6); o++) {
      far = o & 1; how = o >> 1;
      for (lead = 0; lead <= top.length; lead++) {
        var all = lead ? top.concat(ps) : ps, ks = kinds(all, card, !!far, how);
        for (v = 0; v < 8; v++) {
          tail = { N: !!(v & 1), T: !!(v & 2), W: !!(v & 4) };
          var s = split(all, ks, tail, whole), pt = points(s) - 0.02 * (far + (how ? 1 : 0) + lead + (v & 1) + (v & 4) / 4) - (tail.T === !!under ? 0 : 0.02);
          if (pt > high + 1e-9) { high = pt; win = s.recs; }
        }
      }
    }
    return win || [];
  }
  function points(s) {
    var pt = -0.6 * s.left, timed = 0, n = s.recs.filter(function (r) { return r.x; }).length, rows, side = { N: [0, 0], T: [0, 0] };
    s.recs.forEach(function (r) { if (r.x && r.ps.some(function (p) { return p.time; })) timed++; });
    s.recs.forEach(function (r) {
      var name = -1, times = 0, words = 0, own = 0;
      r.ps.forEach(function (p, i) {
        var k = r.ks[i], here = k === 'X' || k === 'N' || k === 'W'; // 시각이나 잔액 옆의 말은 이름보다 옮긴 방법일 때가 많아요
        if (k === 'N') own++;
        if (k === 'W') words++;
        if (p.time) times++;
        if (side[k] && r.x) side[k][r.after[i] ? 1 : 0]++;
        name = Math.max(name, p.texts.length ? (here ? 1 : 0.8) : p.pays.length ? (here ? 0.9 : 0.5) : p.hint ? 0.8 : p.how ? (!here || !r.x ? 0 : r.x.amts[0].sign || r.x.word || r.x.hint ? 0.5 : -0.1) : -1);
      });
      if (!r.x) { // 금액이 안 읽힌 거래: 이름과 시각이 제자리에 있으면 깎지 않아요
        if (r.ps.length > 1) pt += name + (timed > n / 2 ? (times ? 0.5 : -0.5) : 0) - 1.5;
        return;
      }
      pt += name;
      pt -= 0.3 * Math.max(0, own - 1) + Math.max(0, times - 1) + 0.3 * Math.max(0, words - 1);
      if (timed > n / 2) pt += times ? 0.5 : -0.5;
      // 거래가 하나뿐인데 날짜만(시각 없이) 금액 아래에 있으면 거래라는 증거가 없어요('1,234,500원 / 12월 25일')
      if (n === 1 && r.ps.some(function (p, i) { return r.after[i] && p.day && !p.time; })) pt -= 3;
    });
    // 이름과 시각의 자리는 화면 안에서 늘 같아요: 어떤 거래는 금액 앞, 어떤 거래는 뒤인 나눔은 틀린 것이에요
    ['N', 'T'].forEach(function (k) { pt -= 1.2 * Math.min(side[k][0], side[k][1]); });
    rows = s.recs.map(function (r) { return { a: r.x ? r.x.amts[0].v : null, b: balOf(r), x: r.x }; });
    var held = rows.filter(function (r) { return r.x && r.b !== null; }).length;
    pt -= 0.5 * Math.min(held, n - held); // 잔액도 거래마다 있거나 아예 없어요
    return pt + chain(rows, 'a', 'b').links;
  }
  function balOf(r) {
    for (var i = 0; i < r.ps.length; i++) {
      if (r.ks[i] === 'B') return r.ps[i].bal !== null ? r.ps[i].bal : r.ps[i].amts[0].v;
      if (r.ks[i] === 'X') { if (r.ps[i].bal !== null) return r.ps[i].bal; if (r.ps[i].amts.length > 1) return r.ps[i].amts[1].v; }
    }
    return null;
  }

  /**
   * 이름이 먼저 죽 나오고 금액이 뒤에 몰려 나온 글(사진의 왼쪽 칸 → 오른쪽 칸 순서로 읽힌 것)은 차례대로 짝지어요. 그런 글이 아니면 null.
   * 왼쪽 칸은 거래마다 한 줄에서 세 줄(이름, 시각이나 옮긴 방법)이고, 날짜 머리글 사이의 줄 수가 모두 맞아떨어질 때만 짝지어요.
   */
  function columns(ps, card, top) {
    function named(p) { return p.texts.length + p.pays.length > 0 || !!p.hint || !!p.how; }
    var ks = kinds(ps, card, false, 0), first = ks.indexOf('X'), left = [], money = [], days = 0, bare = true, cur = null, i, q;
    if (first < 0) return null;
    for (i = 0; i < ps.length; i++) {
      var k = ks[i], p = ps[i];
      if (i < first) {
        if (k === 'B') return null;
        if (p.day) days++;
        if (k !== 'C') left.push({ p: p, k: k });
      } else if (k === 'X') {
        if (p.texts.length) bare = false;
        cur = { ps: [p], ks: ['X'], after: [false], x: p, day: '', first: true }; money.push(cur);
      } else if (k === 'B') { if (cur) { cur.ps.push(p); cur.ks.push('B'); cur.after.push(true); cur = null; } }
      else if (k === 'H' || named(p) || p.day || p.time) return null; // 금액 뒤에 이름이나 날짜·시각이 또 나오면 칸을 따로 읽은 글이 아니에요
    }
    var body = left.filter(function (x) { return x.k !== 'H'; }), names = body.filter(function (x) { return x.p.texts.length + x.p.pays.length > 0; }), day = '', recs = null;
    if (!bare || money.length < 2 || body.filter(function (x) { return named(x.p); }).length < money.length - 1 || body.length < 2) return null;
    [1, 2, 3].forEach(function (n) {
      // 이름이 날짜보다 먼저 나오는 화면이면 첫 거래의 이름은 바로 윗줄에 있어요
      var lead = top.length && body.length === n * money.length - 1 && (!left.length || left[0].k !== 'H') ? [{ p: top[0], k: 'N' }] : [];
      if (recs || body.length + lead.length !== n * money.length) return;
      var out = [], one = [], ok = true;
      lead.concat(left).forEach(function (x) {
        if (x.k === 'H') { if (one.length) ok = false; day = x.p.day; return; }
        one.push(x);
        if (one.length === n) { out.push({ list: one, day: day }); one = []; }
      });
      // 묶음마다 이름이 하나씩은 있어야 해요
      if (ok && out.every(function (g) { return g.list.some(function (x) { return named(x.p); }); })) recs = out;
      day = '';
    });
    if (!recs) {
      // 이름이 나올 때마다 새 거래, 그 뒤의 시각이나 옮긴 방법은 그 거래의 것으로 보아 수가 맞으면
      var list = [], cur2 = null;
      day = '';
      left.forEach(function (x) {
        if (x.k === 'H') { day = x.p.day; cur2 = null; return; }
        if (cur2 && !x.p.day && !x.p.texts.length && !cur2.how) { cur2.list.push(x); cur2.how = true; return; }
        cur2 = { list: [x], day: x.p.day || day, how: false }; list.push(cur2);
      });
      if (list.length === money.length && list.every(function (g) { return g.list.some(function (x) { return named(x.p); }); })) recs = list;
    }
    if (!recs && names.length === money.length) {
      // 시각이나 방법이 빠진 거래가 있어도 이름 수가 금액 수와 같으면 이름마다 하나씩
      recs = [];
      left.forEach(function (x) {
        if (x.k === 'H') { day = x.p.day; return; }
        if (names.indexOf(x) >= 0) recs.push({ list: [x], day: x.p.day || day });
        else if (recs.length && x.k === 'T' && !recs[recs.length - 1].list.some(function (y) { return y.p.time; }) && left[0].k !== 'T' && !(left[0].k === 'H' && left[1] && left[1].k === 'T')) recs[recs.length - 1].list.push(x);
      });
      var ts = body.filter(function (x) { return x.k === 'T'; });
      if (ts.length === money.length) recs.forEach(function (g, gi) { if (!g.list.some(function (y) { return y.p.time; })) g.list.push(ts[gi]); });
    }
    if (!recs) {
      // 짝을 못 지었는데 날짜가 여럿이면 어느 금액이 어느 날 것인지 몰라요
      if (days < 2) return null;
      money.forEach(function (r) { r.lost = true; });
      return money;
    }
    // 부호도 '잔액'이라는 말도 없이 금액과 잔액이 번갈아 나온 글은, 하나만 빠져도 잔액이 금액 자리로 밀려요. 잔액이 이어지지 않으면 확인받아요
    var plain = money.every(function (r) { return !r.x.amts[0].sign && !r.x.word; }), told = ps.some(function (p) { return p.bal !== null; });
    var held = money.filter(function (r) { return balOf(r) !== null; }).length;
    if (plain && !told && held && chain(money.map(function (r) { return { a: r.x.amts[0].v, b: balOf(r) }; }), 'a', 'b').links < (held - 1) / 2) money.forEach(function (r) { r.odd = true; });
    return money.map(function (r, i) {
      // 묶음에서 먼저 나온 말이 이름이고, 뒤의 것은 옮긴 방법이에요
      var at = -1;
      recs[i].list.forEach(function (x, n) { if (at < 0 && named(x.p)) at = n; });
      recs[i].list.slice().reverse().forEach(function (x, n, all) { r.ps.unshift(x.p); r.ks.unshift(all.length - 1 - n === at ? 'N' : 'T'); r.after.unshift(false); });
      r.day = recs[i].day;
      return r;
    });
  }

  /** 거래 하나로 모으기: 이름은 금액과 같은 줄 → 이름만 적힌 줄 → 시각 옆 → 잔액 옆 순서로, 결제 수단 같은 말은 다른 이름이 없을 때만 */
  function rowOf(r, at, card, title) {
    var x = r.x, o = { day: r.day, time: '', amt: x ? x.amts[0].v : null, sign: x ? x.amts[0].sign : 0, blur: !!x && !!x.blur, dimBal: r.ps.some(function (p) { return p !== x && p.blur && (p.bal !== null || p.amts.length); }), bal: isNaN(balOf(r)) ? null : balOf(r), lost: !!r.lost, odd: !!r.odd, late: !!r.late || !!r.dim, word: '', hint: '', cancel: false, inst: '', bits: [], name: '' };
    var on = [], own = [], near = [], head = [], weak = ['', '', '']; // weak: 금액 줄 · 이름 줄 · 시각이나 잔액 옆에 적힌, 이름일 수도 있는 말
    r.ps.forEach(function (p, i) {
      if (p.time && !o.time) o.time = p.time;
      o.word = o.word || p.word; o.hint = o.hint || p.hint;
      var at3 = r.ks[i] === 'X' ? 0 : r.ks[i] === 'N' || r.ks[i] === 'W' ? 1 : 2;
      weak[at3] = weak[at3] || p.pays[0] || p.how;
      if (p.inst) o.inst = p.inst;
      if (p.cancel) o.cancel = true;
      if (p.texts.length) (r.ks[i] === 'X' ? on : r.ks[i] === 'N' ? (title && !r.after[i] ? head : own) : near).push(p.texts.join(' '));
      o.bits.push(p.src);
    });
    if (!on.length && !own.length && !near.length) own = head;
    // 맨 처음 거래 앞에는 화면 제목이 섞이기 쉬워서 가장 가까운 줄만 봐요
    if (!at && own.length > 1 && !r.after[r.ks.indexOf('N')]) own = own.slice(-1);
    // 부호가 있으면 '추가입금' 같은 이름 속의 말보다 부호가 먼저예요
    o.word = o.word || (o.sign && !card ? '' : o.hint);
    o.faint = !on.length && !own.length && !near.length; // 이름이 '모바일'·'카카오페이' 같은 말뿐: 부호도 없으면 잔액을 거래로 본 것일 수 있어 확인받아요
    o.name = nameOf(on.length ? on : own.length ? own : near.slice(0, 1), weak[0] || weak[1] || weak[2]);
    return o;
  }
  /** 가게·사람 이름: 앞뒤 '출금/입금' 말은 떼고, 이름이 없으면 어떻게 옮겼는지('자동이체')라도 */
  function nameOf(texts, how) {
    var t = (texts || []).join(' ').replace(/^[ᄀ-ᇿ㄰-㆏]+\s*/, '').replace(/\s+/g, ' ').trim();
    return (t || how || '').slice(0, 60);
  }

  /**
   * 입금/출금 정하기. rows 의 word('in'|'out'), sign(-1|0|1), 금액, 잔액을 보고 dir 을 채워요('' = 모름).
   * 이어진 잔액이 두 줄 넘게 금액만큼 움직였으면 그 방향이 가장 믿을 만해요(사진에서 '-'는 잘 안 읽혀요).
   * 금액 k 와 잔액 b 의 칸 이름은 부르는 쪽에서 알려 줘요.
   */
  function settle(rows, k, b) {
    var minus = rows.some(function (r) { return r.sign < 0; }), plus = rows.some(function (r) { return r.sign > 0; }), ch = chain(rows, k, b);
    rows.forEach(function (r, i) {
      r.dir = (ch.links > 1 && ch.newestFirst !== null && ch.dir[i]) || r.word || (r.sign < 0 ? 'out' : r.sign > 0 ? 'in' : '') || ch.dir[i] || '';
    });
    // 나간 돈에만 '-'를 붙이는 화면(카카오뱅크 등)이면 부호 없는 것은 들어온 돈, '+'만 붙이는 화면이면 반대예요
    if (minus || plus) rows.forEach(function (r) { if (!r.dir) { r.dir = minus ? 'in' : 'out'; r.byList = true; } });
    return ch;
  }
  /** 이어진 두 줄의 잔액 차이가 금액과 맞는지로 입금/출금과 줄 순서(위가 최근인지)를 알아내요 */
  function chain(rows, k, b) {
    var down = 0, up = 0, dir = [], i, A, B, d;
    function has(r) { return r[b] !== null && r[b] !== undefined && r[b] !== ''; }
    for (i = 0; i + 1 < rows.length; i++) {
      A = rows[i]; B = rows[i + 1];
      if (!has(A) || !has(B)) continue;
      d = Math.round(A[b] - B[b]);
      if (d && Math.abs(d) === Math.round(A[k])) down++;
      if (d && Math.abs(d) === Math.round(B[k])) up++;
    }
    for (i = 0; (down || up) && i + 1 < rows.length; i++) {
      A = rows[i]; B = rows[i + 1];
      if (!has(A) || !has(B)) continue;
      d = Math.round(A[b] - B[b]);
      if (down >= up) { if (Math.abs(d) === Math.round(A[k])) dir[i] = d > 0 ? 'in' : 'out'; }
      else if (Math.abs(d) === Math.round(B[k])) dir[i + 1] = d < 0 ? 'in' : 'out';
    }
    return { dir: dir, newestFirst: down === up ? null : down > up, links: Math.max(down, up) };
  }
  /** 오래된 것부터 차례로. 날짜(와 시각)가 같은 줄은 화면에 놓인 순서를 따라요(맨 끝 줄의 잔액이 지금 잔액이 되게) */
  function oldFirst(rows) {
    var ch = chain(rows, 'amount', 'balance'), n = rows.length;
    var flip = ch.newestFirst !== null ? ch.newestFirst : n > 1 && String(rows[0].date) > String(rows[n - 1].date);
    var list = rows.map(function (r, i) { return { r: r, i: flip ? n - i : i }; });
    list.sort(function (x, y) { return x.r.date < y.r.date ? -1 : x.r.date > y.r.date ? 1 : x.i - y.i; });
    return list.map(function (x) { return x.r; });
  }

  MT.BankList = { parse: parse, settle: settle, chain: chain, oldFirst: oldFirst, isWord: isWord, W_OUT: W_OUT, W_IN: W_IN, W_HOW: W_HOW };
})(MT);

;
/*
 * 실시간 가계부 — 보유 자산 계산
 * 주식·코인·금·외화는 수량 × 시세로, 펀드·부동산·그 밖의 자산은 직접 넣은 값으로, 차량은 산 값에서 해마다 15%씩 줄여 어림합니다.
 * 평가금액·매입금액·손익·수익률, 계좌(증권사)별 묶음, 붙여넣은 글 읽기, 받은 시세 반영을 여기서 합니다.
 * 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';
  var T = MT.time;

  var TYPES = ['주식', '코인', '금', '외화', '펀드', '현금', '부동산', '차량', '기타'];
  var LIVE = { '주식': 1, '코인': 1, '금': 1, '외화': 1 };          // 시세를 자동으로 받는 종류
  var INVEST = { '주식': 1, '코인': 1, '금': 1, '외화': 1, '펀드': 1, '현금': 1 }; // 투자 칸에 보이는 종류
  var MANUAL = { '펀드': 1, '부동산': 1, '기타': 1 };               // 값을 직접 넣는 종류(펀드는 공개된 실시간 시세가 없어 평가금액을 넣어요)
  var GRAMS = { 'g': 1, '돈': 3.75, 'kg': 1000, '냥': 37.5 };
  var CAR_RATE = 0.15;     // 차량은 해마다 15%씩 값이 준다고 어림해요
  var STALE_DAYS = 180;    // 부동산 값을 확인한 지 이만큼 지나면 다시 확인하라고 알려요
  var STALE_FUND = 35;     // 펀드는 값이 더 자주 바뀌니 한 달 남짓
  var CUR_KO = { '달러': 'USD', '미국달러': 'USD', '미화': 'USD', '엔': 'JPY', '엔화': 'JPY', '유로': 'EUR', '위안': 'CNY', '위안화': 'CNY', '파운드': 'GBP', '홍콩달러': 'HKD' };
  var CUR_NAME = { USD: '미국 달러', JPY: '일본 엔', EUR: '유로', CNY: '중국 위안', GBP: '영국 파운드', HKD: '홍콩 달러', AUD: '호주 달러', CAD: '캐나다 달러', CHF: '스위스 프랑', SGD: '싱가포르 달러', VND: '베트남 동', THB: '태국 바트', TWD: '대만 달러' };
  var TYPE_WORDS = [
    ['주식', /^(주식|국내\s*주식|해외\s*주식|미국\s*주식|etf|etn|리츠|종목|증권)$/i],
    ['코인', /^(코인|가상\s*자산|가상\s*화폐|암호\s*화폐|crypto)$/i],
    ['금', /^(금|금\s*현물|골드|gold|krx\s*금|금\s*통장)$/i],
    ['외화', /^(외화|외화\s*예금|환전|달러)$/],
    ['펀드', /^(펀드|투자\s*신탁|연금\s*펀드|채권|국채|회사채|els|elb|dls|dlb)$/i],
    ['현금', /^(현금|예수금|예탁금|원화|krw)$/i],
    ['부동산', /^(부동산|아파트|집|주택|오피스텔|빌라|토지|땅|상가)$/],
    ['차량', /^(차량|자동차|차|오토바이|바이크)$/],
    ['기타', /^(기타|그\s*밖의?\s*자산|기타\s*자산)$/]
  ];
  var COINS = /^(BTC|ETH|XRP|SOL|DOGE|ADA|TRX|AVAX|LINK|DOT|BCH|ETC|SUI|USDT|USDC|SHIB|XLM|HBAR|NEAR|APT|ARB|SAND|MANA|EOS|QTUM|BTG|MED|STX|SEI|ONDO|PEPE|WLD|ENA|KAIA|BORA|ATOM|POL|AAVE|UNI|ALGO)$/;

  function str(v) { return v == null ? '' : String(v); }
  function round(n) { return Math.round(Number(n) || 0); }
  /** '1,234.5원' · '12g' · '≈1,234,567' → 숫자 (없으면 0) */
  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    var m = /-?\d[\d,]*(?:\.\d+)?(?:e[-+]?\d{1,2}(?![\d가-힣A-Za-z]))?|-?\.\d+/i.exec(str(v).replace(/[−–]/g, '-'));
    if (!m) return 0;
    var n = Number(m[0].replace(/,/g, ''));
    return isFinite(n) ? n : 0;
  }
  /**
   * 사람이 칸에 적은 금액이나 수량. 빈 칸은 '', 알 수 없는 글은 null.
   * '3억 5천만', '12만5천', '₩10,000원'처럼 적어도 돼요. 소수점은 dec가 참일 때만 남기고 아니면 반올림해요
   */
  var SMALL = /^(?:((\d+(?:\.\d+)?)?천))?(?:((\d+(?:\.\d+)?)?백))?(?:((\d+(?:\.\d+)?)?십))?(\d+(?:\.\d+)?)?(조|억|만)?/, BIG = { '조': 1e12, '억': 1e8, '만': 1e4 };
  function amount(v, dec) {
    if (typeof v === 'number') return isFinite(v) ? (dec ? v : Math.round(v)) : null;
    var s = str(v).normalize('NFKC').replace(/[−–—]/g, '-').replace(/^\s*(?:약|≈|\+)\s*/, '').trim(), neg = false, n = 0, last = 1e16, m;
    if (!s) return '';
    if (/\d\s+[\d.]/.test(s)) return null; // 수가 둘이면 어느 것인지 몰라요
    s = s.replace(/[\s,₩\\]/g, '').replace(/^KRW|KRW$/i, '').replace(/원정?$/, '');
    if (dec) s = s.replace(/^\$|(?:USD|그램|g|주|개|좌|돈|\$)$/i, '');
    if (s.charAt(0) === '-') { neg = true; s = s.slice(1); }
    if (!s) return null;
    if (/^(?:\d+\.?\d*|\.\d+)$/.test(s)) {
      if (!dec && /\.\d{3,}$/.test(s)) return null; // 12.500 은 12,500 인지 12.5 인지 알 수 없어요
      n = Number(s);
    } else if (dec && /^\d+(?:\.\d+)?e-\d{1,2}$/i.test(s)) n = Number(s);
    else {
      while (s) {
        m = SMALL.exec(s);
        if (!m[0]) return null;
        var part = (m[1] ? (m[2] ? +m[2] : 1) * 1000 : 0) + (m[3] ? (m[4] ? +m[4] : 1) * 100 : 0) + (m[5] ? (m[6] ? +m[6] : 1) * 10 : 0) + (m[7] ? +m[7] : 0), unit = BIG[m[8]] || 1;
        if (unit >= last || (unit === 1 && m[0] !== s)) return null;
        n += (m[1] || m[3] || m[5] || m[7] ? part : 1) * unit; last = unit; s = s.slice(m[0].length);
      }
    }
    if (!isFinite(n) || n > 1e15) return null;
    if (!dec) n = Math.round(n);
    return neg && n ? -n : n;
  }
  /** 칸에 넣어 보여 줄 수(아주 작은 수도 8e-7 이 아니라 0.0000008 로) */
  function plainNum(x) {
    if (typeof x !== 'number' || !isFinite(x)) return x;
    var s = String(x);
    return /e-/.test(s) ? x.toFixed(14).replace(/0+$/, '') : s;
  }
  function today() { return T.now(new Date()).slice(0, 10); }
  function normDay(v) {
    var m = /(\d{4})\s*[.\-\/년]\s*(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})/.exec(str(v));
    return m ? m[1] + '-' + T.pad(+m[2]) + '-' + T.pad(+m[3]) : '';
  }
  function normType(t) {
    var s = str(t).trim();
    if (!s) return '';
    if (TYPES.indexOf(s) >= 0) return s;
    for (var i = 0; i < TYPE_WORDS.length; i++) if (TYPE_WORDS[i][1].test(s)) return TYPE_WORDS[i][0];
    return '';
  }
  /** 종류를 안 적었으면 코드·이름으로 짐작해요 */
  function guessType(h) {
    var code = str(h.code).trim().toUpperCase(), name = str(h.name).trim(), group = str(h.group);
    if (/^(A?\d{6}|[0-9][0-9A-Z]{5})$/.test(code)) return '주식';
    if (/^KRW-/.test(code) || COINS.test(code) || (code && /업비트|빗썸|코인원|코빗|upbit|bithumb/i.test(group))) return '코인';
    if (code === 'KRX' || /^금(\s|$|\d|현물)/.test(name)) return '금';
    if (CUR_KO[code] || CUR_KO[name] || /^(USD|JPY|EUR|CNY|GBP|HKD)$/.test(code)) return '외화';
    if (!code && /예수금|예탁금|^현금/.test(name)) return '현금';
    if (!code && /펀드|투자신탁/.test(name)) return '펀드';
    return '';
  }
  function isKrx(code) { return /^[0-9][0-9A-Z]{5}$/.test(code); }
  function normCode(type, code) {
    var raw = str(code).trim(), c = raw.toUpperCase().replace(/\s+/g, '');
    if (type === '주식') {
      c = c.replace(/^KRX:/, '');
      if (/^A\d{6}$/.test(c)) c = c.slice(1);
      if (/^\d{1,5}$/.test(c)) c = ('000000' + c).slice(-6); // 엑셀이 앞의 0 을 지운 국내 코드
      return c.replace(/[^A-Z0-9.:\-]/g, '').slice(0, 20);
    }
    if (type === '코인') return c.replace(/^KRW-/, '').replace(/[^A-Z0-9]/g, '').slice(0, 12);
    if (type === '외화') return CUR_KO[raw] || c.replace(/[^A-Z]/g, '').slice(0, 3);
    if (type === '금') return 'KRX';
    if (type === '현금') return '';
    return c.slice(0, 20);
  }
  function normUnit(type, unit) {
    if (type !== '금') return '';
    var u = str(unit).trim().toLowerCase();
    if (u === '그램' || u === 'gram' || u === '그람') u = 'g';
    return GRAMS[u] ? u : 'g';
  }
  function defaultName(h) {
    if (h.type === '금') return '금 (KRX 금시장)';
    if (h.type === '현금') return '예수금';
    if (h.type === '외화') return CUR_NAME[h.code] || h.code || '외화';
    if (h.type === '차량') return '자동차';
    if (h.type === '부동산') return '부동산';
    return h.code || h.type;
  }

  /** 시트·화면에서 온 한 줄을 바른 모양으로 */
  function clean(h) {
    h = h || {};
    var type = normType(h.type) || guessType(h) || '기타';
    var o = {
      id: str(h.id).trim(), group: str(h.group).trim().slice(0, 40), type: type, name: str(h.name).trim().slice(0, 80),
      code: normCode(type, h.code), qty: Math.max(0, num(h.qty)), unit: normUnit(type, h.unit), cost: Math.max(0, num(h.cost)),
      price: h.price === '' || h.price == null ? null : num(h.price), priceAt: str(h.priceAt).slice(0, 16), source: str(h.source).trim(),
      bought: normDay(h.bought), include: !(h.include === false || str(h.include).toUpperCase() === 'FALSE'), memo: str(h.memo).slice(0, 200)
    };
    if (!(o.price > 0)) o.price = null;
    if (MANUAL[type] || type === '차량') o.qty = 1;
    if (!o.name) o.name = defaultName(o);
    if (h.value !== undefined && h.value !== '' && h.value !== null) o.value = round(num(h.value));
    return o;
  }

  // ---- 값 계산 -------------------------------------------------------------------
  function units(h) { return (Number(h.qty) || 0) * (h.type === '금' ? (GRAMS[h.unit] || 1) : 1); }
  function carValue(h, day) {
    var base = 0, from = '';
    if (h.price > 0) { base = h.price; from = str(h.priceAt).slice(0, 10); } else { base = Number(h.cost) || 0; from = h.bought; }
    if (!base) return 0;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(from || '')) return round(base);
    var years = Math.max(0, (T.toMs(day + ' 00:00') - T.toMs(from + ' 00:00')) / 86400000 / 365.25);
    return round(base * Math.pow(1 - CAR_RATE, years));
  }
  /** 평가금액(원) */
  function valueOf(h, day) {
    day = day || today();
    if (h.type === '현금') return round(h.qty);
    if (h.type === '차량') return carValue(h, day);
    if (MANUAL[h.type]) return round(h.price > 0 ? h.price : h.cost);
    if (!(h.price > 0)) return round(h.cost); // 아직 시세를 못 받았으면 산 값으로 어림해요
    return round(units(h) * h.price);
  }
  /** 한 종목의 평가: 평가금액, 매입금액, 손익, 수익률, 평균 단가 */
  function evaluate(h, day) {
    var v = valueOf(h, day), c = Number(h.cost) || 0;
    var noPrice = !!LIVE[h.type] && !(h.price > 0);
    var priced = h.type !== '현금' && h.type !== '차량' && c > 0 && !noPrice;
    var u = units(h);
    return {
      value: v, cost: priced ? c : 0, pnl: priced ? v - c : 0, rate: priced ? (v - c) / c : 0, priced: priced, noPrice: noPrice,
      avg: LIVE[h.type] && c > 0 && u > 0 ? c / u : 0, grams: h.type === '금' ? u : 0,
      stale: MANUAL[h.type] ? staleDays(h, day) : 0
    };
  }
  function staleDays(h, day) {
    var at = str(h.priceAt).slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(at)) return 0;
    var d = Math.round((T.toMs(day + ' 00:00') - T.toMs(at + ' 00:00')) / 86400000);
    return d >= (h.type === '펀드' ? STALE_FUND : STALE_DAYS) ? d : 0;
  }
  /** 순자산에 더할 보유 자산 합계 */
  function total(list, day) {
    day = day || today();
    var s = 0;
    (list || []).forEach(function (h) { if (h.include !== false) s += valueOf(h, day); });
    return s;
  }
  /** 화면용 묶음: 투자(계좌별), 종류별 합계 */
  function summary(list, day) {
    day = day || today();
    var inv = { value: 0, cost: 0, priced: 0, cash: 0, count: 0 }, byType = {}, groups = {}, order = [], others = [];
    (list || []).forEach(function (h) {
      var e = evaluate(h, day), on = h.include !== false;
      if (on) byType[h.type] = (byType[h.type] || 0) + e.value;
      if (!INVEST[h.type]) { others.push({ h: h, e: e }); return; }
      var name = h.group || '그 밖의 투자';
      var g = groups[name];
      if (!g) { g = groups[name] = { name: name, items: [], value: 0, cost: 0, priced: 0, cash: 0 }; order.push(name); }
      g.items.push({ h: h, e: e });
      if (!on) return;
      g.value += e.value; inv.value += e.value; inv.count++;
      if (e.priced) { g.cost += e.cost; g.priced += e.value; inv.cost += e.cost; inv.priced += e.value; }
      if (h.type === '현금') { g.cash += e.value; inv.cash += e.value; }
    });
    function fin(x) { x.pnl = x.priced - x.cost; x.rate = x.cost ? x.pnl / x.cost : 0; return x; }
    var gl = order.map(function (k) {
      var g = fin(groups[k]);
      g.items.sort(function (a, b) { return (a.h.type === '현금') - (b.h.type === '현금') || b.e.value - a.e.value; });
      return g;
    }).sort(function (a, b) { return b.value - a.value; });
    others.sort(function (a, b) { return b.e.value - a.e.value; });
    return { total: total(list, day), byType: byType, invest: fin(inv), groups: gl, others: others };
  }

  // ---- 시세 ----------------------------------------------------------------------
  /** 이 종목의 시세를 어디서 받는지: 'stock:005930', 'us:AAPL', 'coin:BTC', 'gold:KRX', 'fx:USD' (받지 않으면 '') */
  function quoteKey(h) {
    if (!h || !h.code) return '';
    if (h.type === '주식') return (isKrx(h.code) ? 'stock:' : 'us:') + h.code;
    if (h.type === '코인') return 'coin:' + h.code;
    if (h.type === '금') return 'gold:KRX';
    if (h.type === '외화') return /^[A-Z]{3}$/.test(h.code) && h.code !== 'KRW' ? 'fx:' + h.code : '';
    return '';
  }
  function cleanPrice(p) { p = Number(p) || 0; return p >= 100 ? Math.round(p * 100) / 100 : Math.round(p * 1e6) / 1e6; }
  /**
   * 받은 시세 넣기. quotes: { 'stock:005930': { price: 71200, src: '네이버' }, ... }
   * 돌려줌: { changed: 시트에 다시 쓸 줄, failed: 시세를 못 받은 ID, ok: 받은 수 }
   */
  function applyQuotes(list, quotes, at, day) {
    day = day || today();
    var changed = [], failed = [], ok = 0;
    (list || []).forEach(function (h) {
      var k = quoteKey(h), touched = false, q = k ? quotes[k] : null;
      if (q && q.price > 0 && !(q.guess && h.price > 0)) {
        ok++;
        h.price = cleanPrice(q.price); h.priceAt = at; h.source = q.src || '';
        touched = true;
      } else if (k) failed.push(h.id);
      var v = valueOf(h, day);
      if (touched || v !== h.value) { h.value = v; changed.push(h); }
    });
    return { changed: changed, failed: failed, ok: ok };
  }

  // ---- 넣기·고치기 -----------------------------------------------------------------
  function newId(now) { return MT.Ledger && MT.Ledger.newId ? MT.Ledger.newId('H', now) : 'H' + Date.now() + Math.random().toString(36).slice(2, 6); }
  function keyOf(h) { return [str(h.group).trim(), h.type, h.type === '현금' ? '' : (h.code || str(h.name).trim())].join('|').toUpperCase(); }
  function given(v) { return v !== undefined && v !== null && str(v).trim() !== ''; }

  /**
   * 화면에서 고친 값 넣기(없으면 새로 만들기). input 에 있는 칸만 바꿔요.
   * 펀드·부동산·그 밖의 자산·차량은 value(지금 가치)를 직접 넣고, 주식 등은 price(현재가)를 직접 넣을 수 있어요.
   * 돌려줌: { item, created } 또는 { error }
   */
  function edit(list, input, opts) {
    opts = opts || {};
    var now = opts.now || new Date(), at = T.now(now), i, h = null;
    input = input || {};
    if (input.id) for (i = 0; i < list.length; i++) if (list[i].id === input.id) { h = list[i]; break; }
    var base = {};
    if (h) for (var k in h) if (Object.prototype.hasOwnProperty.call(h, k) && k.charAt(0) !== '_') base[k] = h[k];
    ['group', 'type', 'name', 'code', 'qty', 'unit', 'cost', 'bought', 'include', 'memo'].forEach(function (f) { if (input[f] !== undefined) base[f] = input[f]; });
    // 종류나 코드를 바꾸면 예전 시세는 버려요(다른 종목의 값이니까)
    if (h && ((input.type !== undefined && normType(input.type) !== h.type) || (input.code !== undefined && normCode(normType(base.type) || h.type, input.code) !== h.code))) { base.price = null; base.priceAt = ''; base.source = ''; }
    var c = clean(base);
    var manualVal = input.value !== undefined ? input.value : input.price;
    if (manualVal !== undefined) {
      if (given(manualVal) && num(manualVal) > 0) { c.price = num(manualVal); c.priceAt = at; c.source = '직접'; }
      else if (c.type === '차량' || MANUAL[c.type]) { c.price = null; c.priceAt = ''; c.source = ''; }
    }
    var err = check(c);
    if (err) return { error: err };
    if (h) { for (var f in c) if (Object.prototype.hasOwnProperty.call(c, f) && f !== 'id') h[f] = c[f]; h.value = valueOf(h); return { item: h, created: false }; }
    c.id = newId(now);
    c.value = valueOf(c);
    list.push(c);
    return { item: c, created: true };
  }
  function check(c) {
    if ((c.type === '주식' || c.type === '코인') && !c.code) return c.type === '주식' ? '종목 코드를 넣어 주세요 (예: 005930, 미국은 AAPL).' : '코인 기호를 넣어 주세요 (예: BTC).';
    if (c.type === '외화' && !/^[A-Z]{3}$/.test(c.code)) return '통화를 골라 주세요 (예: USD).';
    if (LIVE[c.type] || c.type === '현금') { if (!(c.qty > 0)) return c.type === '현금' ? '금액을 넣어 주세요.' : '수량을 넣어 주세요.'; }
    if (MANUAL[c.type] && !(c.price > 0) && !(c.cost > 0)) return c.type === '펀드' ? '평가금액을 넣어 주세요.' : '지금 가치를 넣어 주세요.';
    if (c.type === '차량' && !(c.price > 0) && !(c.cost > 0)) return '산 값이나 지금 가치를 넣어 주세요.';
    return '';
  }

  // ---- 한꺼번에 넣기(붙여넣기) ---------------------------------------------------------
  var HEAD = [
    ['group', /^(계좌|그룹|증권사|거래소|어디)$/], ['type', /^(종류|유형|구분)$/], ['code', /^(코드|종목\s*코드|티커|기호|심볼)$/],
    ['name', /^(이름|종목|종목명|상품|상품명)$/], ['qty', /^(수량|보유\s*수량|잔고|개수|주수|금액)$/], ['cost', /^(매입\s*금액|매수\s*금액|원금|산\s*값|투자\s*원금)$/],
    ['value', /^(지금\s*가치|현재\s*가치|평가\s*금액|시세)$/], ['bought', /^(산\s*날|매수일|구입일|산\s*날짜)$/], ['memo', /^(메모|비고)$/]
  ];
  var ORDER = ['group', 'type', 'code', 'name', 'qty', 'cost', 'value', 'bought', 'memo'];
  /**
   * 한 줄에 하나씩: 계좌 | 종류 | 코드 | 이름 | 수량 | 매입금액 (| 지금 가치 | 산 날 | 메모)
   * '|' 나 탭으로 나눠요(엑셀·구글 시트에서 복사하면 탭). 첫 줄이 머리글이면 그 순서를 따라요.
   * 표 모양이 아니고 'MSFT 5 shares' 같은 줄이면(영문 증권 앱 화면에서 뽑은 글) 종목 기호와 수량만 읽어 '미국 주식' 묶음에 넣어요.
   * 돌려줌: { rows: [깨끗한 줄], errors: [{ line, text, reason }] }
   */
  function parsePaste(text) {
    var Cap = MT.Capture;
    if (!/[|\t]/.test(str(text)) && Cap && Cap.shareRows) {
      var sr = Cap.shareRows(str(text), true);
      if (sr.length) {
        return {
          rows: sr.map(function (x) {
            var r0 = clean({ group: Cap.SHARE_GROUP, type: '주식', code: x.code, name: x.code, qty: x.qty });
            r0.given = { cost: false, name: false, value: false, bought: false, memo: false };
            return r0;
          }),
          errors: []
        };
      }
    }
    var lines = str(text).replace(/\r/g, '').split('\n'), rows = [], errors = [], map = ORDER;
    lines.forEach(function (line, n) {
      var raw = line.trim();
      if (!raw || /^(#|\/\/)/.test(raw)) return;
      // 첫 칸(계좌)이 비어 있을 수 있어서 줄 앞의 탭을 지우지 않고 나눠요
      var cells = raw.indexOf('|') >= 0 ? raw.split('|') : line.split('\t');
      cells = cells.map(function (c) { return c.trim(); });
      // '| 연금 | 주식 | …'처럼 줄 앞에 | 를 붙인 표: 맨 앞 빈 칸은 칸이 아니에요
      if (map === ORDER && cells[0] === '' && !normType(cells[1]) && normType(cells[2])) cells.shift();
      if (cells.filter(String).length < 2) { errors.push({ line: n + 1, text: raw, reason: '칸을 | 로 나눠 주세요' }); return; }
      var head = cells.map(function (c) { for (var i = 0; i < HEAD.length; i++) if (HEAD[i][1].test(c)) return HEAD[i][0]; return ''; });
      if (head.filter(String).length >= 3) {
        // 머리글에 없는 칸은 기본 순서대로 뒤에 이어 붙여요(예: 머리글엔 없지만 7번째 칸에 지금 가치)
        map = head.concat(ORDER.filter(function (f) { return head.indexOf(f) < 0; }));
        return;
      }
      var o = {};
      map.forEach(function (f, i) { if (f && cells[i] !== undefined && cells[i] !== '') o[f] = cells[i]; });
      var unitM = /^\s*[\d.,]+\s*(g|그램|돈|kg|냥)\s*$/i.exec(o.qty || '');
      if (unitM) o.unit = unitM[1];
      var r = clean(o);
      if (o.value !== undefined && num(o.value) > 0 && (MANUAL[r.type] || r.type === '차량')) r.price = num(o.value);
      var err = check(r);
      if (err) { errors.push({ line: n + 1, text: raw, reason: err }); return; }
      r.given = { cost: o.cost !== undefined, name: o.name !== undefined, value: o.value !== undefined, bought: o.bought !== undefined, memo: o.memo !== undefined };
      rows.push(r);
    });
    return { rows: rows, errors: errors };
  }
  /** 붙여넣은 줄 하나를 넣거나(새 것) 같은 계좌·종류·코드의 줄을 고쳐요(수량·매입금액 갱신) */
  function upsert(list, row, opts) {
    opts = opts || {};
    var k = keyOf(row), g = row.given || {}, found = null, at = T.now(opts.now || new Date());
    for (var i = 0; i < list.length; i++) if (keyOf(list[i]) === k) { found = list[i]; break; }
    if (found) {
      found.qty = row.qty; found.unit = row.unit;
      if (g.cost) found.cost = row.cost;
      if (g.name && row.name) found.name = row.name;
      if (g.bought) found.bought = row.bought;
      if (g.memo) found.memo = row.memo;
      if (g.value && row.price > 0) { found.price = row.price; found.priceAt = at; found.source = '직접'; }
      found.value = valueOf(found);
      return { item: found, created: false };
    }
    var h = clean(row);
    if (g.value && row.price > 0) { h.price = row.price; h.priceAt = at; h.source = '직접'; }
    h.id = newId(opts.now);
    h.value = valueOf(h);
    list.push(h);
    return { item: h, created: true };
  }
  /** 미리보기: 각 줄이 새로 들어가는지, 있는 줄을 고치는지 */
  function previewPaste(list, text) {
    var p = parsePaste(text), keys = {};
    (list || []).forEach(function (h) { keys[keyOf(h)] = h; });
    p.rows.forEach(function (r) { var old = keys[keyOf(r)]; r.update = !!old; r.oldQty = old ? old.qty : 0; keys[keyOf(r)] = r; });
    return p;
  }

  MT.Assets = {
    TYPES: TYPES, LIVE: LIVE, INVEST: INVEST, MANUAL: MANUAL, GRAMS: GRAMS, CAR_RATE: CAR_RATE, STALE_DAYS: STALE_DAYS, CUR_NAME: CUR_NAME,
    num: num, amount: amount, plainNum: plainNum, clean: clean, normType: normType, normCode: normCode, isKrx: isKrx, units: units,
    valueOf: valueOf, evaluate: evaluate, total: total, summary: summary,
    quoteKey: quoteKey, applyQuotes: applyQuotes, edit: edit, check: check, keyOf: keyOf,
    parsePaste: parsePaste, previewPaste: previewPaste, upsert: upsert
  };
})(MT);

;
/*
 * 실시간 가계부 — 카드값 출금 계산
 * 카드마다 결제일·사용 기간 시작일·카드값이 나가는 통장을 정해 두면, 오늘 기준으로
 *  - 사용 기간이 끝나 금액이 정해진 카드값(확정)과
 *  - 지금 쓰고 있어 늘어나는 카드값(쌓이는 중)을
 * 출금일(주말·공휴일이면 다음 영업일)과 함께 계산해요.
 * 적금·투자·대출 계좌에 '매달 며칠, 얼마, 어느 통장에서'를 정해 두면 그 자동이체도 나갈 돈으로 세요.
 * 통장·페이 잔액 합계, '카드값 내고 남는 돈', 잔액이 모자란 통장도 여기서 셉니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  // 공휴일 — 카드값 출금일을 다음 영업일로 미룰 때만 써요(금액 계산에는 쓰지 않아요)
  // 노동절(5/1)은 은행이 원래 쉬던 날이고 2026년부터 공휴일이에요. 제헌절(7/17)은 2026년부터 다시 쉬어요(숫자는 쉬기 시작한 해)
  var FIXED_HOLI = { '01-01': 1, '03-01': 1, '05-01': 1, '05-05': 1, '06-06': 1, '07-17': 2026, '08-15': 1, '10-03': 1, '10-09': 1, '12-25': 1 };
  // 그 밖의 평일 공휴일(월일 네 자리): 설·추석 연휴, 부처님오신날, 대체공휴일, 선거일(2028년까지).
  // 설·추석은 한국 시각으로 센 음력이에요. 중국 달력과 하루 다른 해가 있어요(설날 2027-02-07, 2028-01-27).
  // 2029년부터는 음력과 대체공휴일 규칙으로 미리 셈해 둔 날이에요. 그때 정해지는 선거일·임시공휴일은 빠져 있어요(그런 날은 하루 이르게 알려 줘요)
  var MORE_HOLI = {
    2026: '0216 0217 0218 0302 0525 0603 0817 0924 0925 1005', 2027: '0208 0209 0503 0513 0719 0816 0914 0915 0916 1004 1011 1227',
    2028: '0126 0127 0128 0412 0502 1002 1004 1005', 2029: '0212 0213 0214 0507 0521 0921 0924', 2030: '0204 0205 0506 0509 0911 0912 0913',
    2031: '0122 0123 0124 0303 0528 0930 1001 1002', 2032: '0210 0211 0212 0503 0517 0719 0816 0920 0921 1004 1011 1227',
    2033: '0131 0201 0202 0502 0506 0718 0907 0908 0909 1010 1226', 2034: '0220 0221 0525 0926 0927 0928', 2035: '0207 0208 0209 0507 0515 0917 0918'
  };
  var CASH_KINDS = { '입출금': 1, '페이': 1, '현금': 1 };
  var GRACE = 3; // 출금일 뒤 3일 안에 낸 카드값은 그 출금일 몫으로 봐요(다음 날 오는 알림·잔액 부족 뒤 재출금)
  // 결제일이 이 날이면 '전월 1일 ~ 전월 말일'을 쓰는 카드사(모르는 카드사는 14일로 짐작해요)
  var FULL_MONTH_PAY = { '현대카드': 12, '하나카드': 13, '롯데카드': 15 };
  var WEEK = ['일', '월', '화', '수', '목', '금', '토'];

  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function ymd(y, m, d) { return y + '-' + pad(m) + '-' + pad(d); }
  function parts(s) { s = String(s); return { y: +s.slice(0, 4), m: +s.slice(5, 7), d: +s.slice(8, 10) }; }
  function lastDay(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
  function addMonths(y, m, k) { var t = y * 12 + (m - 1) + k; return { y: Math.floor(t / 12), m: ((t % 12) + 12) % 12 + 1 }; }
  function addDays(s, n) { var p = parts(s), d = new Date(Date.UTC(p.y, p.m - 1, p.d + n)); return ymd(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()); }
  function dayDiff(a, b) { var x = parts(a), y = parts(b); return Math.round((Date.UTC(y.y, y.m - 1, y.d) - Date.UTC(x.y, x.m - 1, x.d)) / 86400000); }
  function weekday(s) { var p = parts(s); return new Date(Date.UTC(p.y, p.m - 1, p.d)).getUTCDay(); }
  function holiday(s) { var w = weekday(s), y = +s.slice(0, 4), f = FIXED_HOLI[s.slice(5)]; return w === 0 || w === 6 || (!!f && y >= f) || (MORE_HOLI[y] || '').indexOf(s.slice(5, 7) + s.slice(8, 10)) >= 0; }
  function businessDay(s) { for (var i = 0; i < 10 && holiday(s); i++) s = addDays(s, 1); return s; }
  function monthIndex(s) { var p = parts(s); return p.y * 12 + p.m; }
  function day10(d) { return String(d || '').slice(0, 10); }

  /** 카드의 결제일·사용 기간 시작일. 둘 다 있어야 계산해요 */
  function config(acc) {
    if (!acc || acc.kind !== '신용카드') return null;
    var pay = Math.round(Number(acc.payDay) || 0), start = Math.round(Number(acc.cycleStart) || 0);
    if (!(pay >= 1 && pay <= 31) || !(start >= 1 && start <= 30)) return null;
    return { pay: pay, start: start };
  }
  /** 결제일만 고르면 미리 채워 두는 사용 기간 시작일(카드사마다 하루 이틀 달라요 — 고칠 수 있어요) */
  function suggestStart(pay, institution) {
    pay = Math.round(Number(pay) || 0);
    if (!(pay >= 1 && pay <= 31)) return 1;
    var s = pay - (FULL_MONTH_PAY[institution] || 14) + 1;
    if (s < 1) s += 30;
    return s >= 1 && s <= 30 ? s : 1;
  }
  /** '전월 7일 ~ 당월 6일' 같은 사용 기간 말 */
  function cycleText(start) {
    start = Math.round(Number(start) || 0);
    if (start === 1) return '전월 1일 ~ 전월 말일';
    return '전월 ' + start + '일 ~ 당월 ' + (start - 1) + '일';
  }

  /** date 가 든 사용 기간과 그 기간 카드값이 나가는 날(due: 정한 날, pay: 주말·공휴일이면 다음 영업일) */
  function periodOf(cfg, date) {
    var p = parts(date), S = cfg.start, from, to, n;
    if (S === 1) { from = ymd(p.y, p.m, 1); to = ymd(p.y, p.m, lastDay(p.y, p.m)); }
    else {
      // 짧은 달에는 끝나는 날(S-1일)이 그달 말일이에요. 시작은 늘 그 다음 날
      var end = function (y, m) { return ymd(y, m, Math.min(S - 1, lastDay(y, m))); }, mine = end(p.y, p.m);
      if (day10(date) > mine) { n = addMonths(p.y, p.m, 1); from = addDays(mine, 1); to = end(n.y, n.m); }
      else { n = addMonths(p.y, p.m, -1); from = addDays(end(n.y, n.m), 1); to = mine; }
    }
    var e = parts(to), c = { y: e.y, m: e.m }, due = ymd(c.y, c.m, Math.min(cfg.pay, lastDay(c.y, c.m)));
    if (due <= to) { c = addMonths(c.y, c.m, 1); due = ymd(c.y, c.m, Math.min(cfg.pay, lastDay(c.y, c.m))); }
    return { from: from, to: to, due: due, pay: businessDay(due) };
  }
  function prevPeriod(cfg, per) { return periodOf(cfg, addDays(per.from, -1)); }

  /** 할부 개월 수. 이용내역마다 '3개월'·'3'·'할부(3)'·'3회'·'3M'·'1/3'(회차/개월, 거꾸로 적기도 해요)처럼 달라요 */
  function instN(t) {
    var s = String(t.installment || ''), m = /(\d{1,2})\s*개월/.exec(s) || /^\s*(\d{1,2})\s*\/\s*(\d{1,2})\s*$/.exec(s) || /^\s*(?:할부)?\s*\(?\s*(\d{1,2})\s*(?:회|M)?\s*\)?\s*$/i.exec(s);
    var n = m ? Math.max(+m[1], +(m[2] || 0)) : 1;
    return n >= 2 && n <= 60 ? n : 1;
  }
  /**
   * 카드에 걸린 거래(카드값 낸 것과 '제외'한 것은 빼고). extra: 서버가 따로 보내 준 예전 할부 거래.
   * 합계에서만 뺀 거래('제외·합계만' — 돌려받을 돈 등)는 카드사가 그대로 청구하니 넣어요.
   */
  function cardTxs(state, card, extra) {
    var seen = {}, out = [];
    (state.txs || []).concat(extra || []).forEach(function (t) {
      if (!t || t.accountId !== card.id || seen[t.id]) return;
      seen[t.id] = 1;
      if (t.status === '제외' || t.category === '카드대금' || !(Number(t.amount) > 0)) return;
      out.push(t);
    });
    return out;
  }
  /**
   * 할부로 산 것을 통째로 취소한 짝: { 산 거래 ID: 취소 거래, 취소 거래 ID: 산 거래 }.
   * 같은 금액·비슷한 가게이고 산 날 뒤에 취소한 것끼리, 산 날이 가까운 것부터 짝지어요(일부만 취소한 것은 그냥 그 달에서 빼요).
   */
  function undone(txs) {
    var pair = {}, buys = txs.filter(function (t) { return t.dir === 'out' && instN(t) > 1; });
    if (!buys.length) return pair;
    buys.sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : 0; });
    txs.filter(function (t) { return t.dir === 'in'; }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; }).forEach(function (c) {
      var hit = buys.filter(function (t) {
        return !pair[t.id] && t.date <= c.date && Math.round(Number(t.amount)) === Math.round(Number(c.amount)) &&
          (!t.merchant || !c.merchant || MT.Ledger.looseSimilar(t.merchant, c.merchant));
      })[0];
      if (hit) { pair[hit.id] = c; pair[c.id] = hit; }
    });
    return pair;
  }
  /**
   * 한 사용 기간에 청구될 거래와 그 몫(part). 취소는 빼고, 할부는 그 달 낼 몫만(첫 달에 끝전) (no: 몇 번째, n: 몇 개월).
   * 할부를 통째로 취소하면 취소한 달부터는 더 청구되지 않고, 그때까지 청구된 몫만 취소한 달에 돌려받아요.
   */
  function items(cfg, txs, per) {
    // 몇 번째 할부인지는 사용 기간이 끝나는 달로 세요. 시작일이 29·30일이면 2월이 짧아서, 기간이 시작하는 날은 한 달에 두 번 있기도 하고 한 달을 건너뛰기도 해요
    var out = [], pair = undone(txs), at = monthIndex(per.to);
    function startOf(t) { return monthIndex(periodOf(cfg, day10(t.date)).to); }
    txs.forEach(function (t) {
      var d = day10(t.date), isOut = t.dir === 'out', n = isOut ? instN(t) : 1, amt = Math.round(Number(t.amount) || 0), other = pair[t.id];
      if (n === 1) {
        if (d < per.from || d > per.to) return;
        if (!isOut && other) {
          var months = Math.min(instN(other), at - startOf(other)), one = Math.floor(amt / instN(other));
          amt = months > 0 ? amt - one * (instN(other) - months) : 0; // 취소 전까지 청구된 몫
          if (!amt) return;
        }
        out.push({ tx: t, part: isOut ? amt : -amt, no: 1, n: 1 });
        return;
      }
      var k = at - startOf(t);
      if (k < 0 || k >= n || (other && at >= startOf(other))) return;
      var each = Math.floor(amt / n);
      out.push({ tx: t, part: k === 0 ? amt - each * (n - 1) : each, no: k + 1, n: n });
    });
    return out;
  }
  /** 한 사용 기간에 청구될 금액 */
  function charges(cfg, txs, per) {
    var list = items(cfg, txs, per), sum = 0;
    list.forEach(function (x) { sum += x.part; });
    return { amount: Math.round(sum), count: list.length };
  }
  function cardsForBill(accounts, merchant) {
    return MT.Ledger && MT.Ledger.cardsForBill ? MT.Ledger.cardsForBill(accounts, merchant) : [];
  }
  /** 이 카드에 낸 카드값: 통장에서 나간 '카드대금'(가게 이름에 카드사) + 카드사 결제일 알림. extra: 불러온 기간보다 예전 할부 거래 */
  function payments(state, card, extra) {
    var bank = [], side = [];
    (state.txs || []).forEach(function (t) {
      if (t.category !== '카드대금' || t.status === '제외' || !(Number(t.amount) > 0)) return;
      var p = { id: t.id, date: day10(t.date), amount: Math.round(Number(t.amount)), from: '' };
      if (t.accountId === card.id) { if (t.dir === 'in') side.push(p); return; }
      if (t.dir !== 'out' || t.kind === 'card') return;
      var cs = cardsForBill(state.accounts || [], t.merchant);
      if (cs.length === 1 && cs[0].id === card.id) { p.from = t.accountName || ''; bank.push(p); }
      else if (cs.length > 1 && cs.some(function (c) { return c.id === card.id; })) {
        var ids = MT.Ledger.sideOf(t).filter(function (x) { return cs.some(function (c) { return c.id === x.id; }); }); // 어느 카드의 카드값인지 적을 때 정해 뒀으면 그대로
        if (ids.length) cs = cs.filter(function (c) { return ids.some(function (x) { return x.id === c.id; }); });
        if (cs.length === 1) { if (cs[0].id === card.id) { p.from = t.accountName || ''; bank.push(p); } return; }
        var due = cs.map(function (c) { var f = config(c); if (!f) return { c: c, v: 0, on: false }; var per = prevPeriod(f, periodOf(f, p.date)); return { c: c, v: charges(f, cardTxs(state, c, extra), per).amount, on: p.date >= per.due && p.date <= addDays(per.pay, GRACE) }; });
        var hit = due.filter(function (x) { return x.v === p.amount; }), on = due.filter(function (x) { return x.on; }), rest = p.amount, mine = 0;
        if (hit.length === 1) mine = hit[0].c.id === card.id ? p.amount : 0;
        else if (on.length === 1) mine = on[0].c.id === card.id ? p.amount : 0;
        else (on.length ? on : due).forEach(function (x) { var v = Math.min(x.v, rest); rest -= v; if (x.c.id === card.id) mine = v; });
        if (mine > 0) { p.amount = mine; p.from = t.accountName || ''; bank.push(p); }
      }
    });
    // 같은 카드값이 카드사 알림과 통장 알림으로 둘 다 들어왔으면 한 번만 세요(통장 쪽을 남겨요)
    var taken = {}, out = bank.slice();
    side.forEach(function (c) {
      for (var i = 0; i < bank.length; i++) {
        if (!taken[i] && bank[i].amount === c.amount && Math.abs(dayDiff(bank[i].date, c.date)) <= GRACE) { taken[i] = 1; return; }
      }
      out.push(c);
    });
    return out.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  }

  /**
   * 카드 하나의 카드값: 오늘 기준 확정된 것(출금일이 아직 안 지남)과 쌓이는 것.
   * 그 전 출금일 3일 뒤부터 이번 출금일 3일 뒤까지 낸 돈(선결제 포함)은 확정된 카드값에서 빼고,
   * 그 뒤에 낸 돈은 쌓이는 카드값에서 빼요. 출금일이 지났는데 낸 기록이 없으면 3일 동안 'late'로 남겨 둬요.
   */
  function cardBills(state, card, today, extra) {
    var cfg = config(card);
    if (!cfg) return null;
    var cur = periodOf(cfg, today), prev = prevPeriod(cfg, cur), pp = prevPeriod(cfg, prev);
    var txs = cardTxs(state, card, extra), pays = payments(state, card, extra), edge = addDays(prev.pay, GRACE);
    function make(per, closed, from, to) {
      var c = charges(cfg, txs, per), paid = 0, list = [];
      pays.forEach(function (p) { if (p.date > from && p.date <= to) { paid += p.amount; list.push(p); } });
      var use = Math.max(0, Math.min(paid, c.amount));
      return {
        cardId: card.id, card: card.name || card.institution || '카드', from: per.from, to: per.to, due: per.due, pay: per.pay,
        closed: closed, late: false, amount: c.amount, count: c.count, paid: use, left: Math.max(0, c.amount - use), payments: list
      };
    }
    var a = make(prev, true, addDays(pp.pay, GRACE), today < edge ? today : edge);
    var b = make(cur, false, edge, today);
    var list = [];
    if (today <= prev.pay) list.push(a);
    else if (today <= edge && a.left > 0) { a.late = true; list.push(a); }
    list.push(b);
    return { cfg: cfg, bills: list };
  }

  /** 카드값이 나가는 통장: 계좌 ID, 계좌 이름, 기관 이름('하나은행' ↔ 기관 '하나') 순서로 찾고, 없으면 적은 글 그대로 */
  function payAccount(accounts, card) {
    var v = String(card.payFrom || '').trim();
    if (!v) return null;
    var list = (accounts || []).filter(function (a) { return a.kind !== '신용카드' && a.kind !== '체크카드'; });
    var hit = list.filter(function (a) { return a.id === v; });
    if (!hit.length) hit = list.filter(function (a) { return a.name === v; });
    if (!hit.length) hit = list.filter(function (a) { return a.institution === v; });
    var sq = function (x) { return String(x || '').replace(/\s|은행|뱅크/g, ''); };
    if (!hit.length && sq(v)) hit = list.filter(function (a) { return (a.kind === '입출금' || a.kind === '페이') && sq(a.institution) === sq(v); });
    return hit.length === 1 ? { acc: hit[0], name: hit[0].name || hit[0].institution } : { acc: null, name: v };
  }

  // ---- 매달 자동이체(적금·투자에 넣기, 대출 갚기) ------------------------------------
  // 계좌마다 '매달 며칠, 얼마, 어느 통장에서'를 정해 두면 카드값과 함께 나갈 돈으로 세요
  var MOVE_KINDS = { '예적금': 1, '투자': 1, '대출': 1 };
  var MOVE_ADDS = { '예적금': 1, '투자': 1 }; // 넣은 만큼 잔액이 느는 계좌(대출은 이자가 섞여 있어 잔액을 그대로 둬요)

  /** 매달 자동이체 설정: 날짜(1~31 — 그달에 없는 날이면 말일)와 금액. 둘 다 있어야 해요 */
  function moveConfig(acc) {
    if (!acc || !MOVE_KINDS[acc.kind]) return null;
    var day = Math.round(Number(acc.payDay) || 0), amount = Math.round(Number(acc.monthly) || 0);
    if (!(day >= 1 && day <= 31) || !(amount > 0)) return null;
    return { day: day, amount: amount, kind: acc.kind };
  }
  function moveOn(cfg, y, m) { return ymd(y, m, Math.min(cfg.day, lastDay(y, m))); }
  /** date 와 같거나 뒤인 첫 자동이체 날 */
  function nextMove(cfg, date) {
    var s = day10(date), p = parts(s), d = moveOn(cfg, p.y, p.m);
    if (d < s) { var n = addMonths(p.y, p.m, 1); d = moveOn(cfg, n.y, n.m); }
    return d;
  }
  function prevMove(cfg, d) { var p = parts(d), n = addMonths(p.y, p.m, -1); return moveOn(cfg, n.y, n.m); }
  /** 그 날짜(d) 몫의 자동이체를 기다리는 마지막 날: 쉬는 날이면 은행은 다음 영업일에 빼 가요. 그날에서 3일 더 */
  function moveEnd(d) { return addDays(businessDay(d), GRACE); }
  /** 적금·투자는 금액이 똑같아야, 대출은 이자가 달라지니 10% 안쪽이면 같은 것으로 봐요 */
  function moveAmountOk(cfg, amount) {
    amount = Math.round(Number(amount) || 0);
    return amount === cfg.amount || (cfg.kind === '대출' && Math.abs(amount - cfg.amount) <= cfg.amount * 0.1);
  }
  function moveSource(accounts, acc) {
    var pf = payAccount(accounts, acc);
    return { pf: pf, src: pf && pf.acc && pf.acc.id !== acc.id ? pf.acc : null };
  }
  /** 자동이체로 나간 기록: 나가는 통장의 출금이나 그 계좌로 들어온 돈 가운데 금액이 맞는 것 */
  function moveEvidence(state, acc, cfg, src) {
    var out = [];
    (state.txs || []).forEach(function (t) {
      if (!t || t.status === '제외' || t.kind === 'card' || !moveAmountOk(cfg, t.amount)) return;
      if ((src && t.accountId === src.id && t.dir === 'out') || (t.accountId === acc.id && t.dir === 'in')) {
        out.push({ id: t.id, date: day10(t.date), amount: Math.round(Number(t.amount)) });
      }
    });
    return out.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  }
  /**
   * 홈에 띄울 자동이체: 다음 날짜 하나, 그리고 지난 날짜(쉬는 날이면 밀린 영업일)가 3일 안이면 그것도.
   * 지난 날짜의 것이 나간 기록이 있으면 '냈어요'와 다음 달 것을 함께, 없으면 그것만 보여 줘요 — 다음 달 것까지 더하면 두 달 치를 나갈 돈으로 세게 돼요.
   * 날짜 3일 전부터 (밀린) 날짜 3일 뒤까지 나간 기록이 있으면 그 달 몫을 낸 것으로 봐요.
   */
  function moves(state, today) {
    var accounts = state.accounts || [], list = [], usedBy = {}, taken = {};
    accounts.forEach(function (a) {
      var cfg = moveConfig(a);
      if (!cfg) return;
      var ms = moveSource(accounts, a), ev = moveEvidence(state, a, cfg, ms.src);
      function make(d) {
        var end = moveEnd(d), to = end < today ? end : today, from = addDays(d, -GRACE), on = businessDay(d);
        var hit = ev.filter(function (e) { return e.date >= from && e.date <= to && !taken[e.id + '|' + a.id] && !usedBy[e.id]; })[0] || null;
        if (hit) usedBy[hit.id] = a.id;
        if (!hit && today > d) d = on; // 정한 날이 쉬는 날이라 아직 안 나간 것: 밀린 영업일로 보여 줘요
        return {
          accId: a.id, name: a.name || a.institution || a.kind, kind: a.kind, day: cfg.day, amount: cfg.amount, date: d,
          paid: hit ? hit.amount : 0, paidDate: hit ? hit.date : '', late: !hit && today > on, left: hit ? 0 : cfg.amount,
          fromId: ms.src ? ms.src.id : '', fromName: ms.pf ? ms.pf.name : '', days: dayDiff(today, d)
        };
      }
      var d = nextMove(cfg, today), p = prevMove(cfg, d), was = today <= moveEnd(p) ? make(p) : null;
      if (was) list.push(was);
      if (!was || was.paid) list.push(make(d));
    });
    return list.sort(function (x, y) { return x.date < y.date ? -1 : x.date > y.date ? 1 : 0; });
  }
  /**
   * 통장에서 나간 돈(tx)이 정해 둔 적금·투자 자동이체인지 봐요: 나가는 통장·금액이 맞고 그 날짜(쉬는 날이면 밀린 영업일까지) 앞뒤 3일 안이면
   * 그 계좌를 돌려줘요(맞는 계좌가 하나뿐일 때). 같은 날짜 몫으로 이미 나간 기록이 있으면 처음 것만 자동이체로 봐요.
   */
  function moveTarget(state, src, tx) {
    if (!src || !tx || tx.dir !== 'out' || tx.kind === 'card') return null;
    var d = day10(tx.date), accounts = state.accounts || [];
    var hits = accounts.filter(function (a) {
      var cfg = moveConfig(a);
      if (!cfg || !MOVE_ADDS[a.kind] || a.id === src.id || !moveAmountOk(cfg, tx.amount)) return false;
      var ms = moveSource(accounts, a);
      if (!ms.src || ms.src.id !== src.id) return false;
      var occ = nextMove(cfg, addDays(d, -GRACE));
      if (occ > addDays(d, GRACE)) { occ = prevMove(cfg, occ); if (d > moveEnd(occ)) return false; } // 긴 연휴 뒤에 나간 것
      var from = addDays(occ, -GRACE), to = moveEnd(occ);
      a._n = (state.txs || []).filter(function (t) {
        return t !== tx && t.id !== tx.id && t.accountId === src.id && t.dir === 'out' && t.status !== '제외' && t.kind !== 'card' &&
          moveAmountOk(cfg, t.amount) && day10(t.date) >= from && day10(t.date) <= to;
      }).length;
      return true;
    });
    var used = hits.length ? hits[0]._n : 0; hits.forEach(function (a) { delete a._n; });
    if (used >= hits.length) return null;
    var named = hits.filter(function (a) { return a.institution && String(tx.merchant || '').indexOf(String(a.institution).replace(/은행$/, '')) >= 0; });
    return hits.length === 1 ? hits[0] : named.length === 1 ? named[0] : hits[used];
  }

  /**
   * 홈의 '통장과 카드값' 한 장: 통장·페이 합계, 나갈 카드값(출금일 순)과 매달 자동이체, 남는 돈, 모자란 통장.
   * opts.extraTxs: 불러온 기간보다 예전 할부 거래(서버가 보내 줘요)
   */
  function plan(state, today, opts) {
    opts = opts || {};
    var accounts = state.accounts || [];
    var cashList = accounts.filter(function (a) { return CASH_KINDS[a.kind] && a.include !== false; }).map(function (a) {
      // 잔액을 한 번도 알려 준 적 없는 통장(unknown)은 합계에 넣지 않고 맨 아래에 둬요
      var un = MT.Ledger.unknownBal(a);
      return { id: a.id, name: a.name || a.institution || a.kind, kind: a.kind, balance: un ? 0 : Math.round(Number(a.balance) || 0), at: a.balanceAt || '', unknown: un };
    }).sort(function (x, y) { return x.unknown !== y.unknown ? (x.unknown ? 1 : -1) : y.balance - x.balance; });
    var cash = cashList.reduce(function (s, a) { return s + a.balance; }, 0);
    var savings = accounts.filter(function (a) { return a.kind === '예적금' && a.include !== false; }).reduce(function (s, a) { return s + Math.round(Number(a.balance) || 0); }, 0);
    var bills = [], unset = [];
    accounts.forEach(function (a) {
      if (a.kind !== '신용카드') return;
      var r = cardBills(state, a, today, opts.extraTxs);
      if (!r) { unset.push({ id: a.id, name: a.name || a.institution || '카드' }); return; }
      var pf = payAccount(accounts, a);
      r.bills.forEach(function (b) {
        b.fromId = pf && pf.acc ? pf.acc.id : '';
        b.fromName = pf ? pf.name : '';
        b.days = dayDiff(today, b.pay);
        bills.push(b);
      });
    });
    bills.sort(function (x, y) { return x.pay < y.pay ? -1 : x.pay > y.pay ? 1 : (x.closed === y.closed ? 0 : x.closed ? -1 : 1); });
    var mv = moves(state, today);
    var closedLeft = 0, openLeft = 0, fixedLeft = 0, need = {};
    // 통장마다 언제까지 얼마가 있어야 하는지(확정된 카드값과 자동이체만 — 쌓이는 카드값은 아직 몰라요)
    function owe(id, name, amount, by, label) {
      if (!id || !(amount > 0)) return;
      var n = need[id] || (need[id] = { id: id, name: name, need: 0, by: by, cards: [], steps: [] });
      n.need += amount;
      if (by < n.by) n.by = by;
      n.cards.push(label);
      var s = n.steps.filter(function (x) { return x.by === by; })[0];
      if (s) s.amount += amount; else n.steps.push({ by: by, amount: amount });
    }
    bills.forEach(function (b) {
      if (!b.closed) { openLeft += b.left; return; }
      closedLeft += b.left;
      owe(b.fromId, b.fromName, b.left, b.pay, b.card);
    });
    mv.forEach(function (m) { fixedLeft += m.left; owe(m.fromId, m.fromName, m.left, m.date, m.name); });
    var short = Object.keys(need).map(function (k) {
      var n = need[k], acc = accounts.filter(function (a) { return a.id === k; })[0];
      n.have = acc ? Math.round(Number(acc.balance) || 0) : 0;
      n.short = MT.Ledger.unknownBal(acc) ? 0 : n.need - n.have; // 잔액을 모르면 모자라는지도 몰라요
      n.steps.sort(function (a, b) { return a.by < b.by ? -1 : a.by > b.by ? 1 : 0; });
      return n;
    }).filter(function (n) { return n.short > 0; }).sort(function (a, b) { return a.by < b.by ? -1 : 1; });
    return {
      today: today, cash: { total: cash, list: cashList, savings: savings }, bills: bills, moves: mv, unset: unset,
      closedLeft: closedLeft, openLeft: openLeft, fixedLeft: fixedLeft,
      afterClosed: cash - closedLeft - fixedLeft, afterAll: cash - closedLeft - fixedLeft - openLeft, short: short
    };
  }

  /** 카드사 결제일 알림에 카드 이름이 없을 때: 그날(이나 하루 전)이 출금일인 카드가 하나뿐이면 그 카드예요 */
  function cardForPayDate(state, date) {
    var d = day10(date), hit = [];
    (state.accounts || []).forEach(function (a) {
      var cfg = config(a);
      if (!cfg) return;
      var cur = periodOf(cfg, d), prev = prevPeriod(cfg, cur), pp = prevPeriod(cfg, prev);
      if ([cur, prev, pp].some(function (p) { return p.due <= d && d <= addDays(p.pay, 1); })) hit.push(a);
    });
    return hit.length === 1 ? hit[0] : null;
  }

  /** 카드값 맞춰보기(결제일을 정한 카드): 마지막으로 낸 카드값과 그 사용 기간에 기록된 금액. extra: 불러온 기간보다 예전 할부 거래 */
  function checkLast(state, card, extra) {
    var cfg = config(card);
    if (!cfg) return null;
    var pays = payments(state, card, extra);
    if (!pays.length) return null;
    var last = pays[pays.length - 1], per = prevPeriod(cfg, periodOf(cfg, last.date)), before = prevPeriod(cfg, per);
    var txs = cardTxs(state, card, extra), billPays, billAmount, c;
    function look() {
      billPays = pays.filter(function (p) { return p.date > addDays(before.pay, GRACE) && p.date <= addDays(per.pay, GRACE); });
      billAmount = billPays.reduce(function (s, p) { return s + p.amount; }, 0);
      c = charges(cfg, txs, per);
    }
    look();
    if (last.date < per.due && last.date > addDays(before.pay, GRACE) && (last.date < addDays(per.due, -GRACE) || billAmount < c.amount)) {
      per = before; before = prevPeriod(cfg, per); look(); // 결제일 전에 먼저 낸 돈뿐이면 아직 맞춰 볼 수 없어서, 그 앞의 카드값으로 맞춰 봐요
      if (!billPays.length) return null;
      last = billPays[billPays.length - 1];
    }
    return {
      billDate: last.date, billAmount: billAmount, recorded: c.amount, gap: billAmount - c.amount,
      from: per.from, to: addDays(per.to, 1), toIncl: per.to, label: shortDate(per.from) + '~' + shortDate(per.to) + ' 사용분'
    };
  }
  function shortDate(s) { var p = parts(s); return p.m + '/' + p.d; }
  /** '12/21(월)' */
  function dayLabel(s) { return shortDate(s) + '(' + WEEK[weekday(s)] + ')'; }

  MT.Bills = {
    config: config, suggestStart: suggestStart, cycleText: cycleText, periodOf: periodOf, prevPeriod: prevPeriod,
    businessDay: businessDay, holiday: holiday, items: items, charges: charges, cardTxs: cardTxs, payments: payments, cardBills: cardBills,
    payAccount: payAccount, plan: plan, cardForPayDate: cardForPayDate, checkLast: checkLast, dayLabel: dayLabel,
    addDays: addDays, dayDiff: dayDiff, instN: instN, undone: undone, shortDate: shortDate,
    MOVE_KINDS: MOVE_KINDS, MOVE_ADDS: MOVE_ADDS, moveConfig: moveConfig, nextMove: nextMove, prevMove: prevMove, moves: moves, moveTarget: moveTarget
  };
})(MT);

;
/*
 * 실시간 가계부 — 종목 이름 목록
 * 캡처에서 읽은 글 속의 종목 이름을 알아보고(어느 증권사 화면이든), 이름 몇 글자로 종목을 찾을 때 씁니다.
 * 목록(src/data/names.json: 국내 주식·ETF·ETN, 미국 주식·ETF, 코인)은 tools/make-names.mjs 가 만들어요.
 * 여기는 그 목록을 찾기 좋게 엮는 곳이에요. 목록에 든 값(기준가)은 '읽은 숫자가 터무니없지 않은지' 어림으로 견줄 때만 써요.
 * 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  function str(v) { return v == null ? '' : String(v); }
  var WORD = /[0-9A-Za-z가-힣]/;
  /** 견주기용 열쇠: 대문자로, 글자·숫자·한글만 남겨요('TIGER 미국S&P500' → 'TIGER미국SP500') */
  function key(s) { return str(s).toUpperCase().replace(/[^0-9A-Z가-힣]/g, ''); }
  var CHO = 'ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ';
  /** 한글을 첫소리만으로('삼성전자' → 'ㅅㅅㅈㅈ'). 영문·숫자는 그대로 */
  function choOf(s) {
    var k = key(s), out = '', i, c;
    for (i = 0; i < k.length; i++) { c = k.charCodeAt(i); out += c >= 0xAC00 && c <= 0xD7A3 ? CHO.charAt(Math.floor((c - 0xAC00) / 588)) : k.charAt(i); }
    return out;
  }
  var LOOK = { '0O': 1, '0Q': 1, '0D': 1, '1I': 1, '1L': 1, 'IL': 1, '5S': 1, '8B': 1, '2Z': 1, '6G': 1, 'CG': 1, 'EF': 1, 'UV': 1 };
  /** 글자 하나가 얼마나 다른지: 같으면 0, 글자 읽기가 헷갈리기 쉬운 꼴이면(성·섬, 스·시, 차·자 — 첫소리·가운뎃소리·끝소리 가운데 하나만 다름, 0·O) 0.5, 아니면 1 */
  function chDiff(a, b) {
    if (a === b) return 0;
    var x = a.charCodeAt(0) - 0xAC00, y = b.charCodeAt(0) - 0xAC00;
    if (x >= 0 && x < 11172 && y >= 0 && y < 11172) return (Math.floor(x / 588) === Math.floor(y / 588)) + (Math.floor(x % 588 / 28) === Math.floor(y % 588 / 28)) + (x % 28 === y % 28) >= 2 ? 0.5 : 1;
    return LOOK[a + b] || LOOK[b + a] ? 0.5 : 1;
  }
  /** 두 이름이 몇 글자나 다른지(빠지거나 끼어든 글자는 1). max 를 넘으면 그만둬요 */
  function dist(a, b, max) {
    var m = a.length, n = b.length, prev = [], cur, i, j, low;
    if (Math.abs(m - n) > max) return max + 1;
    for (j = 0; j <= n; j++) prev[j] = j;
    for (i = 1; i <= m; i++) {
      cur = [i]; low = i;
      for (j = 1; j <= n; j++) { cur[j] = Math.min(prev[j - 1] + chDiff(a.charAt(i - 1), b.charAt(j - 1)), prev[j] + 1, cur[j - 1] + 1); if (cur[j] < low) low = cur[j]; }
      if (low > max) return max + 1;
      prev = cur;
    }
    return prev[n];
  }
  var KINDS = {
    ks: { type: '주식', market: 'KR', tag: '국내' }, ke: { type: '주식', market: 'KR', tag: '국내 ETF' }, kn: { type: '주식', market: 'KR', tag: '국내 ETN' },
    us: { type: '주식', market: 'US', tag: '미국' }, ue: { type: '주식', market: 'US', tag: '미국 ETF' }, co: { type: '코인', market: 'COIN', tag: '코인' }
  };
  var ORDER = ['ks', 'ke', 'kn', 'us', 'ue', 'co'];
  // 종목 이름이기도 하지만 증권 앱 화면에 흔히 나오는 낱말: 이름으로 치지 않아요(종목 코드·기호로는 찾을 수 있어요)
  // 목록의 이름과 다르게 부르는 흔한 이름 → 종목(시장:코드). 찾기와 캡처 읽기에 같이 써요
  var ALIAS = { 네이버: 'KR:035420', 현대자동차: 'KR:005380', 기아차: 'KR:000270', 기아자동차: 'KR:000270', 구글: 'US:GOOGL', 페이스북: 'US:META', 아마존: 'US:AMZN', 버크셔해서웨이: 'US:BRK.B' };
  var COMMON = { 현금: 1, 신용: 1, 보통: 1, 일반: 1, 전체: 1, 국내: 1, 해외: 1, 미국: 1, 주식: 1, 채권: 1, 펀드: 1, 자산: 1, 투자: 1, 수익: 1, 매수: 1, 매도: 1, 주문: 1, 잔고: 1, 평가: 1, 관심: 1, 배당: 1, 원화: 1, 달러: 1 };

  /** data: names.json 을 읽은 것 → 찾기 도구. 돌려줌: { at, fx, size, list, code(), lookup(), prefix(), find(), search(), fuzzy(), near(), tiny() } */
  function make(data) {
    data = data || {};
    var list = [], byCode = Object.create(null), byKey = Object.create(null), tiny = Object.create(null), maxLen = 0, first = null;
    function put(k, e) {
      if (k.length < 2 || /^\d+$/.test(k) || COMMON[k]) return;
      var a = byKey[k];
      if (!a) { byKey[k] = [e]; if (k.length > maxLen) maxLen = k.length; } else if (a.indexOf(e) < 0) a.push(e);
    }
    ORDER.forEach(function (kind) {
      var K = KINDS[kind], pos = 0;
      str(data[kind]).split('\n').forEach(function (line) {
        var f = line.split('\t'), code = str(f[0]).trim();
        if (!code) return;
        var ko = str(f[1]).trim(), en = K.market === 'KR' ? '' : str(f[2]).trim(), price = K.market === 'KR' ? f[2] : f[3];
        var e = { kind: kind, type: K.type, market: K.market, tag: K.tag, code: code, name: ko || en || code, en: ko ? en : '', price: Number(price) || 0, pos: pos++ };
        // 코인 값은 몇 달 새 몇 배씩 바뀌어요. 시세와 견주는 기준가(price)로는 쓰지 않고, 수량과 단가 가운데 어느 쪽이 수량인지 가리는 어림값(about)으로만 써요
        if (K.market === 'COIN') { e.about = e.price; e.price = 0; if (e.name.length === 1) tiny[e.name] = e; }
        e.k1 = key(e.name); e.k2 = key(e.en);
        list.push(e);
        if (!byCode[K.market + ':' + code]) byCode[K.market + ':' + code] = e;
        put(e.k1, e);
        if (e.k2 && e.k2 !== e.k1) put(e.k2, e);
        // 코인의 '엑스알피(리플)' 같은 이름은 괄호 안팎을 따로도 찾을 수 있게
        var par = K.market === 'COIN' ? /^([^()]+)\(([^()]+)\)$/.exec(e.name) : null;
        if (par) { put(key(par[1]), e); put(key(par[2]), e); e.k3 = key(par[2]); }
      });
    });
    Object.keys(ALIAS).forEach(function (a) { var e = byCode[ALIAS[a]]; if (e) { put(key(a), e); e.k3 = e.k3 || key(a); } });
    var keys = Object.keys(byKey).sort();
    function inMode(e, mode) { return mode === 'coin' ? e.market === 'COIN' : mode === 'stock' ? e.market !== 'COIN' : true; }
    function pickMode(a, mode) { return (a || []).filter(function (e) { return inMode(e, mode); }); }

    /** 종목 코드·기호로 찾기: code('005930') · code('AAPL') · code('BTC', 'coin'). 국내 → 미국 → 코인 순서로 봐요 */
    function code(c, mode) {
      c = str(c).trim().toUpperCase();
      if (!c) return null;
      var order = mode === 'coin' ? ['COIN'] : mode === 'stock' ? ['KR', 'US'] : ['KR', 'US', 'COIN'], i;
      for (i = 0; i < order.length; i++) if (byCode[order[i] + ':' + c]) return byCode[order[i] + ':' + c];
      return null;
    }
    /** 이름이 똑같은(띄어쓰기·기호는 무시) 종목들 */
    function lookup(name, mode) { return pickMode(byKey[key(name)], mode); }
    /** 이름이 이 글자들로 시작하는 종목들(잘린 이름 맞추기). 너무 많으면(max 초과) 빈 목록 */
    function prefix(pfx, mode, max) {
      var p = key(pfx), out = [], lo = 0, hi = keys.length, mid;
      if (p.length < 2) return out;
      while (lo < hi) { mid = (lo + hi) >> 1; if (keys[mid] < p) lo = mid + 1; else hi = mid; }
      for (; lo < keys.length && keys[lo].indexOf(p) === 0; lo++) {
        pickMode(byKey[keys[lo]], mode).forEach(function (e) { if (out.indexOf(e) < 0) out.push(e); });
        if (out.length > (max || 6)) return [];
      }
      return out;
    }
    /**
     * 한 줄에서 종목 이름을 찾아요(낱말의 첫 글자에서 시작해 낱말 끝에서 끝나는 가장 긴 이름).
     * opts: { mode: 'stock'|'coin' }  돌려줌: null 또는 { list: [종목…](이름이 같은 종목이 여럿이면 여러 개), from, to(원래 줄에서의 자리) }
     */
    function find(line, opts) {
      opts = opts || {};
      var raw = str(line), n = '', at = [], i, s, L;
      for (i = 0; i < raw.length; i++) { var c = raw.charAt(i); if (WORD.test(c)) { n += c.toUpperCase(); at.push(i); } }
      for (s = 0; s + 2 <= n.length; s++) {
        if (at[s] > 0 && WORD.test(raw.charAt(at[s] - 1))) continue; // 낱말의 첫 글자에서만 시작해요
        for (L = Math.min(maxLen, n.length - s); L >= 2; L--) {
          var k = n.substr(s, L), hit = byKey[k];
          if (!hit) continue;
          var end = at[s + L - 1];
          if (end + 1 < raw.length && WORD.test(raw.charAt(end + 1))) continue; // 낱말 한가운데서 끝나면 그 이름이 아니에요('카카오페이증권'의 '카카오페이')
          var es = pickMode(hit, opts.mode);
          if (!es.length) continue;
          var text = raw.slice(at[s], end + 1);
          // 영문 두세 글자 이름은 국내 종목(SK · LG · KT)이 대문자로 적혀 있을 때만. 미국 종목의 짧은 영문 이름('NN')은 글자 읽기의 찌꺼기와 구별이 안 돼요(기호로는 찾아요)
          if (L <= 3 && /^[A-Z0-9]+$/.test(k)) {
            es = es.filter(function (e) { return e.market === 'KR'; });
            if (!es.length || text !== text.toUpperCase()) continue;
          }
          return { list: es, from: at[s], to: end + 1 };
        }
      }
      return null;
    }
    /**
     * 이름·코드 몇 글자로 종목 찾기(직접 넣을 때). 첫소리만 쳐도 돼요('ㅅㅅㅈㅈ').
     * opts: { mode: 'stock'|'coin', max: 8 }  돌려줌: [종목…] 잘 맞는 순서 → 큰 종목 순서
     */
    function search(q, opts) {
      opts = opts || {};
      var raw = str(q).trim(), k = key(raw), up = raw.toUpperCase().replace(/\s+/g, ''), max = opts.max || 8;
      // 여러 낱말('tiger 나스닥')은 낱말이 모두 들어 있는 이름을 찾아요
      var words = raw.split(/\s+/).map(key).filter(String);
      function all(x) { for (var w = 0; w < words.length; w++) if (x.indexOf(words[w]) < 0) return false; return true; }
      var jamo = /[ㄱ-ㅎ]/.test(raw) && !/[가-힣]/.test(raw) ? raw.toUpperCase().replace(/[^0-9A-Zㄱ-ㅎ]/g, '') : '';
      if (!k && jamo.length < 2) return [];
      if (jamo && !first) { first = true; list.forEach(function (e) { e.ch = /[가-힣]/.test(e.name) ? choOf(e.name) : ''; }); }
      var hits = [];
      list.forEach(function (e) {
        if (!inMode(e, opts.mode)) return;
        var s = 0;
        if (jamo) { if (jamo.length >= 2 && e.ch) s = e.ch.indexOf(jamo) === 0 ? 45 : e.ch.indexOf(jamo) > 0 ? 30 : 0; }
        else if (e.code === up) s = 100;
        else if (e.k1 === k) s = 95;
        else if (e.k2 && e.k2 === k) s = 90;
        else if (up.length >= 2 && e.code.indexOf(up) === 0) s = 80;
        else if (e.k1.indexOf(k) === 0) s = 75;
        else if (e.k2 && e.k2.indexOf(k) === 0) s = 65;
        else if (e.k3 && e.k3.indexOf(k) === 0) s = 70;
        else if (k.length >= 2 && e.k1.indexOf(k) > 0) s = 50;
        else if (k.length >= 3 && e.k2 && e.k2.indexOf(k) > 0) s = 40;
        else if (words.length > 1 && (all(e.k1) || (e.k2 && all(e.k2)))) s = e.k1.indexOf(words[0]) === 0 ? 48 : 35;
        if (s) hits.push({ e: e, s: s });
      });
      hits.sort(function (a, b) { return b.s - a.s || a.e.pos - b.e.pos || ORDER.indexOf(a.e.kind) - ORDER.indexOf(b.e.kind); });
      return hits.slice(0, max).map(function (h) { return h.e; });
    }
    /** 이름이 조금 다르게 적혔을 때(증권사마다 표기가 달라요): 비슷한 종목들 [{ e, s: 0~1 }] 비슷한 순서 */
    var byFirst = null, bySecond = null;
    /** 첫 글자나 둘째 글자가 같은 종목들(첫 글자가 틀리게 읽혀도 찾게) */
    function alike(k) {
      if (!byFirst) {
        byFirst = Object.create(null); bySecond = Object.create(null);
        list.forEach(function (e) { [e.k1, e.k2].forEach(function (x) { if (x) { var c = x.charAt(0), d = x.charAt(1); (byFirst[c] = byFirst[c] || []).push(e); if (d) (bySecond[d] = bySecond[d] || []).push(e); } }); });
      }
      return (byFirst[k.charAt(0)] || []).concat(bySecond[k.charAt(1)] || []);
    }
    /**
     * 글자 한두 개가 틀리게 읽힌 이름('삼섬전자')이 어느 종목인지. 돌려줌: null 또는 { d: 다른 글자 수, list: 가장 가까운 종목들 }
     * 짧은 이름은 한 글자만 달라도 다른 종목이 많아서, 이름이 길수록 많이 봐줘요
     */
    function near(name, opts) {
      opts = opts || {};
      var k = key(name), max = k.length < 3 ? 0 : k.length === 3 ? 0.5 : k.length < 7 ? 1 : k.length < 10 ? 1.5 : 2, best = max + 1, out = [], seen = [];
      if (!max) return null;
      alike(k).forEach(function (e) {
        if (!inMode(e, opts.mode) || seen.indexOf(e) >= 0) return;
        if (Math.abs(e.k1.length - k.length) > max && !(e.k2 && Math.abs(e.k2.length - k.length) <= max)) return;
        seen.push(e);
        var d = Math.min(dist(k, e.k1, max), e.k2 ? dist(k, e.k2, max) : max + 1);
        if (d > max || d > best) return;
        if (d < best) { best = d; out = []; }
        out.push(e);
      });
      out.sort(function (a, b) { return a.pos - b.pos; });
      return out.length ? { d: best, list: out } : null;
    }
    function fuzzy(name, opts) {
      opts = opts || {};
      var sim = MT.Capture && MT.Capture.similar, k = key(name), out = [];
      if (!sim || k.length < 2) return out;
      var seen = [];
      alike(k).forEach(function (e) {
        if (!inMode(e, opts.mode) || seen.indexOf(e) >= 0) return;
        seen.push(e);
        var s = Math.max(sim(k, e.k1), e.k2 ? sim(k, e.k2) : 0);
        if (s >= (opts.min || 0.6)) out.push({ e: e, s: s });
      });
      out.sort(function (a, b) { return b.s - a.s || a.e.pos - b.e.pos; });
      return out.slice(0, opts.max || 5);
    }
    return { at: str(data.at), fx: Number(data.fx) || 0, size: list.length, list: list, code: code, lookup: lookup, prefix: prefix, find: find, search: search, fuzzy: fuzzy, near: near, tiny: function (k) { return tiny[k] || null; } }; // tiny: 이름이 한 글자인 코인('리' · '썬')
  }

  MT.Names = { make: make, key: key, KINDS: KINDS };
})(MT);

;
/*
 * 실시간 가계부 — 자산 캡처 읽기
 * 증권사·거래소 앱의 잔고 화면을 캡처해 구글 드라이브가 읽어 준 글에서 보유 종목(이름·수량·매입금액)과 예수금을 꺼냅니다.
 * 읽을 수 있는 화면: 키움증권 국내잔고(2줄 표), 키움증권 금현물 잔고상세, 업비트 투자내역 보유자산,
 * 영문 증권 앱의 보유 종목 목록(종목 기호와 'N shares' 가 보이는 화면 — 수량만, 매입금액은 그 화면에 없어요).
 * 글자 읽기는 칸을 한 줄씩 내보내고 줄 순서가 조금씩 달라져요. 그래서 자리만 믿지 않고 숫자의 뜻
 * (수량 × 단가 = 금액, 손익 ÷ 매입금액 = 수익률)으로 검산해서, 맞아떨어진 것만 '확인됨(sure)'으로 표시합니다.
 * 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  var PART = (MT.Importer && MT.Importer.PART_LINE) || '--- 다음 캡처 ---';

  function str(v) { return v == null ? '' : String(v); }
  function toNum(s) { var n = Number(str(s).replace(/[^\d.\-]/g, '')); return isFinite(n) ? n : 0; }
  /** 글자 읽기 결과 한 장을 줄 목록으로: 빼기 기호·말줄임표를 한 가지로, 빈 줄은 버려요 */
  function linesOf(text) {
    return str(text).replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n').replace(/[−–—﹣－]/g, '-').replace(/…/g, '...').replace(/[，]/g, ',')
      .split('\n').map(function (l) { return l.replace(/\s+/g, ' ').replace(/(\d) %/g, '$1%').trim(); }).filter(function (l) { return l && !/^_{3,}$/.test(l); });
  }
  /** 이름 견주기용: 띄어쓰기·기호·말줄임표를 빼고 대문자로 */
  function norm(name) { return str(name).toUpperCase().replace(/\.{2,}/g, '').replace(/[\s\-_·.,()\[\]{}'"`~|]/g, ''); }
  /** 두 이름이 얼마나 같은지(0~1): 순서대로 겹치는 글자 수 ÷ 짧은 쪽 길이. 잘린 이름('ACE 미국빅테크TOP7 Pl...')도 맞춰요 */
  function similar(a, b) {
    a = norm(a); b = norm(b);
    if (!a || !b) return 0;
    if (a === b) return 1;
    var m = a.length, n = b.length, prev = [], cur, i, j;
    for (j = 0; j <= n; j++) prev[j] = 0;
    for (i = 1; i <= m; i++) {
      cur = [0];
      for (j = 1; j <= n; j++) cur[j] = a.charAt(i - 1) === b.charAt(j - 1) ? prev[j - 1] + 1 : Math.max(prev[j], cur[j - 1]);
      prev = cur;
    }
    var short = Math.min(m, n);
    // 아주 짧은 이름은 통째로 들어 있어야 같은 것으로 봐요('SK' 가 'SK하이닉스'와 같아지지 않게 길이도 봄)
    return (prev[n] / short) * (short < 3 ? 0.5 : 1) * (0.75 + 0.25 * short / Math.max(m, n));
  }

  // ---- 칸 읽기 --------------------------------------------------------------------
  var ARROW = /^[▲△▼▽↑↓]$/;
  var CREDIT = /^(현금잔고|현금|신용|유통융자|자기융자|유통대주|자기대주|담보대출|매도대금|예탁담보|보통)$/;
  /** 낱말 하나가 값인지: { k: 'num'|'pct'|'kw'|'date'|'arrow', n, int, neg } 또는 null(글자) */
  function valueOf(tok) {
    var t = str(tok).replace(/^[_~|'"`.:;]+(?=[\d+\-▲▼△▽])/, '').replace(/[_~|'"`:;]+$/, '');
    if (ARROW.test(t)) return { k: 'arrow', neg: /[▼▽↓]/.test(t), raw: t };
    if (CREDIT.test(t)) return { k: 'kw', raw: t };
    if (/^\d{2,4}[.\/\-]\d{1,2}[.\/\-]\d{1,2}$/.test(t)) return { k: 'date', raw: t };
    var m = /^([▲△▼▽↑↓]?)([+\-]?)(\d[\d,]*(?:\.\d+)?)(%?)(원?)$/.exec(t);
    if (!m) return null;
    var n = Number(m[3].replace(/,/g, ''));
    if (!isFinite(n)) return null;
    var neg = m[2] === '-' || /[▼▽↓]/.test(m[1]);
    return { k: m[4] ? 'pct' : 'num', n: neg ? -n : n, int: m[3].indexOf('.') < 0, neg: neg, raw: t };
  }
  /**
   * 표 안의 줄들을 칸으로: 글자 칸(T)과 값 칸(V). 한 줄에 이름과 숫자가 함께 있으면 뒤쪽 숫자들만 값이에요.
   * 'KODEX 200'처럼 숫자로 끝나는 이름은 숫자가 하나뿐이면 이름으로 봐요. maxVals: 한 줄에 올 수 있는 값 수
   */
  function cellsOf(lines, maxVals) {
    var cells = [], sign = null;
    lines.forEach(function (line, li) {
      var toks = line.split(' ').filter(function (t) { return /[0-9A-Za-z가-힣]/.test(t) || ARROW.test(t); }), vals = [], i = toks.length - 1, v;
      for (; i >= 0; i--) { v = valueOf(toks[i]); if (!v) break; vals.unshift(v); }
      var lead = toks.slice(0, i + 1);
      if (lead.length && vals.length === 1 && vals[0].k === 'num') { lead = toks.slice(); vals = []; }
      while (lead.length && maxVals && vals.filter(function (x) { return x.k !== 'arrow'; }).length > maxVals) { lead.push(vals.shift().raw); }
      // 그림(화살표·단추)이 글자로 잘못 읽힌 한 글자짜리는 버려요(한글 한 글자는 꺾인 이름일 수 있어 둬요)
      var text = lead.join(' ').replace(/^[\s|:;'"`^~<>*]+|[\s|:;'"`^~<>*]+$/g, '');
      if (text && (text.length > 1 || /[가-힣]/.test(text))) { cells.push({ t: 'T', text: text, line: li }); sign = null; }
      vals.forEach(function (x) {
        if (x.k === 'arrow') { sign = x; return; }
        if (sign && x.k === 'num' && sign.neg && !x.neg) { x.n = -x.n; x.neg = true; }
        sign = null;
        cells.push({ t: 'V', v: x, line: li });
      });
    });
    return cells;
  }

  // ---- 키움증권 국내잔고 ---------------------------------------------------------------
  // 표의 칸: [이름, 뜻, 윗줄(1)/아랫줄(2), 짝, 값 종류, 비어 있을 수 있음]. 긴 이름부터 찾아요
  var KW_COLS = [
    ['손익분기매입가', 'bep', 2, '보유비중', 'money', 0], ['매입금액', 'cost', 1, '평가금액', 'money', 0], ['평가금액', 'value', 2, '매입금액', 'money', 0],
    ['보유수량', 'qty', 1, '가능수량', 'qty', 0], ['가능수량', 'qty2', 2, '보유수량', 'qty', 0], ['평가손익', 'pnl', 1, '수익률', 'signed', 0],
    ['신용구분', 'credit', 1, '신용이자', 'kw', 0], ['신용이자', 'interest', 2, '신용구분', 'money', 1], ['신용금액', 'creditAmt', 1, '대출수량', 'money', 1],
    ['대출수량', 'loanQty', 2, '신용금액', 'qty', 1], ['보유비중', 'weight', 1, '손익분기매입가', 'pct', 0],
    ['수익률', 'rate', 2, '평가손익', 'pct', 0], ['등락률', 'chg', 2, '대비', 'pct', 0], ['매입가', 'avg', 1, '현재가', 'money', 0], ['현재가', 'price', 2, '매입가', 'money', 0],
    ['수수료', 'fee', 1, '세금', 'money', 1], ['만기일', 'due', 1, '대출일', 'date', 1], ['대출일', 'loanDay', 2, '만기일', 'date', 1],
    ['대비', 'diff', 1, '등락률', 'signed', 0], ['세금', 'tax', 2, '수수료', 'money', 1]
  ];
  var KW_BY = {};
  KW_COLS.forEach(function (c) { KW_BY[c[0]] = c; });
  var KW_HEAD = new RegExp(KW_COLS.map(function (c) { return c[0].split('').join('\\s?'); }).join('|'), 'g');
  var USEFUL = { qty: 1, avg: 1, price: 1, cost: 1, value: 1, pnl: 1, rate: 1 };

  function fits(v, type) {
    if (type === 'pct') return v.k === 'pct';
    if (type === 'kw') return v.k === 'kw';
    if (type === 'date') return v.k === 'date';
    if (v.k !== 'num' || !v.int) return false;
    return type === 'signed' ? true : !v.neg;
  }
  /** 값들을 순서대로 칸에 맞추기. 건너뛴 칸은 비어 있을 수 있으면 0점, 아니면 5점. 돌려줌: { cost, map } (못 맞추면 cost 가 Infinity) */
  function align(vals, slots) {
    var n = vals.length, m = slots.length, INF = Infinity, best = [], from = [], i, j;
    if (n > m) return { cost: INF, map: [] };
    for (i = 0; i <= n; i++) { best[i] = []; from[i] = []; for (j = 0; j <= m; j++) { best[i][j] = INF; from[i][j] = 0; } }
    best[0][0] = 0;
    for (j = 1; j <= m; j++) {
      for (i = 0; i <= n; i++) {
        var skip = best[i][j - 1] + (slots[j - 1].opt ? 0 : 5);
        var take = i > 0 && fits(vals[i - 1], slots[j - 1].type) ? best[i - 1][j - 1] : INF;
        if (take <= skip) { best[i][j] = take; from[i][j] = 1; } else { best[i][j] = skip; from[i][j] = 0; }
      }
    }
    var map = [];
    if (best[n][m] < INF) { i = n; for (j = m; j >= 1; j--) if (from[i][j]) { map[i - 1] = j - 1; i--; } }
    return { cost: best[n][m], map: map };
  }
  /**
   * 칸들을 종목 줄로 나누기. 줄마다 이름 조각이 하나 이상 있고 값들이 칸 순서에 맞아야 해요.
   * 이름이 두 줄로 꺾이거나(값 사이에 이름 조각이 끼어요) 한 줄짜리 이름이 값 뒤에 오는 것까지 가장 그럴듯하게 나눕니다.
   */
  function splitRows(cells, slots) {
    var n = cells.length, INF = Infinity, best = [0], prev = [-1], rowAt = [null], i, j;
    var maxLen = slots.length + 6;
    function rowCost(a, b) {
      var names = [], vals = [], k;
      for (k = a; k < b; k++) { if (cells[k].t === 'T') names.push(cells[k].text); else vals.push(cells[k].v); }
      if (!names.length) return null;
      var al = align(vals, slots);
      if (al.cost === INF) return null;
      return { cost: al.cost + Math.max(0, names.length - 2) * 4 + (cells[a].t === 'V' ? 0.5 : 0), names: names, vals: vals, map: al.map };
    }
    for (j = 1; j <= n; j++) {
      best[j] = INF; prev[j] = -1; rowAt[j] = null;
      // 표 아래 딴 글(지수 전광판 등)이 섞였을 때: 칸 하나를 버리고 갈 수 있어요(비싸게)
      if (best[j - 1] + 6 < best[j]) { best[j] = best[j - 1] + 6; prev[j] = j - 1; rowAt[j] = null; }
      for (i = Math.max(0, j - maxLen); i < j; i++) {
        if (best[i] === INF) continue;
        var r = rowCost(i, j);
        if (r && best[i] + r.cost < best[j]) { best[j] = best[i] + r.cost; prev[j] = i; rowAt[j] = r; }
      }
    }
    var rows = [];
    for (j = n; j > 0; j = prev[j]) if (rowAt[j]) rows.unshift(rowAt[j]);
    return { rows: rows, cost: best[n] };
  }
  function pick(flat, re) { var m = re.exec(flat); return m ? toNum(m[1]) : null; }

  /** 키움증권 '국내잔고' 화면 한 장 → { kind, key, number, label, totals, rows, cols } (그 화면이 아니면 null) */
  function parseKiwoom(lines) {
    var flat = lines.join(' ');
    // '종목명' 머리글이 있거나, 그 글자가 안 읽혔어도 키움 잔고 화면의 다른 글(국내잔고·총 매입·추정자산)이 있어야 해요
    if (GOLD_SCREEN.test(flat) || !(/종목명/.test(flat) || /국내\s?잔고|키움\s?잔고|총\s?매입|추정\s?자산/.test(flat))) return null;
    var hi = -1, i;
    function headOnly(l) { return !l.replace(KW_HEAD, ' ').replace(/종목명/g, ' ').split(' ').some(function (t) { return t.length > 1; }); }
    for (i = 0; i < lines.length; i++) if (/종목명/.test(lines[i])) { hi = i; break; }
    // '종목명' 글자가 안 읽혔으면, 칸 이름만 있는 첫 줄을 머리글로 봐요(위쪽 탭의 '예수금' 같은 낱말은 칸 이름이 아니에요)
    for (i = 0; hi < 0 && i < lines.length; i++) if (headOnly(lines[i]) && /보유수량|매입금액|매입가|평가손익|신용구분|수수료|보유비중/.test(lines[i].replace(/\s/g, ''))) hi = i;
    if (hi < 0) return null;
    var a = hi, b = hi;
    while (a > 0 && headOnly(lines[a - 1])) a--;
    while (b < lines.length - 1 && headOnly(lines[b + 1])) b++;
    // 머리글에 나온 칸 이름(왼쪽부터). 윗줄·아랫줄 짝은 정해져 있어서 한쪽만 읽혀도 칸을 알아요
    var seen = {}, cols = [];
    lines.slice(a, b + 1).join(' ').replace(KW_HEAD, function (m) {
      var c = KW_BY[m.replace(/\s/g, '')];
      if (!c) return m;
      var top = c[2] === 1 ? c : KW_BY[c[3]];
      if (!seen[top[0]]) { seen[top[0]] = 1; cols.push({ top: top, bottom: KW_BY[top[3]] }); }
      return m;
    });
    if (!cols.length) return null;
    // 표 끝: 지수 전광판·아래 메뉴, 또는 소수점 있는 숫자(지수 값)가 나오는 줄
    var end = lines.length;
    for (i = b + 1; i < lines.length; i++) {
      if (/^지수(\s|$)|채팅|관심종목|^메뉴$|^\|{2,}$|^[IlO|<>\s]+$/.test(lines[i]) || /(^|\s)[▲▼]?\d[\d,]*\.\d+(\s|$)/.test(lines[i])) { end = i; break; }
    }
    function slot(c) { return { f: c[1], type: c[4], opt: !!c[5] }; }
    var rowMajor = cols.map(function (c) { return slot(c.top); }).concat(cols.map(function (c) { return slot(c.bottom); }));
    var colMajor = [];
    cols.forEach(function (c) { colMajor.push(slot(c.top)); colMajor.push(slot(c.bottom)); });
    var cells = cellsOf(lines.slice(b + 1, end), cols.length);
    // 글자 읽기가 칸을 가로로(윗줄 먼저) 내보냈는지 세로로(칸마다 위·아래) 내보냈는지: 검산이 더 잘 맞는 쪽, 같으면 칸에 더 잘 맞는 쪽
    function build(slots) {
      var sp = splitRows(cells, slots), score = 0;
      var rows = sp.rows.map(function (r) {
        var o = { name: r.names.join(''), parts: r.names.length, first: r.names[0] };
        r.vals.forEach(function (v, k) { var sl = slots[r.map[k]]; if (sl) o[sl.f] = v.k === 'kw' || v.k === 'date' ? v.raw : v.n; });
        o.cut = /\.{2,}\s*$/.test(o.name);
        o.name = o.name.replace(/\s*\.{2,}\s*$/, '').trim();
        var ck = checkStock(o);
        score += ck.pass - 2 * ck.fail;
        return o;
      });
      return { rows: rows, score: score, cost: sp.cost };
    }
    var b1 = build(rowMajor), b2 = build(colMajor);
    var rows = (b2.score > b1.score || (b2.score === b1.score && b2.cost < b1.cost) ? b2 : b1).rows;
    var acct = /(\d{4}-\d{4})\s*\[([^\]]{1,20})\]/.exec(flat);
    var totals = {
      cost: pick(flat, /총\s?매입\s*(\d[\d,]*)/), value: pick(flat, /총\s?평가\s*(\d[\d,]*)/),
      est: pick(flat, /추정\s?자산\s*(?:\S{1,2}\s)?\s*(\d[\d,]*)/), pnl: pick(flat, /총\s?손익\s*(-?\d[\d,]*)/), rate: null
    };
    var rm = /총\s?손익\s*-?\d[\d,]*\s*원?\s*(-?\d[\d,]*(?:\.\d+)?)\s*%/.exec(flat);
    if (rm) totals.rate = toNum(rm[1]);
    var useful = cols.some(function (c) { return USEFUL[c.top[1]] || USEFUL[c.bottom[1]]; });
    return {
      kind: 'kiwoom', number: acct ? acct[1] : '', label: acct ? acct[2].trim() : '', totals: totals, rows: rows, useful: useful,
      // '종목명' 머리글은 다른 증권사의 표에도 있어요. 계좌 번호·추정자산·'국내잔고'처럼 키움 잔고 화면에만 있는 글이 보일 때만 키움으로 확신해요
      clear: !!acct || totals.est != null || /키움/.test(flat) || (/국내\s?잔고/.test(flat) && !brokerOf(flat)),
      cols: cols.map(function (c) { return c.top[0] + '/' + c.bottom[0]; })
    };
  }

  // '현금잔고'(신용구분 칸의 글)와 헷갈리지 않게 금현물 화면에만 있는 글로 알아봐요
  var GOLD_SCREEN = /\[금현물\]|금_\s?잔고|금_\s?예수금|금_\s?주문|(?:^|\s)금\s?잔고\s?상세/;
  /** 키움증권 금현물 '금_잔고상세' 화면 한 장 */
  function parseKiwoomGold(lines) {
    var flat = lines.join(' ');
    if (!GOLD_SCREEN.test(flat) || !/보유량|금\s?99/.test(flat)) return null;
    var acct = /(\d{4}-\d{4})\s*\[([^\]]{1,20})\]/.exec(flat);
    var rows = [], re = /((?:미니\s?)?금)\s?99[.,]?99(?:[_\s]*(?:1\s?kg|100\s?g))?\S*\s+(\d[\d,]*(?:\.\d+)?)(?:\s+(\d[\d,]*(?:\.\d+)?))?/gi, m;
    while ((m = re.exec(flat))) {
      rows.push({ name: m[1].replace(/\s/g, '') + ' 99.99', qty: toNum(m[2]), settled: m[3] ? toNum(m[3]) : null });
    }
    var rate = /총\s?수익률\s*(-?\d[\d,]*(?:\.\d+)?)\s*%/.exec(flat);
    return {
      kind: 'kiwoom-gold', number: acct ? acct[1] : '', label: acct ? acct[2].trim() : '금현물', rows: rows,
      totals: {
        cash: pick(flat, /(?:^|[^정])\s?예수금\s*(\d[\d,]*)/), pnl: pick(flat, /총\s?손익\s*(-?\d[\d,]*)/), rate: rate ? toNum(rate[1]) : null,
        est: pick(flat, /추정\s?자산\s*(\d[\d,]*)/)
      }
    };
  }

  // ---- 업비트 투자내역 → 보유자산 -------------------------------------------------------
  var UP_LABEL = /^(평가손익|수익률|보유수량|매수평균가|평가금액|매수금액|보유자산|투자손익|거래내역|미체결|자동주문|투자내역)$/;
  function near(a, b, tol) { return Math.abs(a - b) <= tol; }
  /** 숫자 글 하나가 뜻할 수 있는 값들: 적힌 그대로, 그리고 글자 읽기가 쉼표와 마침표를 바꿔 읽었을 때의 값('1,565.200' → 1565200, '447,00000000' → 447). dec: 소수 자릿수 */
  function readings(s) {
    var t = str(s).replace(/[.,]+$/, ''), out = [], m;
    if (/^\d[\d,]*(?:\.\d+)?$/.test(t) && !/,\d{4}/.test(t) && !/^0,/.test(t)) out.push({ n: Number(t.replace(/,/g, '')), dec: (t.split('.')[1] || '').length });
    if (/^[1-9]\d{0,2}(?:[.,]\d{3})+$/.test(t) && t.indexOf('.') >= 0) out.push({ n: Number(t.replace(/[.,]/g, '')), dec: 0 });
    if ((m = /^(\d[\d.,]*)[.,](\d+)$/.exec(t)) && !out.length) out.push({ n: Number(m[1].replace(/[.,]/g, '') + '.' + m[2]), dec: m[2].length });
    return out;
  }
  /** 업비트 원화 시장의 호가 칸(비싼 코인은 규칙이 바뀌어도 괜찮게 한 자리 더 촘촘히). '평가금액 ÷ 수량'은 이 칸에 딱 맞아야 해요 */
  function upTick(p) { return p >= 1000000 ? 100 : p >= 100000 ? 10 : p >= 10000 ? 1 : p >= 10 ? 0.1 : p >= 1 ? 0.01 : p >= 0.1 ? 0.001 : p >= 0.01 ? 0.0001 : p >= 0.001 ? 0.00001 : 0; }
  /**
   * 업비트 코인 하나의 숫자 맞추기. q: 수량, money: 화면의 금액들(저마다 readings), gs·rs: 평가손익·수익률로 읽을 수 있는 값들
   *   ① 수량 × 매수평균가 = 매수금액  ② 평가금액 − 매수금액 = 평가손익  ③ 손익 ÷ 매수금액 = 수익률
   * ①이 맞고 ②·③ 가운데 하나라도 맞아야 확인된 것(sure)이에요. 평가금액이나 매수금액 하나가 틀리게 읽혔으면 나머지로 계산해요(이때는 ①과 ③이 다 맞아야 해요).
   * 돌려줌: { avg?, value?, cost, pnl?, rate?, sure, note } 또는 null
   */
  function solveUpbit(q, money, gs, rs) {
    var found = [], pairs = [], only = [], strong, top, best;
    function each(fn) { money.forEach(function (as, i) { as.forEach(function (a) { fn(a, i); }); }); }
    function e1(a, c) { return q > 0 && a.n > 0 && c > 0 && near(q * a.n, c, Math.max(2, Math.min(c * 0.005, q * Math.pow(10, -a.dec) + 1.5))) && c > q * a.n * 0.5; }
    function e3(c, g) { return c > 0 && rs.some(function (r) { return near(100 * g / c, r, 0.012 + 130 / c); }); }
    function same(x, y) { return near(x, y, Math.max(2, y * 0.0005)); }
    each(function (v, k) { each(function (c, j) {
      if (j === k || !(c.n > 0)) return;
      var g = v.n - c.n, okG = gs.some(function (z) { return near(g, z, Math.max(2, c.n * 0.0005)); }), okR = e3(c.n, g);
      if (okG || okR) pairs.push({ v: v.n, c: c.n, k: k, j: j, g: g, n: okG && okR ? 2 : 1, off: gs.reduce(function (m, z) { return Math.min(m, Math.abs(g - z)); }, v.n) });
    }); });
    strong = pairs.filter(function (p) { return p.n === 2; });
    each(function (a, i) {
      pairs.forEach(function (p) { if (i !== p.k && i !== p.j && e1(a, p.c)) found.push({ score: 1 + p.n, avg: a.n, value: p.v, cost: p.c, pnl: p.g, off: p.off + Math.abs(q * a.n - p.c) }); });
      each(function (x, j) {
        if (j === i) return;
        if (e1(a, x.n)) only.push({ avg: a.n, cost: x.n });
        gs.forEach(function (g) {
          if (e3(x.n, g) && e1(a, x.n)) found.push({ score: 1, avg: a.n, value: x.n + g, cost: x.n, pnl: g, off: Math.abs(q * a.n - x.n) });
          if (e3(x.n - g, g) && e1(a, x.n - g)) found.push({ score: 1, avg: a.n, value: x.n, cost: x.n - g, pnl: g, off: Math.abs(q * a.n - x.n + g) });
        });
      });
    });
    // 화면에 ②·③이 다 맞는 두 금액이 그대로 있으면, 그와 다른 매입금액을 계산해 낸 풀이는 틀린 것이에요
    found = found.filter(function (f) { return f.value > 0 && (f.score > 1 || !strong.length || strong.some(function (p) { return same(f.cost, p.c); })); });
    if (found.length) {
      top = Math.max.apply(null, found.map(function (f) { return f.score; }));
      // 매수평균가와 현재가가 거의 같으면(방금 산 코인) 평가금액과 매수금액을 바꿔도 맞아 보여요. 화면의 손익과 매수금액에 가장 가까운 풀이를 골라요
      found = found.filter(function (f) { return f.score === top; }).sort(function (a, b) { return a.off - b.off; });
      best = found[0];
      // 한 개 값: 평가금액 ÷ 수량. 호가에 맞아야 하고, 현재가가 화면에 같이 있으면 그것과도 맞아야 해요
      var p = best.value / q, t = upTick(p), slack = 1.1 / q + p * 1e-9;
      best.sure = found.every(function (f) { return same(f.cost, best.cost); }) && (!t || Math.abs(p - Math.round(p / t) * t) <= slack);
      each(function (x) { if (x.n !== best.value && x.n !== best.cost && !found.some(function (f) { return f.avg === x.n; }) && Math.abs(x.n / p - 1) < 0.03 && !near(x.n, p, slack)) best.sure = false; });
      best.note = best.sure ? '' : UP_ODD;
      return best;
    }
    if (strong.length && strong.every(function (p) { return same(p.c, strong[0].c); })) return { value: strong[0].v, cost: strong[0].c, pnl: strong[0].g, sure: false, note: UP_ODD };
    if (only.length === 1) return { avg: only[0].avg, cost: only[0].cost, sure: false, note: '평가손익과 수익률이 안 읽혀서 확인하지 못했어요. 맞으면 넣어 주세요.' };
    return null;
  }
  var UP_ODD = '수량 × 매수평균가가 매수금액과 맞지 않아요. 수량을 확인해 주세요.';
  /** 업비트 '투자내역 → 보유자산' 화면 한 장 */
  function parseUpbit(lines, book) {
    var flat = lines.join(' ');
    if (!/KRW/.test(flat) || !/보유\s?자산/.test(flat) || !/매수평균가|매수금액|총\s?매수|보유\s?KRW/.test(flat)) return null;
    var rows = [], marks = [], i, m;
    // 코인마다 '(BTC)' 같은 기호가 있어요. 이름은 그 앞의 글자 줄
    for (i = 0; i < lines.length; i++) {
      m = /\(([A-Z][A-Z0-9]{1,9})\)/.exec(lines[i]) || /\(([A-Z0-9]{1,10})\)/.exec(lines[i]);
      if (m && !/^[A-Z][A-Z0-9]{1,9}$/.test(m[1]) && !(book && book.code(m[1], 'coin'))) m = null; // 한 글자나 숫자로 시작하는 기호(F·2Z)는 목록에 있는 것만
      if (!m || /^공지/.test(lines[i]) || /^[의은는이가을를에와과]\s?[가-힣]/.test(lines[i].slice(m.index + m[0].length).trim())) continue;
      var name = lines[i].slice(0, m.index).trim(), at = i, j;
      for (j = i - 1; !name && j >= Math.max(0, i - 4); j--) {
        var cand = lines[j].replace(/[\[\]^<>|]/g, '').trim();
        if (/숨기기|공지|안내/.test(cand)) break;
        if (cand && !UP_LABEL.test(cand) && !valueOf(cand.split(' ')[0]) && /[가-힣A-Za-z]/.test(cand)) { name = cand.split(' ').filter(function (t) { return !UP_LABEL.test(t) && !valueOf(t); }).join(' '); at = j; }
      }
      marks.push({ code: m[1], name: name.replace(/[\[\]^<>|]/g, '').trim(), from: at, line: i });
    }
    // 기호 줄이 안 읽혔거나 틀리게 읽힌 코인: 수량 뒤의 기호('0.02150000 BTC')와 그 위의 이름 줄('비트코인')이 같은 코인이면 그 코인이에요
    function called(text, e) { return [text, text.replace(/\s*평가손익.*$/, '')].some(function (t) { return t.trim() === e.name || book.lookup(t, 'coin').indexOf(e) >= 0; }); }
    if (book) lines.forEach(function (line, at) {
      var s = /(?:^|\s)\d[\d,.]*\s?([A-Z0-9]{1,10})(?![A-Z0-9)])/.exec(line), e = s && s[1] !== 'KRW' ? book.code(s[1], 'coin') : null, k, up;
      if (!e || marks.some(function (x) { return x.code === e.code; })) return;
      up = marks.filter(function (x) { return x.from <= at; }).pop();
      if (up && called(up.name, e)) { up.code = e.code; return; }
      for (k = at; k > (up ? up.line : -1) && k >= at - 9; k--) if (called(lines[k], e)) { marks.push({ code: e.code, name: e.name, from: k, line: at }); marks.sort(function (x, y) { return x.from - y.from; }); return; }
    });
    marks.forEach(function (mk, k) {
      var to = k + 1 < marks.length ? marks[k + 1].from : lines.length;
      var block = lines.slice(mk.from, to).join(' ');
      var q = new RegExp('(\\d[\\d,.]*)\\s?' + mk.code + '(?![A-Z0-9)])').exec(block);
      // 부호가 붙은 금액은 손익이라 빼고 봐요
      var krw = [], re = /([+\-]\s?)?(\d[\d,.]*)\s?KRW/g, x;
      while ((x = re.exec(block))) if (!x[1] && !/평가손익\s*$/.test(block.slice(0, x.index))) krw.push(readings(x[2]));
      krw = krw.filter(function (a) { return a.length && a[0].n > 0; }).slice(0, 5); // '0 KRW'(스테이킹 같은 메뉴)는 코인의 금액이 아니에요
      // 손익·수익률: 부호가 '+'로 적혀 있거나 없으면 이익
      function signed(m) { return m ? readings(m[2]).map(function (a) { return m[1] === '-' ? -a.n : a.n; }) : []; }
      var gs = signed(/평가손익\s*([+\-])?\s?(\d[\d,.]*)/.exec(block)), rs = signed(/수익률\s*([+\-])?\s?(\d[\d,.]*)\s*%/.exec(block)), qs = q ? readings(q[1]) : [], hit = null, qty = 0;
      // 업비트의 수량은 소수점 아래 여덟 자리로 적혀요. 쉼표·마침표가 바뀌어 여러 값이 되면 검산이 맞는 쪽을 써요
      qs.forEach(function (a) { var h = solveUpbit(a.n, krw, gs, rs); if (h && (!hit || (h.sure && !hit.sure))) { hit = h; qty = a.n; } });
      var o = { code: mk.code, name: mk.name, qty: qty || (qs.length ? qs[0].n : 0), pnl: gs.length ? gs[0] : null, rate: rs.length ? rs[0] : null, sure: false };
      if (!hit && !(o.qty > 0) && krw.length >= 2) hit = solveUpbit(0, krw, gs, rs); // 수량을 못 읽었어도 매수금액은 채워 둬요
      if (hit) { o.avg = hit.avg; o.value = hit.value; o.cost = hit.cost; o.sure = hit.sure; o.note = hit.note; if (hit.pnl !== undefined) o.pnl = hit.pnl; }
      else if (krw.length === 3 && o.qty > 0) { o.avg = krw[0][0].n; o.value = krw[1][0].n; o.cost = krw[2][0].n; } // 화면 순서대로(검산은 안 맞음)
      // 수량 줄이 안 읽힌 코인도 말없이 빠뜨리지 않아요(안내 글 속의 '(BTC)'는 아래에 금액과 손익이 없어요)
      if (!(o.qty > 0)) { delete o.qty; o.note = '수량을 읽지 못했어요. 수량을 넣어 주세요.'; }
      if (o.qty > 0 || (krw.length >= 2 && (gs.length || rs.length))) rows.push(o);
    });
    var cash = /보유\s?KRW\s*(?:총\s?보유\s?자산\s*)?(\d[\d,]*)/.exec(flat);
    return {
      kind: 'upbit', number: '', label: '업비트', rows: rows, own: /보유수량/.test(flat) && /매수평균가/.test(flat) && /평가금액/.test(flat) && /매수금액/.test(flat),
      totals: { cash: cash ? toNum(cash[1]) : null, cost: pick(flat, /총\s?매수\s*(\d[\d,]*)/), value: pick(flat, /총\s?평가\s*(\d[\d,]*)/) }
    };
  }

  // ---- 영문 증권 앱의 보유 종목 목록: 종목 기호 + 'N shares' ---------------------------------------
  // 글자 읽기 결과는 'MSFT' / '4 shares' / '-$120.50' 처럼 줄마다 따로 나오기도 하고, 'MSFT 4 shares' 처럼 한 줄로 나오기도 해요.
  // 오른쪽의 금액은 앱 설정에 따라 수익·평가금액·현재가로 바뀌어서 믿지 않아요. 그래서 종목 기호와 수량만 읽어요(매입금액은 비워 둠).
  var TICKER = /^[A-Z][A-Z0-9]{0,5}(?:[.\-][A-Z]{1,2})?$/;
  var SHARES = /(\d[\d,]*(?:\.\d+)?)\s*shares?(?![A-Za-z])/i;
  var MONEYISH = /^[+\-]?\s?\$?\s?\d[\d,]*(?:\.\d+)?\s?%?$/;
  var SHARE_GROUP = '미국 주식';
  var MONEY_TAIL = /(?:\s+[+\-]?\s?\$?\s?\d[\d,]*(?:\.\d+)?\s?%?)+$/;
  /** 금액을 둘러싼 테두리가 괄호·세로줄로 읽힌 것('[-$120.50]', '| +$3.20')을 걷어 낸 줄 */
  function bare(line) { return str(line).replace(/[\[\](){}<>|]/g, ' ').replace(/\s+/g, ' ').trim(); }
  /** 줄 끝의 금액·비율('-$120.50', '+1.2%')을 떼고 남은 것이 종목 기호면 그 기호 */
  function tickerOf(line) {
    var t = bare(line).replace(MONEY_TAIL, '').trim();
    return TICKER.test(t) ? t : '';
  }
  /** 기호 뒤에 그래프 찌꺼기가 붙은 줄('AMD ot -$61.40'): 맨 앞 낱말이 기호이고 나머지가 소문자·기호 부스러기뿐이면 그 기호(확실하지는 않음) */
  function looseTicker(line) {
    var w = bare(line).replace(MONEY_TAIL, '').trim().split(' ');
    if (w.length < 2 || !TICKER.test(w[0])) return '';
    return /^[a-z .,'’|·:;_~^=+*\-]{1,24}$/.test(w.slice(1).join(' ')) ? w[0] : '';
  }
  /** 금액 줄, 글자·숫자가 없는 줄(그래프 점), 소문자 부스러기 + 금액 줄: 기호를 찾을 때 건너뛰어도 되는 줄. 돌려줌: 0 아님 · 1 깨끗함 · 2 부스러기 */
  function skipKind(line) {
    var b = bare(line);
    if (MONEYISH.test(b) || !/[A-Za-z0-9가-힣]/.test(b)) return 1;
    var rest = b.replace(MONEY_TAIL, '').trim();
    return rest !== b && /^[a-z .,'’|·:;_~^=+*\-]{1,24}$/.test(rest) ? 2 : 0;
  }
  /**
   * 글(또는 줄 목록)에서 [{ code, qty, sure }] 를 꺼내요. 수량 줄('3 shares')을 찾고, 그 줄 앞쪽이나 바로 위 줄들에서 종목 기호를 찾아요.
   * sure: 기호 줄과 수량 줄이 깨끗하게 붙어 있을 때만 true. 사이에 부스러기가 끼었거나 기호 줄에 다른 글자가 섞였으면 false(물어봐요).
   * loose(붙여넣기용): 'NFLX 3', 'nflx 3주' 처럼 shares 가 없는 한 줄도 받아요.
   */
  function shareRows(input, loose) {
    var lines = Object.prototype.toString.call(input) === '[object Array]' ? input : linesOf(input), rows = [], seen = {}, i, j;
    function add(code, qty, sure) {
      code = code.toUpperCase();
      if (!(qty > 0) || qty > 1e7 || seen[code]) return;
      seen[code] = 1;
      rows.push({ code: code, qty: qty, sure: sure });
    }
    for (i = 0; i < lines.length; i++) {
      var line = lines[i], m = SHARES.exec(line);
      if (!m) {
        var lm = loose ? /^([A-Za-z][A-Za-z0-9]{0,5}(?:[.\-][A-Za-z]{1,2})?)\s+(\d[\d,]*(?:\.\d+)?)\s?주?$/.exec(line) : null;
        if (lm) add(lm[1], toNum(lm[2]), true);
        continue;
      }
      var qty = toNum(m[1]), head = line.slice(0, m.index).trim(), code = '', sure = true;
      if (head) {
        // 같은 줄 앞쪽: 금액 조각을 빼고 남은 것이 기호 하나면 그것('MSFT 4 shares'). 다른 낱말이 섞였으면 맨 앞이 기호일 때만(확실하지 않음)
        var w = head.split(' ').filter(function (t) { return !MONEYISH.test(t); });
        if (w.length === 1 && (TICKER.test(w[0]) || (loose && TICKER.test(w[0].toUpperCase())))) code = w[0];
        else if (w.length > 1 && TICKER.test(w[0]) && looseTicker(w.join(' '))) { code = w[0]; sure = false; }
      }
      // 위 줄들에서: 금액 줄과 그래프 찌꺼기는 건너뛰어요. 다른 글(앞 종목의 수량 줄 등)이 나오면 멈춰요
      for (j = i - 1; !code && j >= Math.max(0, i - 3); j--) {
        var exact = tickerOf(lines[j]), lt = exact ? '' : looseTicker(lines[j]), sk;
        if (exact) code = exact;
        else if (lt) { code = lt; sure = false; }
        else if (!(sk = skipKind(lines[j]))) break;
        else if (sk === 2) sure = false;
      }
      if (code) add(code, qty, sure);
    }
    return rows;
  }
  /** 보유 종목 목록 화면 한 장(기호 + N shares 가 하나라도 있으면) */
  function parseShares(lines) {
    var rows = shareRows(lines);
    return rows.length ? { kind: 'shares', number: '', label: '', rows: rows, totals: {} } : null;
  }

  // ---- 여러 장 합치기 -----------------------------------------------------------------
  function mergeRow(into, r) {
    ['qty', 'avg', 'price', 'cost', 'value', 'pnl', 'rate', 'bep'].forEach(function (f) { if (into[f] === undefined && r[f] !== undefined) into[f] = r[f]; });
    // 덜 잘린 이름을 남겨요
    if ((into.cut && !r.cut) || (into.cut === r.cut && norm(r.name).length > norm(into.name).length)) { into.name = r.name; into.cut = r.cut; into.first = r.first; }
  }
  /** 키움 종목 한 줄 검산: 맞아떨어지는 식이 하나라도 있고 어긋나는 식이 없으면 sure */
  function checkStock(r) {
    var pass = 0, fail = 0, base = r.cost > 0 ? r.cost : (r.avg > 0 && r.qty > 0 ? r.avg * r.qty : 0);
    function t(ok) { if (ok) pass++; else fail++; }
    if (r.qty > 0 && r.avg > 0 && r.cost > 0) t(near(r.avg * r.qty, r.cost, Math.max(2, r.qty * 0.51)));
    if (r.qty > 0 && r.price > 0 && r.value > 0) t(near(r.price * r.qty, r.value, Math.max(2, r.qty * 0.51)));
    if (r.pnl !== undefined && r.rate !== undefined && base > 0) t(near(r.pnl / base * 100, r.rate, 0.012));
    if (r.pnl !== undefined && r.value > 0 && r.cost > 0) t(near(r.value - r.cost, r.pnl, Math.max(10, r.cost * 0.005)));
    return { pass: pass, fail: fail };
  }
  /** 여러 장에서 읽은 두 줄이 같은 종목일 수 없는지: 이름이 서로 다른 종목의 이름이거나('삼성전자'와 '삼성전자우'), 이름이 똑같지 않은데 수량·매입가·매입금액이 다를 때 */
  function apart(x, r, samePage, book) {
    var a = norm(x.name), b = norm(r.name), clash = ['qty', 'avg', 'cost'].some(function (f) { return x[f] !== undefined && r[f] !== undefined && x[f] !== r[f]; });
    if (a === b) return samePage && clash; // 같은 장에 같은 이름이 두 번(현금 · 신용)
    if (book && !x.cut && !r.cut && book.lookup(x.name, 'stock').length && book.lookup(r.name, 'stock').length) return true;
    return clash || (samePage && !(x.cut || r.cut));
  }
  function finishKiwoom(pages, book) {
    var first = pages[0], rows = [], totals = {}, notes = [];
    pages.forEach(function (p) { ['cost', 'value', 'est', 'pnl', 'rate'].forEach(function (f) { if (totals[f] == null && p.totals[f] != null) totals[f] = p.totals[f]; }); });
    var good = pages.filter(function (p) { return p.useful; });
    // 쓸모 있는 칸(수량·금액)이 없는 화면은 종목이 하나일 때만 이름을 써요(여러 줄이면 이름 줄을 헷갈릴 수 있어서)
    var single = !good.length && pages.filter(function (p) { return p.rows.length === 1; })[0];
    (good.length ? good : single ? [single] : []).forEach(function (p) {
      p.rows.forEach(function (r, idx) {
        var hit = null, bestS = 0;
        rows.forEach(function (x, k) {
          if (apart(x, r, x.page === p, book)) return;
          var s = similar(x.name, r.name) + (k === idx ? 0.05 : 0);
          if (s > bestS) { bestS = s; hit = x; }
        });
        if (hit && bestS >= 0.75) mergeRow(hit, r);
        else rows.push({ page: p, name: r.name, first: r.first, cut: r.cut, qty: r.qty, avg: r.avg, price: r.price, cost: r.cost, value: r.value, pnl: r.pnl, rate: r.rate, bep: r.bep });
      });
    });
    var totalsOk = totals.cost > 0 && totals.pnl != null && totals.rate != null && near(totals.pnl / totals.cost * 100, totals.rate, 0.012);
    var items = rows.map(function (r) {
      var o = { type: '주식', name: r.name, first: r.first || r.name, cut: !!r.cut, qty: r.qty, avg: r.avg, price: r.price, cost: r.cost, value: r.value, pnl: r.pnl, rate: r.rate };
      var ck = checkStock(r); // 화면에서 읽은 값끼리만 검산해요(아래에서 계산해 채우는 값은 빼고)
      o.sure = ck.pass > 0 && ck.fail === 0; o.bad = ck.fail > 0;
      if (o.bad) o.note = '화면의 숫자끼리 맞지 않아요';
      // 매입가는 원 단위로 반올림돼 있어 '매입가 × 수량'은 수량의 절반 원까지 다를 수 있어요. 매입가가 1,000원이 안 되면 그 차이가 눈에 띄어요(costLoose)
      if (!(o.cost > 0) && o.avg > 0 && o.qty > 0) { o.cost = Math.round(o.avg * o.qty); o.costApprox = true; o.costLoose = o.avg < 1000; }
      if (!(o.value > 0) && o.price > 0 && o.qty > 0) o.value = Math.round(o.price * o.qty);
      return o;
    });
    // 종목이 하나뿐이면 합계가 곧 그 종목 값이에요
    if (items.length === 1 && totalsOk) {
      var it = items[0];
      if (!(it.cost > 0) || it.costApprox) { it.cost = totals.cost; it.costApprox = false; it.costLoose = false; }
      if (!(it.value > 0) && totals.value > 0) it.value = totals.value;
      if (!it.bad) it.sure = true;
    }
    var sumCost = 0, sumValue = 0, allCost = items.length > 0, allValue = items.length > 0;
    items.forEach(function (x) { if (x.cost > 0) sumCost += x.cost; else allCost = false; if (x.value > 0) sumValue += x.value; else allValue = false; });
    // 합계가 맞으면 화면에 보인 종목이 그 계좌의 전부예요(어림한 매입금액은 몇 원 다를 수 있어요)
    // 매입가는 원 단위로 반올림돼 있어서 '매입가 × 수량'은 종목마다 수량의 절반 원까지 다를 수 있어요
    var approx = items.filter(function (x) { return x.costApprox; }), slack = 2;
    approx.forEach(function (x) { slack += x.qty * 0.51; });
    var complete = (allValue && totals.value > 0 && near(sumValue, totals.value, 2)) || (allCost && totals.cost > 0 && near(sumCost, totals.cost, slack));
    // 어림한 종목이 하나뿐이고 종목이 다 보이면, 합계에서 나머지를 빼서 정확한 매입금액을 알 수 있어요
    if (approx.length === 1 && allCost && totals.cost > 0 && complete) {
      approx[0].cost += totals.cost - sumCost; approx[0].costApprox = false; approx[0].costLoose = false;
    }
    // 읽은 금액의 합이 화면의 합계와 똑같으면 그 금액들은 제대로 읽힌 거예요
    var exact = !approx.length && ((allCost && totals.cost > 0 && sumCost === totals.cost) || (allValue && totals.value > 0 && sumValue === totals.value));
    if (exact) items.forEach(function (x) { if (!x.bad) x.sure = true; });
    var cash = totals.est != null && totals.value != null && totals.est >= totals.value ? totals.est - totals.value : null;
    if (!items.length) notes.push(pages.some(function (p) { return p.rows.length > 1; }) ? '수량·금액이 보이는 화면(매입가·보유수량 칸)을 캡처해 주세요.' : '종목을 찾지 못했어요.');
    return {
      source: 'kiwoom', broker: '키움', clear: pages.some(function (p) { return p.clear; }), seen: first.seen || '', label: first.label, number: first.number, items: items, cash: cash, cashSure: cash !== null && totalsOk,
      complete: !!complete, totals: totals, pages: pages.length, notes: notes
    };
  }
  function finishGold(pages) {
    var first = pages[0], t = {}, items = [];
    pages.forEach(function (p) { ['cash', 'pnl', 'rate', 'est'].forEach(function (f) { if (t[f] == null && p.totals[f] != null) t[f] = p.totals[f]; }); });
    pages.forEach(function (p) {
      p.rows.forEach(function (r) {
        if (items.some(function (x) { return x.name === r.name; })) return;
        items.push({ type: '금', code: 'KRX', name: r.name, unit: 'g', qty: r.qty, sure: r.qty > 0 && (r.settled === null || r.settled === r.qty) });
      });
    });
    // 이 화면에는 매입금액이 없어요. 종목이 하나면 총손익 ÷ 총수익률로 어림해요
    if (items.length === 1 && t.pnl != null && t.rate) {
      var cost = Math.round(Math.abs(t.pnl / (t.rate / 100)));
      if (cost > 0) { items[0].cost = cost; items[0].costApprox = true; items[0].costLoose = true; }
    }
    return {
      source: 'kiwoom-gold', broker: '키움', label: first.label || '금현물', number: first.number, items: items, cash: t.cash != null ? t.cash : null, cashSure: t.cash != null,
      complete: items.length > 0, totals: t, pages: pages.length, notes: items.length ? [] : ['금 보유량을 찾지 못했어요.']
    };
  }
  function finishUpbit(pages) {
    var t = {}, items = [];
    pages.forEach(function (p) { ['cash', 'cost', 'value'].forEach(function (f) { if (t[f] == null && p.totals[f] != null) t[f] = p.totals[f]; }); });
    pages.forEach(function (p) {
      p.rows.forEach(function (r) {
        var old = items.filter(function (x) { return x.code === r.code; })[0];
        if (old) {
          // 틀리게 읽힌 쪽(검산이 안 맞음)은 버리고, 둘 다 맞거나 둘 다 안 맞는데 수량이 다르면 물어봐요
          if (old.sure !== !!r.sure) { if (r.sure) items[items.indexOf(old)] = toItem(r); }
          else if (old.qty > 0 && r.qty > 0 && Math.abs(old.qty - r.qty) > 1e-9) { old.sure = old.ok = false; old.note = twice(r.qty, old.qty); }
          else if (!(old.qty > 0) && r.qty > 0) items[items.indexOf(old)] = toItem(r);
          return;
        }
        items.push(toItem(r));
      });
    });
    function toItem(r) {
      var o = { type: '코인', code: r.code, name: r.name || r.code, qty: r.qty, cost: r.cost, avg: r.avg, value: r.value, pnl: r.pnl, rate: r.rate, sure: !!r.sure, ok: !!r.sure };
      if (!o.sure && (r.note || r.cost !== undefined)) o.note = r.note || '화면의 숫자끼리 맞지 않아요';
      return o;
    }
    var sumCost = 0, sumValue = 0;
    items.forEach(function (x) { sumCost += x.cost || 0; sumValue += x.value || 0; });
    var complete = items.length > 0 && ((t.value > 0 && near(sumValue, t.value, Math.max(2, items.length))) || (t.cost > 0 && near(sumCost, t.cost, Math.max(2, items.length))));
    return {
      source: 'upbit', broker: '업비트', label: '업비트', number: '', items: items, cash: t.cash != null ? t.cash : null, cashSure: t.cash != null,
      complete: complete, totals: t, pages: pages.length, notes: items.length || t.cash != null ? [] : ['코인을 찾지 못했어요. 투자내역 → 보유자산에서 코인 목록이 보이게 캡처해 주세요.']
    };
  }

  /**
   * 캡처에서 읽은 글(여러 장은 배열이나 '--- 다음 캡처 ---' 줄로 나눈 글) → 계좌별 보유 종목.
   * 돌려줌: { accounts: [{ source, broker, label, number, items, cash, cashSure, complete, totals, pages, notes }], unknown: 못 알아본 장 수, trades 그중 체결·주문 내역, missed 나머지가 몇 번째인지, pages }
   * items: { type, name, code?, unit?, qty?, cost?, costApprox?, value?, price?, sure, note?, cut? }
   */
  function parse(input, opts) {
    var texts = Object.prototype.toString.call(input) === '[object Array]' ? input : str(input).split(PART);
    var groups = {}, order = [], unknown = 0, trades = 0, missed = [], pages = 0, book = (opts && opts.names) || null;
    texts.forEach(function (text, at) {
      var lines = linesOf(text);
      if (!lines.length) return;
      pages++;
      var p = parseKiwoomGold(lines) || parseUpbit(lines, book), any = null;
      // 업비트처럼 생겼지만 '(BTC)' 같은 기호가 안 보여 하나도 못 찾았거나 검산이 안 맞는 코인이 있는 장은, 어느 화면이든 읽는 쪽이 더 많이 읽으면 그쪽을 써요
      if (p && p.kind === 'upbit' && !(p.rows.length && p.rows.every(function (r) { return r.sure; })) && book && MT.Capture.readAny) {
        any = MT.Capture.readAny(lines, book);
        var good = any && !any.trades && any.mode === 'coin' && any.rows.length ? (p.rows.length ? MT.Capture.finishAny([any], book).items.filter(function (it) { return it.ok; }).length : 1) : 0;
        // 업비트 화면이 분명하면(칸 이름 네 개가 다 보임) 다른 읽는 법은 빠진 코인을 더 찾았을 때만 써요. 칸 이름이 숫자 아래에 있어서 뜻을 바꿔 읽기 쉬워요
        if (good && p.own && p.rows.length && any.rows.every(function (r) { return p.rows.some(function (x) { return r.list.some(function (e) { return e.code === x.code; }); }); })) good = 0;
        if (good > p.rows.filter(function (r) { return r.sure; }).length) { if (p.totals.cash != null) any.cash = p.totals.cash; p = any; }
      } else if (!p) {
        // 아는 화면(키움 국내잔고 · 영문 앱의 'N shares' 목록)이 아니거나 그 해석이 잘 안 맞으면, 종목 이름 목록으로 어느 화면이든 읽는 쪽을 써요
        any = book && MT.Capture.readAny ? MT.Capture.readAny(lines, book) : null;
        p = better(parseKiwoom(lines) || parseShares(lines), any, book);
      }
      // 체결·주문·배당 내역 화면: 거기 적힌 수량은 가진 수량이 아니에요
      if (p && p.trades) { trades++; unknown++; return; }
      if (!p) { unknown++; missed.push(at); return; }
      var key = p.kind + '|' + (p.number || (p.kind === 'kiwoom' ? [p.totals.cost, p.totals.value].join('/') : p.kind === 'any' ? p.mode + '/' + p.broker : ''));
      if (!groups[key]) { groups[key] = []; order.push(key); }
      groups[key].push(p);
    });
    // 어느 화면이든 읽기: 증권사 이름이 안 보이는 장은, 같이 넣은 장들에서 보인 증권사가 하나뿐이면 그 계좌의 다음 장으로 봐요(내려 가며 찍은 사진에는 이름이 없기 쉬워요)
    ['stock', 'coin'].forEach(function (mode) {
      var bare = 'any|' + mode + '/', named = order.filter(function (k) { return k.indexOf(bare) === 0 && k !== bare; });
      if (!groups[bare] || named.length !== 1) return;
      // 장 순서는 넣은 순서대로
      var first = Math.min(order.indexOf(bare), order.indexOf(named[0]));
      groups[named[0]] = order.indexOf(bare) < order.indexOf(named[0]) ? groups[bare].concat(groups[named[0]]) : groups[named[0]].concat(groups[bare]);
      delete groups[bare];
      order = order.filter(function (k) { return k !== bare && k !== named[0]; });
      order.splice(first, 0, named[0]);
    });
    var accounts = order.map(function (k) {
      var g = groups[k], kind = g[0].kind;
      return kind === 'kiwoom' ? finishKiwoom(g, book) : kind === 'kiwoom-gold' ? finishGold(g) : kind === 'shares' ? finishShares(g) : kind === 'any' ? MT.Capture.finishAny(g, book) : finishUpbit(g);
    });
    oneUpbit(accounts);
    if (book) accounts.forEach(function (acc) { nameItems(acc, book); });
    // 키움으로 확신할 수 없는 표를 그 표 읽는 법으로 읽은 것: 계좌 이름은 모르는 것으로 두고 물어봐요
    accounts.forEach(function (acc) {
      if (acc.source !== 'kiwoom' || acc.clear !== false) return;
      acc.source = 'any'; acc.mode = 'stock'; acc.broker = acc.seen || '증권 앱'; acc.label = '보유 종목';
      acc.items.forEach(function (it) { it.ok = !!it.sure; });
    });
    return { accounts: accounts, unknown: unknown, trades: trades, missed: missed, pages: pages };
  }
  function twice(a, b) { return '같은 종목이 두 번 나오는데 수량이 달라요(' + a + ' · ' + b + '). 맞는지 확인해 주세요.'; }
  /** 업비트 화면을 어떤 장은 업비트 읽는 법으로, 어떤 장은 코인 이름으로 읽었으면 한 계좌로 모아요 */
  function oneUpbit(accounts) {
    var up = accounts.filter(function (a) { return a.source === 'upbit'; })[0], coins = accounts.filter(function (a) { return a.source === 'any' && a.mode === 'coin'; });
    var to = coins.filter(function (a) { return a.broker === '업비트'; })[0] || (coins.length === 1 && coins[0].broker === '코인 거래소' ? coins[0] : null);
    if (!up || !to) return;
    up.items.slice().reverse().forEach(function (it) {
      var old = to.items.filter(function (x) { return x.code === it.code; })[0];
      it.ok = !!it.sure;
      if (!old) { to.items.unshift(it); return; }
      if (old.qty > 0 && it.qty > 0 && Math.abs(old.qty - it.qty) > 1e-9) { old.sure = false; old.ok = false; old.soft = false; old.note = twice(it.qty, old.qty); }
      else if (it.sure && !old.sure) to.items[to.items.indexOf(old)] = it;
    });
    to.broker = '업비트'; to.pages += up.pages;
    if (up.cash !== null) { to.cash = up.cash; to.cashSure = up.cashSure; }
    accounts.splice(accounts.indexOf(up), 1);
  }
  /** 아는 화면으로 읽은 것(known)과 어느 화면이든 읽기(any) 가운데 검산이 더 많이 맞은 쪽 */
  function better(known, any, book) {
    if (any && any.trades) return known && (known.kind === 'shares' || known.clear) ? known : any;
    if (known && known.kind === 'shares') return any && any.rows.length > known.rows.length ? any : known;
    if (!known || !any) return known || any;
    var k = 0, kq = 0, a = 0, aq = 0;
    // 키움이 분명하지 않은 표에서는 수량을 읽은 줄만 맞은 것으로 쳐요(한 줄로 된 표에서는 키움 읽는 법이 수량을 이름에 붙여 버려요: '산일전기 60')
    known.rows.forEach(function (r) { var ck = checkStock(r); if (ck.pass > 0 && ck.fail === 0 && (known.clear || r.qty > 0)) k++; if (r.qty > 0) kq++; });
    // 어느 화면이든 읽기 쪽은 '확인됨'까지 간 줄을 세요(식이 맞고 시세와도 어긋나지 않는 줄)
    MT.Capture.finishAny([any]).items.forEach(function (it) { if (it.sure) a++; if (it.qty > 0) aq++; });
    // 키움이 분명하지 않은 표('종목명' 머리글만 있음)는 그 줄들을 적어도 그만큼 읽었으면 어느 화면이든 읽기 쪽. 종목을 더 많이 찾았을 때도요(키움 읽는 법은 이름 두 줄을 하나로 붙이기도 해요: 'NHN네이처셀').
    // 키움으로 읽었더라도 화면에 보인 증권사 이름을 적어 둬요
    if (!known.clear) { known.seen = any.broker; return a > k || (a === k && (aq >= kq || any.rows.length > known.rows.length)) ? any : known; }
    return a > k ? any : known;
  }
  /**
   * 종목 이름 목록으로 이름·코드를 채워요.
   * 키움 화면의 종목(이름만 읽힘) → 목록에서 코드를 찾고, 영문 앱 목록의 종목(기호만 읽힘) → 목록의 이름을 붙여요. 목록에 없는 기호는 물어봐요
   */
  function nameItems(acc, book) {
    acc.items.forEach(function (it) {
      if (it.type !== '주식' || acc.source === 'any') return;
      if (it.code) {
        var e = book.code(it.code, 'stock');
        if (e) { if (it.name === it.code) it.name = e.name; }
        else if (acc.source === 'shares') { it.sure = false; it.note = it.note || '종목 목록에 없는 기호예요. 기호가 맞는지 확인해 주세요.'; }
        return;
      }
      var es = book.lookup(it.name, 'stock').filter(function (x) { return x.market === 'KR'; });
      if (!es.length) es = book.prefix(it.name, 'stock', 5).filter(function (x) { return x.market === 'KR'; });
      if (es.length === 1) { it.code = es[0].code; it.name = es[0].name; }
      else if (es.length) it.cands = es.slice(0, 5).map(function (x) { return { code: x.code, name: x.name, market: x.market, type: x.type }; });
    });
  }

  function finishShares(pages) {
    var items = [], by = {};
    pages.forEach(function (p) {
      p.rows.forEach(function (r) {
        var old = by[r.code];
        if (old) {
          // 겹치게 찍은 사진의 같은 종목은 한 번만. 수량이 서로 다르면 물어봐요
          if (!same(old.qty, r.qty)) { old.sure = false; old.note = '사진마다 수량이 달라요(' + old.qty + ' · ' + r.qty + '). 맞는지 확인해 주세요.'; }
          return;
        }
        by[r.code] = { type: '주식', code: r.code, name: r.code, qty: r.qty, sure: !!r.sure };
        if (!r.sure) by[r.code].note = '글자가 깨끗하게 읽히지 않았어요. 종목 기호와 수량이 맞으면 넣어 주세요.';
        items.push(by[r.code]);
      });
    });
    return {
      source: 'shares', broker: '해외 증권 앱', label: '보유 종목 목록', number: '', items: items, cash: null, cashSure: false,
      complete: false, totals: {}, pages: pages.length,
      notes: ['이 화면에는 매입금액이 없어서 수량만 넣어요. 평가금액은 시세로 계산하고, 종목을 눌러 매입금액을 넣으면 손익도 나와요.',
        '아래쪽에 가려진 종목은 화면을 조금 올려 한 장 더 캡처해 주세요. 겹친 종목은 한 번만 넣어요.']
    };
  }

  // ---- 가계부의 보유 자산과 맞추기 ---------------------------------------------------------
  var BROKER_WORDS = { kiwoom: ['키움'], 'kiwoom-gold': ['키움'], upbit: ['업비트', 'UPBIT'] };
  var KIND_WORDS = ['ISA', 'IRP', '연금', '투융자', '위탁', '종합', 'CMA', '금현물', '해외', '펀드'];
  /** 계좌 종류를 알려 주는 낱말들(묶음 이름과 견줘요): '중개형ISA' → ['중개형ISA', 'ISA'] */
  function kindWords(acc) {
    if (acc.source === 'shares' || acc.source === 'any') return []; // 기호·수량 목록에는 계좌 이름이 없어요(종목이 겹치는지로만 맞춰요)
    var label = norm(acc.label), w = label ? [label] : [];
    KIND_WORDS.forEach(function (k) { if (label.indexOf(k) >= 0 && w.indexOf(k) < 0) w.push(k); });
    if (acc.source === 'kiwoom-gold' && w.indexOf('금현물') < 0) w.push('금현물');
    if (acc.source === 'upbit') w = ['업비트', 'UPBIT'];
    return w;
  }
  function brokerOf(text) { return MT.Capture.brokerOf ? MT.Capture.brokerOf(text) : ''; }
  function kindsIn(text) { var t = norm(text); return KIND_WORDS.filter(function (k) { return t.indexOf(k) >= 0; }); }
  function findHolding(list, item) {
    if (item.other) return null; // 사용자가 '다른 종목이에요' 라고 한 줄: 다시 고를 때까지 짝짓지 않아요
    var best = null, bestS = 0, second = 0;
    list.forEach(function (h) {
      var s = 0;
      if (item.type === '펀드') s = h.type === '펀드' ? similar(item.name, h.name) : 0;
      else if (item.type === '코인') s = h.type === '코인' && h.code === item.code ? 1 : 0;
      else if (item.type === '금') s = h.type === '금' ? 1 : 0;
      // 종목 기호까지 읽은 것(영문 증권 앱 목록)은 기호가 같을 때만 같은 종목이에요('GOOG' 과 'GOOGL' 은 이름이 비슷해도 다른 종목)
      else if (h.type === '주식') s = item.code ? (h.code === item.code ? 1 : h.code ? 0 : similar(item.name, h.name)) : similar(item.name, h.name);
      if (s > bestS) { second = bestS; bestS = s; best = h; } else if (s > second) second = s;
    });
    return bestS >= 0.8 && bestS - second >= 0.05 ? best : null;
  }
  function newGroupName(acc) {
    if (acc.source === 'any') return (/증권|빗썸|코인원|코빗|업비트/.test(acc.broker) && acc.broker !== '증권 앱' ? acc.broker : acc.mode === 'coin' ? '코인' : '증권 계좌') + (acc.kd && acc.kd !== '위탁' ? ' ' + acc.kd : '');
    if (acc.source === 'shares') return SHARE_GROUP;
    if (acc.source === 'upbit') return '업비트';
    if (acc.source === 'kiwoom-gold') return '금현물(키움)';
    return acc.label ? acc.label.replace(/^중개형\s?/, '') + '(키움)' : '키움증권';
  }
  function same(a, b) { return Math.abs((Number(a) || 0) - (Number(b) || 0)) < 1e-9; }
  /** 같은 계좌에서 조금 더 사거나 판 만큼만 달라졌는지: 수량이 반~두 배 사이이고, 한 주에 산 값도 비슷해요 */
  function akin(h, it) {
    var a = Number(h.qty), b = Number(it.qty), ca = Number(h.cost), cb = Number(it.cost); if (!(a > 0) || !(b > 0)) return false;
    return b / a >= 0.5 && b / a <= 2 && (ca > 0 && cb > 0 ? Math.abs(Math.log(cb / b / (ca / a))) < 0.12 : b / a > 0.8 && b / a < 1.25);
  }

  /**
   * 읽은 계좌들을 지금 보유 자산(holdings)과 맞춰 '무엇을 고치고 무엇을 새로 넣을지' 정합니다.
   * 돌려줌: [{ group, isNew, source, title, rows, missing, notes, confirm, pages: 그 계좌로 본 사진 수 }]
   *  rows: { kind: 'update'|'create'|'same'|'cash'|'hold', id?, type, name, code?, sure, ok, needCode?, note?, before?: {qty,cost}, after: {qty,cost}, save?: 서버에 보낼 값 }
   *        sure: 화면의 숫자로 검산이 맞음(바로 넣어도 됨) · ok: 읽었지만 수량을 검산할 식이 없음(한 번 보고 넣기) · 둘 다 아니면 값을 채워 두고 물어봄
   *  confirm: 넣기 전에 어느 계좌인지 물어볼 것(처음 보는 계좌이거나, 있는 계좌와 겹치지만 그 계좌인지 확실하지 않음(guess))
   *  opts.group: 사용자가 정한 계좌 이름(그 계좌의 종목과 맞춰 다시 정해요)
   *  missing: 그 계좌에 있는데 캡처에는 없는 종목(화면에 다 보였을 때만) — 다 팔았는지 물어볼 것. unseen: 다 보였는지 모르는 화면에서 안 보인 종목
   */
  function plan(holdings, parsed, opts) {
    var list = holdings || [], names = {}, out = [], forced = (opts && opts.group) || '';
    list.forEach(function (h) { if (h.group) names[h.group] = 1; });
    (parsed.accounts || []).forEach(function (acc) {
      if (forced) names[forced] = names[forced] || 0;
      // 1) 어느 계좌(묶음)인지: 종목이 가장 많이 겹치는 묶음, 그다음 이름이 비슷한 묶음
      // 증권사 이름이나 계좌 종류(ISA · 위탁 …)가 다르게 적힌 묶음은 종목이 겹쳐도 다른 계좌예요
      var mine = acc.source === 'any' ? brokerOf(acc.broker) : acc.source === 'upbit' ? '업비트' : acc.source === 'shares' ? '' : '키움증권', myKinds = acc.source === 'any' ? (acc.kd ? [acc.kd] : []) : kindsIn(acc.label), sureAcc = false;
      // 같은 증권사 이름이 적힌 묶음이 둘 이상이면(위탁 · ISA) 증권사 이름만으로는 어느 쪽인지 알 수 없어요
      var kin = mine ? Object.keys(names).filter(function (g) { return names[g] && brokerOf(g) === mine; }) : [], twins = kin.length > 1;
      // 화면에 적힌 계좌 종류가 이름에 있는 묶음이 하나뿐이면(위탁 · ISA 가운데 ISA) 그 묶음이에요
      var ours = acc.source === 'any' && acc.kd ? kin.filter(function (g) { return kindsIn(g).indexOf(acc.kd) >= 0; }) : [];
      var kinds = kindWords(acc), brokers = BROKER_WORDS[acc.source] || (acc.source === 'any' && acc.broker ? [norm(acc.broker), norm(acc.broker.replace(/투자증권$|증권$/, ''))] : []), bestG = '', bestS = 0;
      Object.keys(names).forEach(function (g) {
        var inG = list.filter(function (h) { return h.group === g; }), s = 0, hits = 0, equal = 0, like = 0, ng = norm(g), theirs = brokerOf(g), gk = kindsIn(g);
        if (gk.indexOf('종합') >= 0 || gk.indexOf('투융자') >= 0) gk = gk.concat('위탁');
        if (mine && theirs && mine !== theirs) return;
        if (acc.source !== 'shares' && myKinds.length && gk.length && !gk.some(function (w) { return myKinds.indexOf(w) >= 0; })) return;
        acc.items.forEach(function (it) { var h = findHolding(inG, it); if (h) { s += 3; hits++; if (same(h.qty, it.qty)) equal++; else if (akin(h, it)) like++; } });
        if (kinds.some(function (w) { return ng.indexOf(w) >= 0; })) s += 2;
        if (brokers.some(function (w) { return ng.indexOf(w) >= 0; })) s += 1;
        if (ours.length === 1 && ours[0] === g) s += 2;
        // 기호·수량 목록에는 계좌 이름이 없어서, 종목이 절반 넘게 겹치는 묶음만 같은 계좌로 봐요(다른 계좌에 같은 종목이 하나 있다고 합치지 않게)
        if ((acc.source === 'shares' || acc.source === 'any') && hits * 2 < acc.items.length && !(hits > 0 && brokers.some(function (w) { return w.length >= 2 && ng.indexOf(w) >= 0; }))) s = 0;
        if (s > bestS) {
          bestS = s; bestG = g;
          // 그 계좌가 맞다고 믿을 만한지: 계좌 이름이 맞거나, 겹친 종목이 둘 이상이고 그 절반 넘게 수량까지 같거나, 그 계좌에 있는 종목 전부가 수량까지 같을 때.
          // (종목 한두 개가 겹치는 것만으로는 다른 증권사 계좌일 수 있어요. 그때는 어느 계좌인지 물어보고 넣어요)
          var stocks = inG.filter(function (h) { return h.type !== '현금'; }).length;
          // 증권사 이름이나 계좌 종류가 같다는 것만으로는 부족해요(같은 증권사의 두 번째 계좌). 겹친 종목의 수량이 절반은 그대로이거나, 모두 조금씩만 달라졌을 때 같은 계좌로 봐요
          var near = hits > 0 && (equal * 2 >= hits || equal + like === hits);
          sureAcc = acc.source === 'upbit' || acc.source === 'kiwoom-gold' || (acc.source !== 'any' && acc.source !== 'shares' && near) || (!!mine && mine === theirs && (!twins || ours.length === 1 && ours[0] === g) && hits * 2 >= acc.items.length && near) || (acc.source === 'shares' && g === SHARE_GROUP) ||
            (hits >= 2 && equal * 2 >= hits) || (hits === acc.items.length && equal === hits && stocks === hits);
        }
      });
      // 증권사 이름만 겹친 것(1점)으로는 부족해요 — 같은 증권사의 다른 계좌일 수 있어요
      var found = bestS >= 2, group = forced || (found ? bestG : newGroupName(acc)), twin = false;
      // 새 계좌인데 같은 이름의 계좌가 이미 있어요(같은 증권사의 두 번째 계좌): 그 계좌에 섞지 않고 다른 이름으로 물어봐요
      if (!forced && !found && names[group] && /^(?:any|kiwoom)$/.test(acc.source)) { twin = true; var no = 2; while (names[group + ' ' + no]) no++; group = group + ' ' + no; }
      var isNew = !names[group];
      var inGroup = list.filter(function (h) { return h.group === group; }), used = {}, rows = [];
      acc.items.forEach(function (it, at) {
        var h = findHolding(inGroup.filter(function (x) { return !used[x.id]; }), it), fund = it.type === '펀드'; // 펀드는 수량 대신 평가금액을 넣어요(시세가 없어요)
        var after = { qty: it.qty > 0 && !fund ? it.qty : undefined, cost: it.cost > 0 ? it.cost : undefined };
        if (fund && it.value > 0) after.value = Math.round(it.value);
        // sure: 검산이 맞아 바로 넣어도 되는 줄. ok: 읽기는 했지만 수량을 검산할 식이 화면에 없어 한 번 보고 넣는 줄(어느 화면이든 읽기에서만 따로 나와요)
        var row = { at: at, type: it.type, name: it.name, first: it.first || '', code: it.code || '', unit: it.unit || '', sure: !!it.sure, ok: it.ok === undefined ? !!it.sure : !!it.ok, note: it.note || '', after: after, value: it.value, price: it.price, costApprox: !!it.costApprox, costLoose: !!it.costLoose, soft: !!it.soft };
        if (h) {
          used[h.id] = 1;
          row.id = h.id; row.name = h.name; row.code = h.code;
          row.before = { qty: h.qty, cost: h.cost };
          var patch = { id: h.id };
          if (fund) { row.before.value = h.price > 0 ? h.price : h.cost; if (after.value !== undefined && !same(after.value, row.before.value)) patch.value = after.value; }
          if (after.qty !== undefined && !same(after.qty, h.qty)) patch.qty = after.qty;
          // 어림한 매입금액은 수량이 바뀌었거나 아직 매입금액이 없을 때만 써요(정확한 값을 어림값으로 덮지 않게)
          var costOk = after.cost !== undefined && (!it.costApprox || patch.qty !== undefined || !(h.cost > 0));
          if (costOk && !same(after.cost, h.cost)) patch.cost = after.cost;
          if (!costOk) row.after.cost = h.cost;
          if (after.qty === undefined) row.after.qty = h.qty;
          if (fund && after.value === undefined) row.after.value = row.before.value;
          row.kind = patch.qty !== undefined || patch.cost !== undefined || patch.value !== undefined ? 'update' : 'same';
          row.save = patch;
          if (row.kind === 'same') { row.sure = true; row.ok = true; }
        } else {
          row.kind = 'create';
          row.needCode = (it.type === '주식' || it.type === '코인') && !it.code; // 기호까지 읽었으면 이름으로 코드를 찾지 않아요
          row.cut = !!it.cut;
          if (it.cands) row.cands = it.cands;
          if (fund ? !(it.value > 0) : !(it.qty > 0)) { row.kind = 'hold'; row.sure = false; row.ok = false; row.note = it.note || (acc.source === 'any' ? '' : '수량이 이 화면에 없어요. 매입가·보유수량 칸이 보이는 화면을 캡처해 주세요.'); }
          row.save = { group: group, type: it.type, name: it.name, code: it.code || '', qty: it.qty, unit: it.unit || '', cost: it.cost || 0 };
          if (fund) { row.save.qty = 1; row.save.value = after.value; }
        }
        rows.push(row);
      });
      if (acc.cash !== null && acc.cash !== undefined) {
        var c = inGroup.filter(function (h) { return h.type === '현금'; })[0];
        var cr = { at: -1, type: '현금', name: c ? c.name : (acc.source === 'upbit' ? '원화' : '예수금'), sure: !!acc.cashSure, ok: !!acc.cashSure || acc.source === 'any', after: { qty: acc.cash }, note: '' };
        if (c) { cr.id = c.id; cr.before = { qty: c.qty }; cr.kind = same(c.qty, acc.cash) ? 'same' : 'cash'; cr.save = { id: c.id, qty: acc.cash }; if (cr.kind === 'same') { cr.sure = true; cr.ok = true; } }
        else if (acc.cash > 0) { cr.kind = 'cash'; cr.save = { group: group, type: '현금', name: cr.name, qty: acc.cash }; }
        if (cr.kind) rows.push(cr);
      }
      var missing = acc.complete ? inGroup.filter(function (h) { return !used[h.id] && h.type !== '현금' && (h.type === '주식' || h.type === '코인' || h.type === '금'); }).map(function (h) { return { id: h.id, name: h.name }; }) : [];
      // 금현물 화면은 금만 보여서, 같은 묶음의 다른 종목을 '없어졌다'고 하지 않아요
      if (acc.source === 'kiwoom-gold') missing = [];
      // 다 보였는지 알 수 없는 화면(휴대폰이 자리로 읽은 처음 보는 화면)에서 안 보인 종목. 판 것일 수도, 더 내려야 보이는 것일 수도 있어서 따로 돌려줘요
      var unseen = acc.asks && !acc.complete ? inGroup.filter(function (h) { return !used[h.id] && (h.type === '주식' || h.type === '코인') && (acc.cutoff || []).indexOf(h.name) < 0; }).map(function (h) { return { id: h.id, name: h.name }; }) : [];
      out.push({
        // 어느 화면이든 읽기로 처음 만드는 묶음은 계좌 이름을 화면에서 알 수 없어요. 넣기 전에 이름을 정하게 한 번 물어봐요(confirm)
        // 있는 계좌와 종목이 겹치지만 그 계좌인지 확실하지 않을 때도 물어봐요(guess: 그럴듯한 계좌 이름을 채워 둠)
        group: group, isNew: isNew, source: acc.source, complete: !!acc.complete, confirm: !forced && ((acc.source === 'any' && isNew) || twin || (found && !sureAcc)), guess: !forced && found && !sureAcc, account: acc, pages: acc.pages || 1,
        title: acc.broker + (acc.label && acc.label !== acc.broker ? ' ' + acc.label : '') + (acc.number ? ' ' + acc.number : ''),
        rows: rows, missing: missing, unseen: unseen, notes: acc.notes || []
      });
    });
    return out;
  }

  MT.Capture = { parse: parse, plan: plan, similar: similar, norm: norm, shareRows: shareRows, linesOf: linesOf, SHARE_GROUP: SHARE_GROUP, PART_LINE: PART };
})(MT);

;
/*
 * 실시간 가계부 — 표 전체를 한꺼번에 맞추기(자산 캡처)
 * 수량에 '주'가 안 붙고 한 주 값도 안 보이는 화면은 종목 하나만 봐서는 어느 숫자가 수량인지 알 수 없어요.
 * 그런데 같은 화면의 종목들은 숫자 자리가 모두 같아요. 그래서 '몇 번째 숫자가 평가금액·매입금액·손익·수익률·수량인가'를
 * 모든 종목에 똑같이 맞는 하나로 정하고, 그 자리에 어긋나는 줄은 '틀리게 읽힌 줄'로 봐요.
 *   · 돈 식: 평가금액 − 매입금액 = 손익, 손익 ÷ 매입금액 = 수익률
 *   · 수량 식: 수량 × 현재가 = 평가금액, 수량 × 매입단가 = 매입금액. 한 주 값이 화면에 없으면 '평가금액 ÷ 수량'이 국내 주식의 호가 단위에 딱 맞는지
 * reader.js 가 불러 써요. 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  var NONE = -1;
  var P10 = []; // 소수점 아래 자릿수마다의 한 칸 크기(1, 0.1, 0.01 …). 아주 많이 불려서 미리 만들어 둬요
  for (var p10 = 0; p10 <= 20; p10++) P10.push(Math.pow(10, -p10));
  function ulp(t) { return P10[t.dec || 0]; }

  // ---- 호가 단위 -------------------------------------------------------------------
  /** 국내 주식(etf=false)·ETF·ETN(etf=true)의 호가 단위. 실제 종가 전부로 확인했어요(2026-12) */
  function tickOf(price, etf) { return etf ? (price < 2000 ? 1 : 5) : price < 2000 ? 1 : price < 5000 ? 5 : price < 20000 ? 10 : price < 50000 ? 50 : price < 200000 ? 100 : price < 500000 ? 500 : 1000; }
  /** 평가금액 ÷ 수량이 호가 단위에 딱 맞는지. 국내 종목이 아니거나 볼 수 없으면 null */
  function tickFit(e, value, qty) {
    if (!e || e.market !== 'KR' || !(value > 0) || !(qty > 0) || Math.abs(qty - Math.round(qty)) > 1e-9) return null;
    var u = value / qty, t = tickOf(u, e.kind !== 'ks');
    return Math.abs(Math.round(u / t) * t * qty - value) <= 1;
  }
  /** 현재가로 볼 수 있는 값인지: 국내 종목의 현재가는 늘 호가 단위에 맞아요(매입단가는 여러 번 사면 안 맞아요). 볼 수 없으면 null */
  function onTick(e, price) { if (!e || e.market !== 'KR' || !(price > 0)) return null; var t = tickOf(price, e.kind !== 'ks'); return Math.abs(Math.round(price / t) * t - price) < 1e-6; }
  /** 수량의 숫자 하나가 틀리게 읽혔다고 치고(12 → 10, 14…) 그 값도 호가 단위와 시세(lo~hi)에 맞으면, 이 화면만으로는 어느 쪽이 맞는지 가릴 수 없어요 */
  function lookalike(e, value, qty, lo, hi) {
    var s = String(Math.round(qty)), i, d;
    for (i = 0; i < s.length; i++) {
      for (d = 0; d <= 9; d++) {
        if (String(d) === s.charAt(i) || (i === 0 && d === 0)) continue;
        var q = Number(s.slice(0, i) + d + s.slice(i + 1)), u = value / q;
        if (u >= lo && u <= hi && tickFit(e, value, q) !== false) return true;
      }
    }
    return false;
  }

  // ---- 한 줄의 돈 식 ----------------------------------------------------------------
  /**
   * 자리(v 평가금액 · c 매입금액 · g 손익 · r 수익률)를 정했을 때 그 줄의 돈 식이 맞는지.
   * 돌려줌: { ok, eq: 맞은 식(빈틈없이 1, 봐주고 맞으면 0.7), V, C, G, rBad: 금액 셋은 딱 맞는데 수익률만 안 맞는지,
   *          two: 부호가 없는 손익이라 이익으로 봐도 손해로 봐도 맞는데 매입금액은 화면에 없어 달라지는지(수익률이 0에 가까운 종목) }
   */
  function moneyRow(t, v, c, g, r, signed) {
    var V = v >= 0 ? t[v].n : undefined, C = c >= 0 ? t[c].n : undefined, G = g >= 0 ? t[g].n : undefined, R = r >= 0 ? t[r].n : undefined, best = null;
    // signed: 같은 표의 다른 줄에 '-'가 적혀 있으면, 부호 없이 적힌 줄은 이익이에요
    var sg = g >= 0 && t[g].sign ? t[g].sign : r >= 0 && t[r].sign ? t[r].sign : signed ? '+' : '';
    (sg ? [sg === '-' ? -1 : 1] : [1, -1]).forEach(function (s) {
      var v1 = V, c1 = C, g1 = G === undefined ? undefined : s * G, r1 = R === undefined ? undefined : s * R, e = 0, rBad = false, d = Infinity;
      if (v1 !== undefined && c1 !== undefined && g1 !== undefined) {
        d = Math.abs(v1 - c1 - g1);
        // 손익이 몇 원뿐이면 반올림을 봐주지 않아요(현재가와 평가금액이 같은 1주에서 수량 '1'을 손익 1원으로 보지 않게)
        if (!feeOk(v1 - c1 - g1, 2, c1, g1) || (g1 !== 0 && Math.abs(g1) < 5 && d > 0)) return;
        e += d <= 2 ? 1 : 0.7;
      }
      if (c1 === undefined && v1 !== undefined && g1 !== undefined) c1 = v1 - g1;
      if (v1 === undefined && c1 !== undefined && g1 !== undefined) v1 = c1 + g1;
      if (g1 === undefined && v1 !== undefined && c1 !== undefined) g1 = v1 - c1;
      if (!(c1 > 0) || !(v1 > 0) || Math.abs(g1) > 1000 * c1) return; // 천 배 넘는 이익은 없어요('1'을 매입금액 1원으로 본 것)
      if (r1 !== undefined) {
        var want = 100 * g1 / c1, tight = Math.max(0.6 * ulp(t[r]), 0.012) + 100 / c1;
        // 손익이 화면에 없어 계산한 값이면 수수료·세금만큼, 매입금액을 '평가금액 − 손익'으로 구했으면 그 차이만큼 더 봐줘요(그렇게 구한 매입금액은 수수료만큼 커서, 다시 계산한 수익률은 늘 0에 더 가까워요)
        var tol = tight + (G === undefined && want > r1 ? 0.35 : C === undefined && Math.abs(want) < Math.abs(r1) ? Math.abs(r1) * 0.005 : 0), off = Math.abs(want - r1);
        // 평가금액 − 매입금액 = 손익이 화면의 숫자 셋으로 딱 맞으면 금액은 맞게 읽힌 거예요. 수익률만 틀리게 읽힌 줄로 봐요
        if (off > tol) { if (d > 2) return; rBad = true; }
        else e += off <= tight ? 1 : 0.7;
      }
      var now = { ok: e > 0, eq: e, V: v1, C: c1, G: g1, rBad: rBad };
      if (best && C === undefined && Math.abs(best.C - c1) > 0.002 * c1) best.two = now.two = true;
      if (!best || e > best.eq) best = now;
    });
    return best || { ok: false, eq: 0 };
  }

  /**
   * 평가금액 − 매입금액 − 손익(d)이 이만큼 남아도 되는지. 손익에서 수수료·세금을 미리 뺀 앱이 있어 매입금액의 0.5%까지는 봐줘요.
   * 빠지는 돈이라 한쪽으로만이에요: 적힌 손익이 '평가금액 − 매입금액'보다 크면 숫자 하나가 틀리게 읽혔거나 이익과 손해를 뒤바꿔 본 거예요(매입 수수료쯤인 0.02%까지만 봐줌).
   * 손익(g)이 있으면: 어긋난 폭이 손익의 두 배를 넘을 때는 손익이 아니라 순번이나 오늘 등락 같은 딴 숫자예요
   */
  function feeOk(d, tight, cost, g) { return d <= tight + 0.005 * cost && d >= -tight - 0.0002 * cost && (g === undefined || Math.abs(d) <= tight || Math.abs(g) >= Math.max(1e-4 * cost, Math.abs(d) / 2)); }

  /** 화면에 없어 손익으로 구한 매입금액·평가금액(total)이 수량 × 단가와 같은지. 손익에서 수수료를 미리 뺀 앱이면 '평가금액 − 손익'은 그만큼 크고(side 1), '매입금액 + 손익'은 그만큼 작아요(side -1) */
  function sameSum(q, u, total, side) { return total > 0 && feeOk(side * (total - q.n * u.n), q.n * ulp(u) + 1, total); }

  /**
   * 코인은 수량과 단가를 바꿔 봐도 곱이 같아요('150만 개 × 0.0265원' = '0.0265개 × 150만 원'). 목록의 어림값(about)에 가까운 쪽이 단가예요.
   * p: 이렇게 봤을 때의 한 개 값, q: 뒤바꿔 봤을 때의 한 개 값. 어림값은 몇 달 지난 값일 수 있어 몇 배쯤은 달라도 봐줘요.
   * 돌려줌: 5 이상이면 이쪽이 분명하고, -5 이하이면 뒤바뀐 쪽이 분명해요(그 사이는 가릴 수 없음)
   */
  function leaning(p, q, about) {
    if (!(about > 0 && p > 0 && q > 0)) return 0;
    var a = Math.log(p / about), b = Math.log(q / about);
    return (b * b - a * a) / 2;
  }

  // ---- 표 맞추기 -------------------------------------------------------------------
  function hintBonus(T, j, want) {
    if (j === NONE) return 0;
    var same = 0, other = 0;
    T.forEach(function (t) { var h = t[j].hint; if (h === want) same++; else if (h) other++; });
    return same > other ? 0.2 : other > same ? -0.2 : 0;
  }
  /** 몇 줄이 맞아야 그 자리로 보는지: 두 줄까지는 모두, 그 뒤로는 다섯에 하나(적어도 하나)는 틀리게 읽혔어도 괜찮아요 */
  function needOf(n) { return n <= 2 ? n : n - Math.max(1, Math.floor(n * 0.2)); }
  /**
   * rows: 종목마다의 숫자들 [{ n, sign, pct, unit, dec, hint }…]
   * at(k): 그 줄의 종목 정보 { refs: [시세…], e: 종목(호가를 볼 수 있을 때), about: 코인의 어림값 }
   * 돌려줌: null 또는 { m: 칸 수, n: 칸 수가 같은 줄 수, okRows: 돈 식이 맞은 줄 수, qRows: 수량까지 맞은 줄 수, amb: 수량 자리가 갈리는지, ones: 확인된 수량이 모두 1인지, sc: 점수,
   *   rows: [줄마다 null 또는 { qty, cost, value, price, avg, how: 수량을 무엇으로 확인했는지('prod' 단가와 곱해서 · 'tick' 호가 단위로 · 'ref' 시세와 비슷해서 · 'calc' 화면에 없어 계산 · ''),
   *           bad: 다른 줄에서는 맞는 식이 이 줄에서만 안 맞는지, vRead: 평가금액이 화면에 있는지, usd }] }
   */
  function fit(rows, at) {
    var cntBy = {}, m = 0, i;
    rows.forEach(function (t) { cntBy[t.length] = (cntBy[t.length] || 0) + 1; });
    Object.keys(cntBy).forEach(function (k) { k = +k; if (k >= 2 && k <= 10 && (!m || cntBy[k] > cntBy[m] || (cntBy[k] === cntBy[m] && k > m))) m = k; });
    if (!m) return null;
    var idx = [], T = [];
    rows.forEach(function (t, k) { if (t.length === m) { idx.push(k); T.push(t); } });
    var n = T.length, need = needOf(n), nums = [], pcts = [], noPct = !T.some(function (t) { return t.some(function (x) { return x.pct; }); });
    var info = idx.map(function (k) { return at(k) || { refs: [] }; });
    for (i = 0; i < m; i++) {
      var pc = 0, frac = 0;
      T.forEach(function (t) { if (t[i].pct) pc++; else if (t[i].dec > 0 && t[i].dec <= 2 && t[i].n < 1000) frac++; });
      // '%' 가 한두 줄에서 안 읽혔어도 수익률 칸이에요. 화면에 '%' 가 아예 없으면 소수점이 있는 작은 숫자 칸을 수익률로 봐요
      if (pc && pc + frac === n) pcts.push(i); else if (!pc) { nums.push(i); if (noPct && frac === n) pcts.push(i); }
    }
    function minus(g, r) { return T.some(function (t) { return (g !== NONE && t[g].sign === '-') || (r !== NONE && t[r].sign === '-'); }); }
    // '53주'처럼 수량 단위가 붙은 칸은 금액도 단가도 아니에요
    // 코인 수량처럼 소수점 아래로 다섯 자리 넘게 적힌 칸도요(1보다 작으면 한 개 값일 수 있어 빼지 않아요)
    function cash(j) { return T.filter(function (t) { return t[j].unit === 'qty' || (blind && t[j].dec >= 5 && t[j].n >= 1); }).length * 2 < n; }
    function plus(j) { return cash(j) && T.filter(function (t) { return !t[j].sign && t[j].n > 0; }).length >= need; }
    // 국내 주식은 적어도 한 주를 가지니, 평가금액이 한 주 값보다 훨씬 작을 수 없어요
    function under(k, V) { var rf = info[k].refs; return !!info[k].e && rf.length > 0 && V < 0.4 * Math.min.apply(null, rf); }
    // 코인은 기준가도 호가 단위도 몰라서, 수량 × 단가 = 금액에서 수량과 단가를 바꿔 봐도 똑같이 맞아요. 그래서 목록의 어림값으로, 그걸로 못 가리면 칸 이름·기호·소수 자릿수·매입단가 칸으로 어느 쪽이 수량인지 가려요
    var blind = info.every(function (x) { return !x.refs.length && !x.e; });
    function most(j, ok) { return T.filter(function (t) { return ok(t[j]); }).length * 2 > n; }
    /** q 가 수량이고 u 가 단가인 것 같으면 1, 거꾸로면 -1, 가릴 수 없으면 0 */
    function facing(M, q, u, free) {
      var L = 0;
      T.forEach(function (t, k) { if (M.per[k].ok) L += Math.max(-8, Math.min(8, leaning(t[u].n, t[q].n, info[k].about))); });
      if (Math.abs(L) >= 5) return L > 0 ? 1 : -1;
      function named(j, hs) { return most(j, function (x) { return x.hint && hs.indexOf(x.hint) >= 0; }); }
      function deep(j) { return T.some(function (t) { return t[j].dec >= 7 || (t[j].dec >= 5 && t[j].n >= 1); }); }
      function sided(z, w) { // z 가 수량이면 매입단가 칸도 맞아야 해요
        return Math.max.apply(null, [0].concat(free.filter(function (j) { return j !== z && j !== w && cash(j); }).map(function (j) { return T.filter(function (t, k) { return M.per[k].ok && !t[j].sign && isC(M, t[z], t[j], M.per[k]); }).length; })));
      }
      function sum(z, w) { return 4 * most(z, function (x) { return !!x.sym || x.unit === 'qty'; }) + 4 * named(z, 'Q') + 4 * named(w, 'PA') + 2 * (deep(z) && !deep(w)); }
      var one = sum(q, u), two = sum(u, q);
      if (one === two) { one = sided(q, u); two = sided(u, q); if (Math.max(one, two) < Math.min(2, n)) return 0; }
      return one > two ? 1 : one < two ? -1 : 0;
    }
    function qtyLike(j) { return T.filter(function (t) { var x = t[j]; return !x.sign && x.n > 0 && x.unit !== 'krw' && x.unit !== 'usd' && x.hint !== 'x'; }).length >= need; }
    var vs = nums.filter(plus).concat([NONE]), gs = nums.filter(cash).concat([NONE]), rs = pcts.concat([NONE]), money = [], best = null, tried = [];
    vs.forEach(function (v) { vs.forEach(function (c) {
      if (c === v) return;
      gs.forEach(function (g) {
        if (g !== NONE && (g === v || g === c)) return;
        rs.forEach(function (r) {
          if (r !== NONE && (r === v || r === c || r === g)) return;
          if ((v !== NONE) + (c !== NONE) + (g !== NONE) + (r !== NONE) < 3) return;
          var okRows = 0, eq = 0, rr = 0, small = 0, sgn = minus(g, r), per = T.map(function (t, k) { var x = moneyRow(t, v, c, g, r, sgn); if (x.ok && under(k, x.V)) x = { ok: false, eq: 0 }; if (x.ok) { okRows++; eq += x.eq; if (!x.rBad) rr++; if (Math.abs(x.G) < x.C) small++; } return x; });
          // 수익률로 본 칸이 절반도 안 맞으면 수익률이 아니라 딴 퍼센트(비중·오늘 등락률)예요
          if (okRows < need || (r !== NONE && rr * 2 < okRows)) return;
          // 모두 이익이고 부호도 수익률도 없으면 '매입금액 + 손익 = 평가금액'에서 둘을 바꿔도 똑같이 맞아요. 두 배 넘게 오른 일은 드무니 큰 쪽을 매입금액으로 봐요. 그래도 가릴 수 없으면 앞 칸을 평가금액으로(대개 그 순서로 적혀요)
          var prior = (c !== NONE && g !== NONE && small * 2 > okRows ? 0.2 : 0) + (v !== NONE && c !== NONE && v < c ? 0.02 : 0);
          money.push({ v: v, c: c, g: g, r: r, okRows: okRows, eq: eq / okRows, sum: eq, per: per, bonus: prior + hintBonus(T, v, 'V') + hintBonus(T, c, 'C') + hintBonus(T, g, 'G') });
        });
      });
    }); });
    // 맞은 식이 (모든 줄을 합쳐) 가장 많은 쪽. '맞는 줄 수'로 고르면, 숫자 하나가 틀리게 읽혔을 때 그 칸을 빼놓거나 매입·평가를 뒤집어 모든 줄을 느슨하게 맞춘 풀이가 이겨요
    money.sort(function (a, b) { return (b.sum + b.bonus - a.sum - a.bonus) || (b.okRows - a.okRows); });
    if (money.length) money = money.filter(function (x) { return x.okRows === money[0].okRows && x.eq + x.bonus >= money[0].eq + money[0].bonus - 0.6; }).slice(0, 30);
    money.forEach(function (M) {
      var free = nums.filter(function (j) { return j !== M.v && j !== M.c && j !== M.g && j !== M.r; });
      free.filter(qtyLike).concat([NONE]).forEach(function (q) { keep(q === NONE ? { q: NONE, p: NONE, a: NONE, M: M, st: T.map(function () { return ''; }), qRows: 0, ev: 0 } : withQty(M, q, free)); });
    });
    byUnit();
    if (!best) return null;
    // 금액 칸의 숫자 하나가 틀리게 읽히면 '모든 줄이 맞는' 풀이는 그 칸을 아예 빼놓은 쪽이에요(매입금액 칸을 두고 평가금액 − 손익으로 계산).
    // 남은 칸을 그 자리에 넣어 봐서 줄의 절반 넘게 맞으면 그 뜻이 맞는 칸이에요: 맞는 줄은 화면에 적힌 값을 그대로 쓰고, 안 맞는 줄은 틀리게 읽힌 숫자가 있는 줄로 봐요(수익률 칸도 마찬가지)
    var more = null;
    if (best.M.v !== NONE || best.M.c !== NONE) ['v', 'c', 'g', 'r'].forEach(function (role) {
      if (best.M[role] !== NONE) return;
      (role === 'r' ? pcts : nums).forEach(function (j) {
        if ([best.q, best.p, best.a, best.M.v, best.M.c, best.M.g, best.M.r].indexOf(j) >= 0) return;
        var z = { v: best.M.v, c: best.M.c, g: best.M.g, r: best.M.r }, hit = 0, sharp = 0;
        z[role] = j;
        var per = T.map(function (t, k) {
          var x = best.M.per[k].ok && !((role === 'v' || role === 'c') && t[j].sign) ? moneyRow(t, z.v, z.c, z.g, z.r, minus(z.g, z.r)) : { ok: false };
          if (x.ok && !(role === 'r' && x.rBad)) { hit++; if (Math.abs(x.V - x.C - x.G) <= 2) sharp++; }
          return x;
        });
        if (hit * 2 >= best.M.okRows && (sharp > 0 || hit > 1) && (!more || hit > more.hit)) more = { per: per, hit: hit, role: role };
      });
    });
    // 점수가 같은데 매입금액으로 본 칸만 다른 풀이가 또 있으면(부호도 수익률도 없는 화면), 어느 숫자가 매입금액인지 이 화면만으로는 알 수 없어요
    // 수익률로 쓰지 못한 퍼센트 칸이 '손익 ÷ 평가금액'과 맞으면, 평가금액으로 본 쪽이 사실은 매입금액이에요
    var turned = !!best.turned || !!best.doubt || (best.M.r === NONE && best.M.v !== NONE && pcts.some(function (j) {
      var c = 0, v = 0;
      T.forEach(function (t, k) { var x = best.M.per[k]; if (!x.ok) return; if (Math.abs(100 * Math.abs(x.G) / x.C - t[j].n) <= 0.012 + 100 / x.C) c++; else if (Math.abs(100 * Math.abs(x.G) / x.V - t[j].n) <= 0.012 + 100 / x.V) v++; });
      return v > c;
    }));
    var costTie = turned || best.M.c !== NONE && tried.some(function (z) {
      return z !== best && z.q === best.q && best.sc - z.sc < (n > 1 ? 0.1 : 0.3) && T.some(function (t, k) { var x = best.M.per[k], y = z.M.per[k]; return x.ok && y.ok && Math.abs(x.C - y.C) > 2 + 0.005 * x.C; });
    });
    // 매입금액 칸은 없고 매입단가 칸이 있는 표: '평가금액 − 손익'은 손익에서 수수료를 미리 뺀 앱이면 그만큼 커서, 수량 × 매입단가로 정해요.
    // 수수료 때문이면 수익률은 '손익 ÷ (수량 × 매입단가)'와 맞아요. 안 맞으면 숫자 하나가 틀리게 읽힌 거예요. 수익률이 0에 가깝거나 없어서 못 가리면 표의 다른 줄도 그런지(extra)를 봐요
    var byAvg = best.M.c === NONE && !(more && more.role === 'c') && best.a !== NONE && best.q !== NONE, extra = 0, exact = 0;
    function rateIs(t, g, c) { var r = best.M.r; return r === NONE || Math.abs(100 * Math.abs(g) / c - t[r].n) <= Math.max(0.6 * ulp(t[r]), 0.012) + 100 / c; }
    function over(t, c) { return c - t[best.q].n * t[best.a].n > t[best.q].n * ulp(t[best.a]) + 1; }
    if (byAvg) T.forEach(function (t, k) { var x = best.M.per[k]; if (!x.ok || x.two || !best.st[k] || best.st[k] === 'bad' || best.st[k] === 'no') return; if (over(t, x.C)) extra++; else exact++; });
    var out = [];
    T.forEach(function (t, k) {
      var x = best.M.per[k], st = best.st[k], has = best.q !== NONE || best.calc, odd = !!more && x.ok && !more.per[k].ok;
      if (more && more.per[k].ok) x = more.per[k];
      var cost = x.C, two = !!x.two, qa = byAvg && x.ok && st !== 'bad' && !t[best.q].sign ? t[best.q].n * t[best.a].n : 0;
      if (qa > 0) {
        // 부호 없는 손익이 0에 가까워 이익인지 손해인지 모르던 줄은 매입단가가 알려 줘요
        if (two && !sameSum(t[best.q], t[best.a], cost, 1)) cost = 2 * x.V - cost;
        if (!sameSum(t[best.q], t[best.a], cost, 1)) cost = x.C;
        else {
          two = false;
          if (over(t, cost)) { if (rateIs(t, x.G, qa) && (n < 2 || extra > exact || (best.M.r !== NONE && !rateIs(t, x.G, cost)))) cost = qa; else odd = true; }
        }
      }
      out[idx[k]] = !x.ok ? { bad: true, qty: best.q !== NONE && !t[best.q].sign ? t[best.q].n : undefined, usd: usdOf(t) } : {
        qty: best.calc ? x.Q : has ? t[best.q].n : undefined, cost: cost, value: x.V, price: best.p !== NONE ? t[best.p].n : undefined, avg: best.a !== NONE ? t[best.a].n : undefined,
        how: st === 'bad' || st === 'no' ? '' : st, bad: st === 'bad' || (has && st === 'no'), vRead: best.M.v !== NONE || (!!more && more.role === 'v'), cRead: best.M.c !== NONE || (!!more && more.role === 'c' && !odd), usd: usdOf(t), swap: !!x.swap || two || costTie, loose: odd
      };
    });
    // 수량이 1이면 식이 저절로 맞아요(1 × 현재가 = 현재가). 확인된 수량이 모두 1이면, 순번 같은 숫자가 1인 관심 종목 목록과 가릴 수 없어요('1주'라고 적혔거나 칸 이름이 수량이면 괜찮아요)
    var ones = best.q !== NONE && T.every(function (t, k) { var s = best.st[k], x = t[best.q]; return !s || s === 'bad' || s === 'no' || best.M.per[k].still || (x.n === 1 && x.unit !== 'qty' && x.hint !== 'Q'); });
    if (n >= 2 && best.q !== NONE) rows.forEach(function (t, k) { if (t.length === m - 1 || t.length === m + 1) { var x = loose(t, at(k) || { refs: [] }); if (x) out[k] = x; } });
    return { m: m, n: n, okRows: best.M.okRows, qRows: best.qRows, hasQ: best.q !== NONE || !!best.calc, amb: !!best.amb, ones: ones, calc: !!best.calc, sc: best.sc, rows: out };

    /** 숫자 하나가 안 읽혔거나(m-1개) 딴 숫자가 하나 끼어든(m+1개) 줄: 빈자리를 옮겨 가며 표의 뜻에 맞는 자리를 찾아요. 찾아도 늘 물어봐요(loose) */
    function loose(t, inf) {
      var found = null, tie = false, j, M = best.M, hole = t.length < m;
      for (j = 0; j <= (hole ? m - 1 : m); j++) {
        var u = hole ? t.slice(0, j).concat([null], t.slice(j)) : t.slice(0, j).concat(t.slice(j + 1));
        var pos = function (z) { return z !== NONE && u[z] ? z : NONE; }, known = [M.v, M.c, M.g, M.r].map(pos);
        if (M.v === NONE && M.c === NONE) continue; // 금액이 없는 표는 빈자리를 채울 수 없어요
        if (known.filter(function (z) { return z !== NONE; }).length < (hole ? 2 : 3) || (known[0] === NONE && known[1] === NONE)) continue;
        if ((M.r !== NONE && u[M.r] && !u[M.r].pct && t.some(function (z) { return z.pct; })) || [M.v, M.c, M.g, best.q].some(function (z) { return z !== NONE && u[z] && u[z].pct; })) continue;
        var x = moneyRow(u, known[0], known[1], known[2], known[3], minus(M.g, M.r)), Q = u[best.q], ev = 0;
        if (!x.ok || x.rBad) continue;
        if (Q) {
          if (Q.sign || !(Q.n > 0)) continue;
          var one = x.V / Q.n;
          if (inf.refs.length && !inf.refs.some(function (z) { return one >= z * 0.62 && one <= z * 1.6; })) continue;
          if (best.p !== NONE && u[best.p]) { if (!prod(Q, u[best.p], x.V, 0.003)) continue; ev++; }
          if (best.a !== NONE && u[best.a]) { if (!prod(Q, u[best.a], x.C, 0.005)) continue; ev++; }
        }
        var s = x.eq + ev + (Q ? 0.5 : 0), r = { qty: Q ? Q.n : undefined, cost: x.C, value: x.V, price: best.p !== NONE && u[best.p] ? u[best.p].n : undefined, avg: best.a !== NONE && u[best.a] ? u[best.a].n : undefined, how: '', loose: true, vRead: known[0] !== NONE, cRead: known[1] !== NONE, usd: usdOf(t), s: s };
        if (!found || s > found.s + 1e-9) { found = r; tie = false; } else if (Math.abs(s - found.s) <= 1e-9 && (r.qty !== found.qty || Math.abs(r.cost - found.cost) > 1)) tie = true;
      }
      return found && !tie ? found : null;
    }
    function usdOf(t) { return t.some(function (z) { return z.unit === 'usd'; }); }
    function nearRef(k, u, lo, hi) { var rf = info[k].refs; return !rf.length ? null : rf.some(function (z) { return u >= z * lo && u <= z * hi; }); }
    /** 수량 자리를 q 로 봤을 때: 남은 칸에서 현재가·매입단가 자리를 찾고, 줄마다 수량이 맞는지 봐요 */
    function withQty(M, q, free) {
      var p = NONE, a = NONE, bp = 0, ba = 0, relP = {}, relA = {};
      free.forEach(function (j) {
        relP[j] = 0; relA[j] = 0;
        if (j === q || !cash(j)) return;
        T.forEach(function (t, k) { if (!M.per[k].ok || t[j].sign) return; if (isV(M, t[q], t[j], M.per[k])) relP[j]++; if (isC(M, t[q], t[j], M.per[k])) relA[j]++; });
      });
      // 같은 줄 수가 맞으면 칸 이름이 맞는 쪽, 그다음 빈틈없이 견줄 수 있는 쪽(화면에 그 금액이 있는 쪽)
      free.forEach(function (j) { if (j === q) return; var s = relP[j] + 0.3 * (hintBonus(T, j, 'P') > 0); if (relP[j] >= Math.min(need, 2) && s > bp) { bp = s; p = j; } });
      free.forEach(function (j) { if (j === q || j === p) return; var s = relA[j] + 0.3 * (hintBonus(T, j, 'A') > 0); if (relA[j] >= Math.min(need, 2) && s > ba) { ba = s; a = j; } });
      var ev = 0, qRows = 0, st = T.map(function (t, k) {
        var x = M.per[k];
        if (!x.ok) return '';
        if (t[q].sign || !(t[q].n > 0)) return 'bad';
        var okP = p !== NONE && isV(M, t[q], t[p], x), okA = a !== NONE && isC(M, t[q], t[a], x);
        var u = x.V / t[q].n, near = nearRef(k, u, 0.62, 1.6);
        if ((p !== NONE && !okP) || (a !== NONE && !okA)) return 'bad';
        if (okP || okA) {
          if (near === false) return 'bad';
          ev += 1.4; qRows++;
          // 화면에 있는 금액과 빈틈없이 맞으면 확실해요. 계산해 낸 금액과 비슷하기만 하면, 숫자 하나가 다른 수량도 맞는지 봐요
          if ((okP && M.v !== NONE) || (okA && M.c !== NONE)) return 'prod';
          return digits(t[q].n).some(function (z) { var Z = { n: z }; return (!okP || isV(M, Z, t[p], x)) && (!okA || isC(M, Z, t[a], x)); }) ? 'unit' : 'prod';
        }
        var tick = M.v !== NONE && info[k].e ? tickFit(info[k].e, x.V, t[q].n) : null;
        if (near === false || tick === false) return 'no';
        if (tick) { ev += near ? 1 : 0.6; qRows++; return 'tick'; }
        if (near) { ev += 0.6; qRows++; return 'ref'; }
        return 'no';
      });
      if (qRows < Math.min(need, M.okRows)) return null;
      var face = blind ? facing(M, q, p !== NONE ? p : a, free) : 1;
      if (face < 0) return null;
      // 국내 종목의 평가금액 ÷ 수량은 늘 호가 단위에 맞아요. 평가금액으로 본 칸보다 매입금액 쪽이 더 많이 맞으면 둘을 뒤바꿔 본 거예요
      // 숫자 셋이 딱 맞지 않는 줄은 틀리게 읽힌 숫자가 있을 수 있어서 점수에는 넣지 않고, 매입금액 쪽만 맞으면(odd) 어느 쪽이 매입인지 물어보게만 해요
      var tv = 0, tc = 0, odd = 0;
      if (M.v !== NONE) T.forEach(function (t, k) {
        var x = M.per[k], e = info[k].e;
        if (!x.ok || !e) return;
        var fv = tickFit(e, x.V, t[q].n), fc = tickFit(e, x.C, t[q].n);
        if (Math.abs(x.V - x.C - x.G) > 2) { if (fc && fv === false) odd++; return; }
        if (fv) tv++;
        if (fc) tc++;
      });
      return { q: q, p: p, a: a, M: M, st: st, qRows: qRows, amb: !face, turned: tc > tv, doubt: tc + odd > tv, ev: ev / n + 0.25 * ((p !== NONE) + (a !== NONE)) + hintBonus(T, q, 'Q') + (T[0][q].unit === 'qty' ? 0.5 : 0) };
    }
    /** 수량 × 단가가 그 줄의 평가금액(isV)·매입금액(isC)인지. 화면에 있는 금액이면 반올림 범위 안에서, 계산한 금액이면 수수료만큼 봐줘요 */
    function isV(M, q, u, x) { return M.v !== NONE ? prod(q, u, x.V) : sameSum(q, u, x.V, -1); }
    function isC(M, q, u, x) { return M.c !== NONE ? prod(q, u, x.C) : sameSum(q, u, x.C, 1) || (!!x.two && sameSum(q, u, 2 * x.V - x.C, 1)); }
    // 단가의 반올림을 봐주는 폭은 금액의 1%까지만(수량이 아주 크고 단가가 한 자리면 아무 숫자나 맞아 보여요)
    function prod(q, u, total, loose) { return total > 0 && Math.abs(q.n * u.n - total) <= Math.min(q.n * ulp(u), total * 0.01) + 1 + (loose ? total * loose : 0); }
    function keep(c) {
      if (!c) return;
      c.sc = c.M.okRows * 10 + c.M.eq + c.M.bonus + (c.q !== NONE || c.calc ? 1 + c.ev : 0) - 0.01 * Math.max(0, c.q) - 0.2 * spare(c) - (c.turned ? 1 : 0);
      tried.push(c);
      if (best && best.q !== NONE && c.q !== NONE && c.q !== best.q && c.qRows === best.qRows && Math.abs(c.sc - best.sc) < 0.35) {
        // 수량 자리가 다른데 점수가 비슷해요. 두 칸의 값이 같으면(보유수량·주문가능) 상관없고, 다르면 가릴 수 없어요.
        // 한 칸이 늘 크거나 같으면 큰 쪽이 보유 수량이에요(주문 가능 수량은 보유 수량보다 클 수 없어요)
        var ge = true, le = true;
        if (c.q === best.p || c.q === best.a || c.p === best.q || c.a === best.q) ge = le = false; // 한쪽이 다른 쪽을 단가로 본 것은 '보유수량·주문가능'이 아니에요
        else T.forEach(function (t) { if (t[c.q].n > t[best.q].n + 1e-9) le = false; if (t[c.q].n < t[best.q].n - 1e-9) ge = false; });
        if (ge && !le) { best = c; return; }
        if (le) return;
        c.amb = best.amb = true;
      }
      if (!best || c.sc > best.sc + 1e-9) { if (best && c.q === best.q) c.amb = c.amb || best.amb; best = c; }
    }
    /** 뜻을 찾지 못한 칸 수(많을수록 덜 믿어요). 수량과 같은 칸(주문 가능)·딴 숫자로 표시된 칸은 빼고 세요 */
    function spare(c) {
      return nums.filter(function (j) {
        if ([c.q, c.p, c.a, c.M.v, c.M.c, c.M.g, c.M.r].indexOf(j) >= 0) return false;
        var same = 0;
        T.forEach(function (t, k) { var x = c.M.per[k]; if (t[j].hint === 'x' || (c.q !== NONE && t[j].n === t[c.q].n) || (x.ok && (Math.abs(t[j].n - x.V) <= 1 || Math.abs(t[j].n - x.C) <= 1))) same++; });
        return same < need;
      }).length;
    }
    /** 금액이 화면에 없고 수량·매입단가·현재가·손익·수익률만 있는 표, 그리고 수량마저 없는 표(매입단가·현재가·손익·수익률) */
    function byUnit() {
      var qs = nums.filter(qtyLike), us = nums.filter(plus);
      us.forEach(function (p) { us.forEach(function (a) {
        if (p === a) return;
        nums.concat([NONE]).forEach(function (g) { rs.forEach(function (r) {
          if (g === p || g === a || r === p || r === a || (r !== NONE && r === g)) return;
          if (r !== NONE) qs.forEach(function (q) { if (q !== p && q !== a && q !== g && q !== r && g !== NONE) keep(unitRow(q, p, a, g, r)); });
          if (g !== NONE && r !== NONE) keep(unitRow(NONE, p, a, g, r));
        }); });
      }); });
    }
    function unitRow(q, p, a, g, r) {
      // 수량이 한 주 값과 비슷한 숫자(시가·고가)면 수량이 아니에요: 금액이 수십억이 되고, 손익에서 수수료를 봐주는 폭도 그만큼 커져서 아무 손익이나 맞아 보여요
      if (q !== NONE && T.filter(function (t, k) { return (t[p].n > 0 && Math.abs(t[q].n / t[p].n - 1) < 0.15) || (n > 1 && nearRef(k, t[q].n, 0.5, 2)); }).length * 2 > n) return null;
      var ok = 0, eq = 0, qRows = 0, ones = 0, st = [], per = T.map(function (t, k) {
        var P = t[p].n, A = t[a].n, Q = q === NONE ? 0 : t[q].n;
        if (t[p].sign || t[a].sign || !(P > 0) || !(A > 0) || (q !== NONE && (t[q].sign || !(Q > 0)))) return { ok: false };
        var near = nearRef(k, P, 0.62, 1.6);
        if (near === false || onTick(info[k].e, P) === false) return { ok: false };
        var sg = t[g].sign || t[r].sign, s = sg ? (sg === '-' ? -1 : 1) : P < A ? -1 : 1, rv = s * t[r].n, gv = s * t[g].n;
        var off = Math.abs(100 * (P - A) / A - rv), fine = 100 * ulp(t[a]) / A;
        if (off > 0.4 + fine) return { ok: false };
        // 부호가 화면에 없으면(색으로만 보여 주는 앱) 현재가와 매입단가를 뒤바꿔도 수익률이 비슷해요. 빈틈없이 맞는 쪽에 점수를 더 줘요
        eq += off <= ulp(t[r]) * 0.55 + fine ? 0.5 : 0;
        if (q === NONE) {
          Q = qtyFrom(A, gv, t[g], rv, t[r]);
          if (!Q || !feeOk(Q * (P - A) - gv, Q * ulp(t[a]) + 1, Q * A, gv)) return { ok: false };
          if (Q === 1) ones++;
        } else if (!feeOk(Q * (P - A) - gv, Q * ulp(t[a]) + 1, Q * A, gv)) return { ok: false };
        var whole = Math.abs(Q * (P - A) - gv) <= Q * ulp(t[a]) + 1;
        // 순위 목록(순번 2, 전일 종가 · 현재가 · 등락): 하루에 조금 오르내린 종목은 '2주'로 봐도 수수료만큼만 어긋나 보여요. 손익이 한 주의 오르내림과 똑같으면 손익이 아니라 등락이에요
        if (Q !== 1 && P !== A && Math.abs(P - A - gv) <= ulp(t[a]) + 1e-9) return { ok: false };
        ok++; eq += whole ? 2 : 1.7; qRows++;
        // still: 수량을 1로 봐도 그만큼 맞는 줄(오르내리지 않았거나 아주 조금 움직인 종목). 이런 줄은 수량을 확인해 주지 못해요
        return { ok: true, eq: 2, still: Math.abs(P - A - gv) <= ulp(t[a]) + 1 + 0.005 * A, V: Q * P, C: Q * A, G: gv, Q: Q, flip: !sg && Math.abs(100 * (A - P) / P + rv) <= 0.4 + 100 * ulp(t[p]) / P && onTick(info[k].e, A) !== false, exact: off <= ulp(t[r]) * 0.55 + fine };
      });
      if (ok < need || (q === NONE && ones === ok)) return null; // 관심 종목 목록(현재가·전날 값·등락·등락률)은 모두 '1주'로 맞아 보여요
      // 평가금액·매입금액 칸이 따로 있는 표면 그 칸으로 빈틈없이 견주는 풀이(withQty)가 맞아요. 여기서는 손익이 수수료만큼 다른 것을 봐줘서 틀린 수량이 끼어들 수 있어요
      if (n > 1 && nums.some(function (j) { if ([q, p, a, g, r].indexOf(j) >= 0) return false; var hit = 0; T.forEach(function (t, k) { var x = per[k]; if (x.ok && !t[j].sign && x.Q !== 1 && (Math.abs(t[j].n - x.V) <= 2 || Math.abs(t[j].n - x.C) <= x.Q * ulp(t[a]) + 2)) hit++; }); return hit >= 1 && hit * 3 >= ok; })) return null;
      // 평가금액이나 매입금액으로 보이는 칸이 따로 있는데(몇 % 안쪽) 수량 × 단가와는 안 맞으면, 수량이 틀리게 읽힌 거예요
      var clash = nums.some(function (j) {
        if (j === q || j === p || j === a || j === g || j === r) return false;
        var off = 0;
        T.forEach(function (t, k) { var x = per[k]; if (x.ok && [x.V, x.C].some(function (z) { var d = Math.abs(t[j].n - z); return d > Math.max(2, 0.004 * z) && d < 0.05 * z; }) && Math.abs(t[j].n - x.V) > 2 && Math.abs(t[j].n - x.C) > 2) off++; });
        return off * 2 > ok;
      });
      if (clash) return null;
      // 손익은 수수료·세금만큼(평가금액의 0~0.4%) 빠져 있어서, 이 식만으로는 수량의 끝자리를 잡지 못할 때가 있어요. 그 몫(f)이 다른 줄과 똑같으면 끝자리까지 확인된 것으로 봐요
      function feeOf(k, Q) { var t = T[k], P = t[p].n, A = t[a].n; return (Q * (P - A) - per[k].G) / (Q * P); }
      function backed(k, Q) { var f = feeOf(k, Q), slack = ulp(t0(k, a)) / T[k][p].n + 1.5 / (Q * T[k][p].n); return per.some(function (x, j) { return j !== k && x.ok && x.Q > 1 && Math.abs(feeOf(j, x.Q) - f) <= 0.00015 + slack + ulp(T[j][a]) / T[j][p].n; }) || Math.abs(f) <= slack; }
      function t0(k, j) { return T[k][j]; }
      // 모든 줄에서 현재가와 매입단가를 뒤바꿔도 맞고, 빈틈없이 맞는 것도 아니면 어느 쪽이 매입단가인지 알 수 없어요
      var swap = per.every(function (x) { return !x.ok || x.flip; }) && !per.every(function (x) { return !x.ok || x.exact; });
      per.forEach(function (x, k) {
        x.swap = swap;
        st[k] = !x.ok ? '' : q === NONE ? 'calc' : 'unit';
        if (st[k] !== 'unit') return;
        var twins = nums.filter(function (j) { return [q, p, a, g, r].indexOf(j) < 0 && T.filter(function (t) { return !t[j].sign && t[j].n === t[q].n; }).length >= Math.max(2, need - 1); });
        if (twins.length) { if (twins.every(function (j) { return T[k][j].n === x.Q; })) st[k] = 'prod'; return; }
        if (backed(k, x.Q) && !digits(x.Q).some(function (z) { return backed(k, z); })) st[k] = 'prod';
      });
      return { q: q, p: p, a: a, M: { okRows: ok, eq: eq / ok, per: per, v: NONE, c: NONE, g: g, r: r, bonus: hintBonus(T, p, 'P') + hintBonus(T, a, 'A') + hintBonus(T, g, 'G') }, st: st, qRows: qRows, calc: q === NONE, ev: q === NONE ? 0.2 : 1.4 + 0.5 + hintBonus(T, q, 'Q') };
    }
  }
  /** 숫자 하나만 다르게 읽혔을 때 나올 수 있는 수량들(자릿수는 그대로) */
  function digits(n) {
    var s = String(n), out = [], i, d;
    for (i = 0; i < s.length; i++) if (/\d/.test(s.charAt(i))) for (d = 0; d <= 9; d++) { if (String(d) === s.charAt(i) || (i === 0 && d === 0 && s.length > 1)) continue; var z = Number(s.slice(0, i) + d + s.slice(i + 1)); if (z > 0) out.push(z); }
    return out;
  }
  /**
   * 한 주 값이 화면에 없는 줄에서, 숫자 하나가 틀리게 읽힌 것 같은지: 지금 수량으로 본 한 주 값은 시세(base)와 꽤 다른데,
   * 숫자 하나만 다른 수량으로 보면 시세에 훨씬 가깝고 호가 단위에도 맞을 때
   */
  function suspect(e, value, qty, base, near) {
    if (!(base > 0) || !(value > 0) || !(qty > 0)) return false;
    var off = Math.abs(Math.log(value / qty / base));
    if (off <= near) return false;
    return digits(qty).some(function (z) { return Math.abs(Math.log(value / z / base)) < off / 2 && tickFit(e, value, z) !== false; });
  }
  /** 손익 ÷ 수익률 ÷ 매입단가 = 수량. 반올림 범위 안에 정수가 딱 하나일 때만(아니면 0) */
  function qtyFrom(avg, g, gt, r, rt) {
    g = Math.abs(g); r = Math.abs(r);
    if (!(avg > 0) || !(g > 0) || !(r > 0)) return 0;
    var er = ulp(rt) * 0.55, eg = ulp(gt), lo = 100 * (g - eg) / (r + er) / avg, hi = r > er ? 100 * (g + eg) / (r - er) / avg : Infinity, a = Math.ceil(lo - 1e-9), b = Math.floor(hi + 1e-9);
    return a === b && a >= 1 ? a : 0;
  }
  /** 평가금액과 지금 시세로 수량 구하기: 시세의 ±slack 안에서 호가 단위에 맞는 정수가 딱 하나일 때만(아니면 0) */
  function qtyByPrice(e, value, price, slack) {
    if (!(value > 0) || !(price > 0)) return 0;
    var lo = Math.max(1, Math.ceil(value / (price * (1 + slack)) - 1e-9)), hi = Math.floor(value / (price * (1 - slack)) + 1e-9), hit = 0, q;
    if (hi - lo > 400) return 0;
    for (q = lo; q <= hi; q++) if (tickFit(e, value, q) !== false) { if (hit) return 0; hit = q; }
    return hit;
  }

  /** 이름이 먼저 나온 뒤 몰려 나온 숫자를 종목별로 나누는 방법들: 칸(값 1~3개가 쌓임)을 아래로 읽은 순서 모두 + 종목마다 붙어 있는 순서 */
  function splits(pool, cnt, per) {
    var outs = [], rows = [], k, c;
    for (k = 0; k < cnt; k++) rows.push(pool.slice(k * per, k * per + per));
    outs.push(rows);
    (function comp(left, parts) {
      if (!left) {
        var from = 0, rs = [];
        for (k = 0; k < cnt; k++) rs.push([]);
        parts.forEach(function (w) { for (k = 0; k < cnt; k++) for (c = 0; c < w; c++) rs[k].push(pool[from + k * w + c]); from += w * cnt; });
        outs.push(rs); return;
      }
      for (var w = 1; w <= Math.min(3, left); w++) comp(left - w, parts.concat([w]));
    })(per, []);
    return outs;
  }
  /** 두 풀이 가운데 나은 쪽: 돈 식이 맞은 줄이 많은 쪽 → 수량까지 아는 쪽 → 점수 */
  function better(x, y) { return !y || (!!x && (x.okRows > y.okRows || (x.okRows === y.okRows && ((x.hasQ && !y.hasQ) || (x.hasQ === y.hasQ && x.sc > y.sc + 0.05))))); }

  MT.Grid = { fit: fit, splits: splits, better: better, tickOf: tickOf, tickFit: tickFit, onTick: onTick, feeOk: feeOk, leaning: leaning, lookalike: lookalike, suspect: suspect, digits: digits, qtyFrom: qtyFrom, qtyByPrice: qtyByPrice };
})(MT);

;
/*
 * 실시간 가계부 — 어느 화면이든 읽기(자산 캡처)
 * 증권사·거래소마다 화면이 다르고 앱이 바뀌면 칸의 자리도 바뀌어요. 그래서 여기서는 화면 모양을 외우지 않아요. 대신
 *   ① 읽은 글에서 종목 이름을 목록(MT.Names)과 대조해 찾고,
 *   ② 그 종목에 딸린 숫자들에 '수량 × 단가 = 금액', '평가금액 − 매입금액 = 손익', '손익 ÷ 매입금액 = 수익률' 을 맞춰 보면서
 *      어느 숫자가 수량이고 어느 숫자가 금액인지 정해요(칸 이름은 귀띔으로만 써요 — 글자 읽기가 이름과 값을 뒤섞어 내보내기도 해서).
 *   ③ 종목 하나만 봐서는 수량을 알 수 없는 화면(수량에 '주'가 없고 한 주 값도 안 보임)은 표 전체를 한꺼번에 맞춰 봐요(grid.js).
 * 수량이 들어간 식이 맞아떨어진 줄만 '확인됨(sure)'이고, 나머지는 읽은 값을 채워 두고 사용자에게 물어봐요.
 * 이름을 못 알아본 줄도 다른 종목과 같은 모양이면 말없이 빼지 않고 '어느 종목인지 골라 주세요'로 보여 줘요.
 * capture.js 와 grid.js 다음에 불려요. 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  function str(v) { return v == null ? '' : String(v); }
  function nkey(s) { return MT.Names.key(s); }

  // ---- 낱말 나누기 ------------------------------------------------------------------
  var ARROW = /^[▲△▼▽↑↓]$/;
  var NUM = /^([▲△▼▽↑↓]?)([+\-]?)((?:US)?\$|₩|￦)?(\d[\d,]*(?:\.\d+)?)(%|주|원|개|좌|shares?|USD|KRW|달러|불)?$/i;
  // 칸 이름(귀띔): 긴 것부터. Q 수량 · A 매입 단가 · P 현재가 · V 평가금액 · C 매입금액 · G 손익 · R 수익률 · x 딴 숫자(주문 가능 수량·전일 대비·비중)
  var LABELS = [
    ['주문가능수량', 'x'], ['매도가능수량', 'x'], ['미체결수량', 'x'], ['체결수량', 'x'], ['주문수량', 'x'], ['거래수량', 'x'], ['체결금액', 'x'], ['주문금액', 'x'], ['거래금액', 'x'], ['체결단가', 'x'], ['체결가격', 'x'], ['주문단가', 'x'], ['주문가격', 'x'], ['거래단가', 'x'], ['체결가', 'x'], ['주문가능', 'x'], ['매도가능', 'x'], ['가능수량', 'x'], ['전일대비', 'x'], ['등락률', 'x'], ['등락', 'x'], ['대비', 'x'], ['비중', 'x'], ['일간', 'x'], ['오늘', 'x'], ['어제', 'x'],
    ['거래대금', 'x'], ['거래량', 'x'], ['시가총액', 'x'], ['시총', 'x'], ['전일종가', 'x'], ['시가', 'x'], ['고가', 'x'], ['저가', 'x'],
    ['보유수량', 'Q'], ['잔고수량', 'Q'], ['보유주수', 'Q'], ['보유량', 'Q'], ['수량', 'Q'],
    ['매수평균가', 'A'], ['평균매입가', 'A'], ['평균매수가', 'A'], ['매입평균가', 'A'], ['평균단가', 'A'], ['매입단가', 'A'], ['매수단가', 'A'], ['평균금액', 'A'], ['평단가', 'A'], ['매입가', 'A'], ['매수가', 'A'], ['평균가', 'A'], ['구매가', 'A'], ['평단', 'A'],
    ['현재가', 'P'], ['기준가', 'P'], ['종가', 'P'],
    ['평가금액', 'V'], ['보유금액', 'V'], ['평가액', 'V'], ['총금액', 'V'],
    ['매입금액', 'C'], ['매수금액', 'C'], ['투자금액', 'C'], ['투자원금', 'C'], ['구매금액', 'C'], ['매입액', 'C'], ['원금', 'C'],
    ['평가손익', 'G'], ['평가수익', 'G'], ['수익금', 'G'], ['수익률', 'R'], ['손익률', 'R'], ['손익', 'G'], ['수익', 'G'], ['잔고', 'Q'], ['보유', 'Q']
  ];
  var GLUE = new RegExp('(' + LABELS.map(function (l) { return l[0]; }).join('|') + ')(?=[+\\-▲▼$₩]?\\d)', 'g');
  // 가진 수량이라고 분명히 적은 칸 이름('잔고'·'보유'는 금액 앞에도 붙어서 빼요)
  var QTY_NAME = /(?:수량|주수|보유량)(?:주|좌|개)?$/;
  // 종목 이름 앞뒤에 붙을 수 있는 꼬리표(이름이 아님)
  var TAGS = /^(?:보통|보통주|우선주|현금|신용|일반|대출|융자|담보|국내|해외|미국|주식|ETF|ETN|코스피|코스닥|KOSPI|KOSDAQ|나스닥|뉴욕|NASDAQ|NYSE|AMEX|매수|매도|주문|매매|상세|차트|호가|정보|보기|더보기|소수점|NEW|new)$/;
  // 화면 아래의 지수 전광판·환율 줄: 종목에 딸린 숫자가 아니에요
  var INDEX_LINE = /(^|\s)(지수|코스피|코스닥|KOSPI|KOSDAQ|나스닥|NASDAQ|다우|S&P\s?500|선물|환율)(\s|$)/;
  // 합계·예수금 줄: 마지막 종목 아래에 붙어 나와도 그 종목의 값이 아니에요
  var SUMMARY_LINE = /^(합계|총\s?(평가|매입|매수|손익|수익|자산|보유|투자)|예수금|주문\s?가능\s?금액|출금\s?가능|매수\s?가능\s?금액|D\+\d)/;
  /** 글자 뭉치에서 가장 뒤에 나오는 칸 이름의 뜻('' = 없음) */
  function labelIn(run) {
    var k = nkey(run), best = '', at = -1, len = 0, i, p;
    if (!k) return '';
    for (i = 0; i < LABELS.length; i++) {
      p = k.lastIndexOf(LABELS[i][0]);
      if (p < 0) continue;
      var end = p + LABELS[i][0].length;
      if (end > at || (end === at && LABELS[i][0].length > len)) { at = end; len = LABELS[i][0].length; best = LABELS[i][1]; }
    }
    return best;
  }
  /** 글자 뭉치에 칸 이름이 몇 개 들어 있는지 */
  function labelCount(run) {
    var k = nkey(run), n = 0, i, p;
    for (i = 0; i < LABELS.length && k; i++) { while ((p = k.indexOf(LABELS[i][0])) >= 0) { n++; k = k.slice(0, p) + ' ' + k.slice(p + LABELS[i][0].length); } }
    return n;
  }
  /** 칸 이름을 다 걷어 내고 남는 글자 수(칸 이름만 있는 줄인지 볼 때) */
  function restAfterLabels(run) {
    var k = nkey(run), i;
    for (i = 0; i < LABELS.length; i++) k = k.split(LABELS[i][0]).join('');
    return k.length;
  }
  function unitOf(o, u) {
    if (u === '%') o.pct = true;
    else if (/^(주|좌|shares?)$/i.test(u)) o.unit = 'qty';
    else if (/^(원|KRW)$/i.test(u)) o.unit = 'krw';
    else if (/^(USD|달러|불)$/i.test(u)) o.unit = 'usd';
    else if (u === '개') o.unit = 'ea';
  }
  /**
   * 한 줄(또는 줄의 일부)을 낱말로: { t: 'n' 숫자, n, sign: ''|'+'|'-', pct, unit: ''|'qty'|'krw'|'usd'|'ea', dec: 소수 자릿수, hint, sym }
   *                               { t: 'w' 글자, text } · { t: 'x' 숫자처럼 보이지만 아닌 것(시각·날짜·계좌번호·'3만원') }
   */
  /** 글자 읽기가 틀리게 읽은 쉼표: '1, 234' → '1,234' · '1.234.567' → '1,234,567' · '1,500.000원' → '1,500,000원'('0.447원'은 그대로) · '447,00000000' → '447.00000000' */
  function commas(s) {
    return s.replace(/(\d),\s+(\d{3})(?!\d)/g, '$1,$2').replace(/(^|[^\d.,])(\d{1,3}(?:\.\d{3}){2,})(?![\d.])/g, function (m, a, b) { return a + b.replace(/\./g, ','); })
      .replace(/(^|[^\d.,])([1-9]\d{0,2}(?:,\d{3})*)\.(\d{3})(?=\s?원)/g, '$1$2,$3').replace(/(\d),(\d{5,})(?![\d.,])/g, '$1.$2');
  }
  function scan(text) {
    var s = commas(str(text)).replace(/[\[\](){}<>|]/g, ' ').replace(GLUE, '$1 ').replace(/(\d(?:주|원|%))(?=[가-힣A-Za-z])/g, '$1 ');
    var raw = s.split(' '), out = [], sign = '', cur = '', i;
    for (i = 0; i < raw.length; i++) {
      var t = raw[i].replace(/^[·:;,'"`~^*=_]+|[·:;,'"`~^*=_]+$/g, '').replace(/([\d%원주])\.+$/, '$1');
      if (!t) continue;
      if (ARROW.test(t)) { sign = /[▼▽↓]/.test(t) ? '-' : '+'; continue; }
      if (t === '+' || t === '-') { sign = t; continue; }
      if (/^(?:US)?\$$|^[₩￦]$/.test(t)) { cur = /\$/.test(t) ? 'usd' : 'krw'; continue; }
      var last = out.length ? out[out.length - 1] : null;
      // 단위만 따로 떨어진 것('1,200 원')은 앞의 숫자에 붙여요
      if (last && last.t === 'n' && !last.unit && !last.pct && /^(원|주|%|KRW|USD|달러|shares?)$/i.test(t)) { unitOf(last, t); sign = ''; cur = ''; continue; }
      // 0으로 시작하는 정수는 종목 코드(005930)이거나 점이 안 읽힌 소수('0.0215' → '00215')예요. 숫자로 쓰지 않아요
      if (/^A?0\d{5}$/.test(t) || /^[+\-]?0\d+(?:주|개)?$/.test(t)) { out.push({ t: 'x', text: t }); sign = ''; cur = ''; continue; }
      if (/^\d{1,2}:\d{2}(?::\d{2})?$/.test(t) || /^\d{2,4}[.\/\-]\d{1,2}[.\/\-]\d{1,2}$/.test(t) || /^\d+(?:-\d+)+$/.test(t) || /^[+\-]?\d[\d,.]*(?:만|억|천|조)원?$/.test(t)) {
        out.push({ t: 'x', text: t }); sign = ''; cur = ''; continue;
      }
      var m = NUM.exec(t);
      if (m) {
        var n = Number(m[4].replace(/,/g, ''));
        if (isFinite(n)) {
          var o = { t: 'n', n: n, sign: m[2] || (m[1] ? (/[▼▽↓]/.test(m[1]) ? '-' : '+') : sign), pct: false, unit: '', dec: (m[4].split('.')[1] || '').length, raw: t, hint: '' };
          if (m[3]) o.unit = /\$/.test(m[3]) ? 'usd' : 'krw'; else if (cur) o.unit = cur;
          if (m[5]) unitOf(o, m[5]);
          // '52주 최고가'·'1주 평균금액'·'1주당'의 '주'는 가진 수량이 아니에요('1주 평균단가 150,000'은 1주를 가진 것일 수 있어 그대로 둬요)
          if (o.unit === 'qty' && ((n === 52 && /^(?:최고|최저|신고|신저|고가|저가|고점|저점|변동)/.test(raw[i + 1] || '')) || (n === 1 && /^(?:당$|평균금액)/.test(raw[i + 1] || '')))) { out.push({ t: 'x', text: t }); sign = ''; cur = ''; continue; }
          out.push(o); sign = ''; cur = ''; continue;
        }
      }
      out.push({ t: 'w', text: t }); sign = ''; cur = '';
    }
    // 귀띔: 같은 줄에서 숫자 바로 앞의 글자 뭉치. 숫자 바로 뒤의 영문 대문자 낱말(코인 기호)도 적어 둬요
    var run = '';
    for (i = 0; i < out.length; i++) {
      if (out[i].t === 'w') { run += out[i].text; continue; }
      if (out[i].t === 'n') {
        out[i].hint = labelIn(run);
        // 같은 줄에서 칸 이름 하나가 바로 앞에 붙은 숫자('평균단가 150,000원')는 그 뜻이 분명해요(hard). 윗줄·표 머리글에서 온 귀띔은 순서가 어긋날 수 있어 참고만 해요
        if (out[i].hint && labelCount(run) === 1) { out[i].hard = true; said(out[i], run); }
        if (out[i].unit === 'qty' && /(?:체결|주문|거래)수량/.test(nkey(run))) out[i].unit = ''; // '체결수량 10주'는 사고판 수량이지 가진 수량이 아니에요
        if (out[i + 1] && out[i + 1].t === 'w' && /^(?:[A-Z][A-Z0-9]{0,9}|\d{1,2}[A-Z][A-Z0-9]{0,7})$/.test(out[i + 1].text)) out[i].sym = out[i + 1].text;
      }
      run = '';
    }
    return out;
  }
  /** 칸 이름이 가진 수량이라고 알려 준 숫자('보유수량 10'): '10주'와 똑같이 화면에 적힌 수량이에요(decl) */
  function said(t, name) { if (t.hint === 'Q' && QTY_NAME.test(nkey(name)) && !t.sign && !t.pct && (!t.unit || t.unit === 'ea')) t.decl = true; }
  function numsOf(items) { return items.filter(function (x) { return x.t === 'n'; }); }
  function wordsOf(items) { return items.filter(function (x) { return x.t === 'w'; }).map(function (x) { return x.text; }); }

  // ---- 숫자의 뜻 맞추기 ---------------------------------------------------------------
  var P10 = []; // 소수점 아래 자릿수마다의 한 칸 크기(1, 0.1, 0.01 …). 아주 많이 불려서 미리 만들어 둬요
  for (var p10 = 0; p10 <= 20; p10++) P10.push(Math.pow(10, -p10));
  function ulp(t) { return P10[t.dec]; }
  /** 수량 × 단가 = 금액 (화면의 단가·금액은 반올림되거나 버려져 있어요) */
  function prodOK(q, u, t) { return Math.abs(q.n * u.n - t.n) <= q.n * ulp(u) + ulp(t) + 1e-9; }
  /**
   * 숫자들 가운데 수량(Q)·매입 단가(A)·매입금액(C)·현재가(P)·평가금액(V)·손익(G)·수익률(R)을 정해요.
   * 맞아떨어진 식의 수가 가장 많은 풀이를 골라요. 돌려줌: null(수량을 모름) 또는
   *   { qty, cost?, value?, price?, avg?, pass: 맞은 식 수, qpass: 그 가운데 수량이 들어간 식 수, strong: 그 가운데 반올림 범위 안에서 빈틈없이 맞은 식 수, unitQty: '10주'처럼 단위가 붙은 수량인지,
   *     pinned: 맞은 식이 수량을 화면에 적힌 자릿수까지 잡아 주는지, left: 풀이가 설명하지 못한 숫자 수, conflict: 칸 이름이 붙은 숫자끼리 식이 안 맞는지, costHow: 'screen'|'avg'|'pnl'|'rate'(매입금액을 어떻게 알았는지), costBacked: 그 매입금액이 화면의 숫자로 뒷받침되는지, amb: 풀이가 갈리는지, usd: 달러로 적힌 화면인지,
   *     vRead: 평가금액이 화면에 있는지(없으면 수량 × 현재가로 계산한 값), pRead: 현재가가 화면에 있는지, at: 수량이 몇 번째 숫자인지, n: 숫자 개수, lone: 수량이 '1'인데 '주'도 칸 이름도 없는지(순번·배지일 수 있음),
   *     named: 현재가나 평가금액으로 본 숫자에 그 칸 이름이 붙어 있는지 }
   */
  function solve(toks, ctx) {
    ctx = ctx || {};
    if (toks.length > 10) toks = toks.slice(0, 10); // 한 종목에 딸린 숫자는 많아야 열 개(그보다 많으면 아래쪽 딴 숫자가 섞인 것)
    // 화면 한 장을 읽는 동안 같은 숫자 묶음을 여러 번 풀게 돼요(이름 앞뒤로 나눠 보느라). 한 번 푼 것은 적어 둬요
    var memoKey = ctx.memo ? toks.map(function (t) { return t.raw + '/' + t.sign + t.unit + t.hint + (t.hard ? '!' : '') + (t.decl ? '#' : '') + (t.sym || ''); }).join(' ') + '|' + (ctx.refs || []).join(',') + '|' + (ctx.sym || '') + '|' + (ctx.about || '') + (ctx.minus ? '|-' : '') : '';
    if (memoKey && ctx.memo[memoKey] !== undefined) { var hit = ctx.memo[memoKey]; return hit ? copy(hit) : null; }
    var res = solve0(toks, ctx);
    if (memoKey) ctx.memo[memoKey] = res ? copy(res) : null;
    return res;
  }
  function copy(o) { var c = {}, f; for (f in o) c[f] = o[f]; return c; }
  function solve0(toks, ctx) {
    // 원과 달러가 같이 적힌 화면(미국 주식): 매입금액은 원으로 적으니 원으로 적힌 숫자만 써요
    if (toks.some(function (t) { return t.unit === 'krw'; }) && toks.some(function (t) { return t.unit === 'usd'; })) toks = toks.filter(function (t) { return t.unit !== 'usd'; });
    var plain = [], pcts = [];
    toks.forEach(function (t, n) { t.at = n; if (t.pct) pcts.push(t); else plain.push(t); });
    // '%' 없이 적힌 수익률('18.93'): 퍼센트가 하나도 없을 때, 칸 이름이 수익률이거나 소수점이 있는 작은 숫자를 수익률 후보로도 봐요
    if (!pcts.length) plain.forEach(function (t) { if (!t.unit && (t.hint === 'R' || (t.dec > 0 && t.dec <= 2 && t.n < 1000))) pcts.push(t); });
    if (pcts.length > 3) pcts = pcts.slice(0, 3);
    var isQty = function (t) { return t.unit === 'qty' || !!t.decl || (ctx.sym && t.sym === ctx.sym) || (ctx.coin && t.unit === 'ea'); };
    var units = plain.filter(function (t) { return isQty(t) && t.n > 0 && !t.sign; }), qc = [], seenQ = {};
    if (units.length) {
      // 단위가 붙은 수량('10주'): 여럿이면 가장 큰 값(주문 가능 수량은 보유 수량보다 클 수 없어요)
      var own = units.filter(function (t) { return t.hint !== 'x'; });
      qc = [(own.length ? own : units).reduce(function (a, b) { return b.n > a.n ? b : a; })];
    } else {
      plain.forEach(function (t) {
        if (!(t.n > 0) || t.sign || t.unit || t.hint === 'x' || t.n > 1e9 || seenQ[t.n]) return;
        seenQ[t.n] = 1; qc.push(t);
      });
    }
    // '현재가 · 오늘 오르내린 금액 · 등락률'이 같이 적힌 화면: 수량(2 이상) × 현재가 = 다른 금액까지 맞으면, 그 둘은 손익·수익률이 아니에요
    var day = [];
    if (pcts.length && (ctx.refs || []).length) plain.forEach(function (p) {
      if (day.length || p.sign || isQty(p) || !ctx.refs.some(function (x) { return p.n >= x * 0.5 && p.n <= x * 2; })) return;
      if (!qc.some(function (q) { return q !== p && q.n > 1 && plain.some(function (v) { return v !== p && v !== q && !v.sign && !isQty(v) && v.n !== p.n && prodOK(q, p, v); }); })) return;
      plain.forEach(function (k) {
        if (k === p || isQty(k) || !(k.n > 0)) return;
        pcts.forEach(function (d) { if (d !== k && !(k.sign && d.sign && k.sign !== d.sign) && [1, -1].some(function (s) { var was = p.n - s * k.n; return was > 0 && Math.abs(100 * k.n / was - d.n) <= 0.6 * ulp(d) + 100 * ulp(k) / was; })) day = [k, d]; });
      });
    });
    if (day.length) { plain = plain.filter(notDay); pcts = pcts.filter(notDay); if (!units.length) qc = qc.filter(notDay); }
    function notDay(t) { return day.indexOf(t) < 0; }
    // 뜻이 분명한 숫자(hard)는 그 뜻으로만 써요. 틀리게 읽힌 숫자를 다른 뜻으로 돌려 쓰면 식이 우연히 맞아 버릴 수 있어요
    function can(t, role) { return !t || !t.hard || t.hint === role; }
    if (!units.length) { var hardQ = qc.filter(function (t) { return t.hard && t.hint === 'Q'; }); if (hardQ.length) qc = hardQ; else qc = qc.filter(function (t) { return can(t, 'Q'); }); }
    var all = [];
    qc.forEach(function (q) {
      // 수량과 똑같은 맨숫자는 주문 가능 수량이지 돈이 아니에요('1 · 1' 가운데 하나를 매입금액 1원으로 보지 않게)
      var rest = plain.filter(function (t) { return t !== q && !isQty(t) && t.n > 0 && !(t.n === q.n && !t.sign && !t.unit && !t.hint); });
      // 코인: 소수점 아래로 다섯 자리 넘게 적힌 숫자는 금액이 아니에요(1보다 작으면 한 개 값일 수는 있어요: 0.00419원)
      if (ctx.coin) rest = rest.filter(function (t) { return !(t.dec >= 5 && t.n >= 1); });
      function whole(t) { return !(ctx.coin && t.dec >= 5); }
      var money = rest.filter(function (t) { return !t.sign; });
      if (money.length > 8) money = money.slice(0, 8);
      var sides = [null], gs = [null], rs = [null];
      // 수량 × 단가 = 금액 짝. 단가가 아주 작으면(예: 17) 반올림 범위가 넓어 아무 금액이나 맞아 보여요 → 범위가 금액의 0.2% 안일 때만 '빈틈없이 맞은 식'으로 쳐요
      money.forEach(function (u) { money.forEach(function (t) { if (u !== t && whole(t) && prodOK(q, u, t)) sides.push({ u: u, t: t, s: (q.n * ulp(u) + ulp(t)) / t.n <= 0.002 }); }); });
      money.forEach(function (m) { sides.push({ u: m }); if (whole(m)) sides.push({ t: m }); });
      // 부호 없는 손익·수익률은 양수로도 음수로도 맞춰 봐요(손해를 '-' 없이 색으로만 보여 주는 화면도 있어서)
      rest.slice(0, 9).forEach(function (g) { if (!can(g, 'G') || !whole(g)) return; if (g.sign) gs.push({ k: g, v: g.sign === '-' ? -g.n : g.n }); else { gs.push({ k: g, v: g.n }); gs.push({ k: g, v: -g.n }); } });
      // 다만 화면에 '-'가 붙은 퍼센트가 있으면(ctx.minus), 부호 없는 퍼센트는 손해율이 아니라 비중 같은 딴 퍼센트예요
      pcts.forEach(function (r) { if (!can(r, 'R')) return; if (r.sign) rs.push({ k: r, v: r.sign === '-' ? -r.n : r.n }); else { rs.push({ k: r, v: r.n }); if (!ctx.minus) rs.push({ k: r, v: -r.n }); } });
      sides.forEach(function (cs) {
        if (cs && (!can(cs.u, 'A') || !can(cs.t, 'C'))) return;
        sides.forEach(function (vs) {
          if (vs && (!can(vs.u, 'P') || !can(vs.t, 'V'))) return;
          if (cs && vs && (cs.u === vs.u && cs.u || cs.t === vs.t && cs.t || cs.u && cs.u === vs.t || cs.t && cs.t === vs.u)) return;
          gs.forEach(function (g) {
            if (g && ((cs && (g.k === cs.u || g.k === cs.t)) || (vs && (g.k === vs.u || g.k === vs.t)))) return;
            // 부호 없는 손익과 수익률은 같은 쪽이어야 해요
            rs.forEach(function (r) {
              if (g && r && (g.v < 0) !== (r.v < 0)) return;
              if (r && (r.k === q || (g && r.k === g.k) || (cs && (r.k === cs.u || r.k === cs.t)) || (vs && (r.k === vs.u || r.k === vs.t)))) return;
              var h = judge(q, cs, vs, g, r);
              // 관심 종목 목록의 '현재가 · 등락 · 등락률'도 '평가금액 · 손익 · 수익률'처럼 맞아떨어져요. 그래서 단위 없는 수량은 수량이 들어간 식이 맞았을 때만 받아요.
              // 숫자가 여럿이면 우연히 맞는 식도 생겨요: 반올림 범위 안에서 빈틈없이 맞은 식(strong)이 있거나, 어림으로 맞은 식이면 한 주 값이 그 종목의 기준가와 비슷해야 해요
              if (h && h.pass > 0 && (units.length || h.strong > 0 || (h.qpass > 0 && h.near))) { h.seq = all.length; all.push(h); }
            });
          });
        });
      });
    });
    function judge(q, cs, vs, g, r) {
      var k = { Q: q.n }, e = {}, qd = {}, gOk = false, pass = 0, qpass = 0, strong = 0, pair = 0, score = 0, bonus = 0, used = 1, late = 0, dq = Infinity, rTight = false;
      // 수량이 조금 달랐다면 식이 얼마나 어긋났을지(식마다): 이걸로 '이 식이 수량을 한 주 단위까지 잡아 주는지'를 봐요.
      // 수량이 1,342주처럼 크면 수익률(소수 둘째 자리)이나 수수료를 봐준 식으로는 1,343주와 구별이 안 돼요
      function resid(Qv) {
        var A = cs && cs.u ? cs.u.n : undefined, C = cs && cs.t ? cs.t.n : undefined, P = vs && vs.u ? vs.u.n : undefined, V = vs && vs.t ? vs.t.n : undefined, G = g ? g.v : undefined, o = {};
        if (C === undefined && A !== undefined) C = Qv * A;
        if (V === undefined && P !== undefined) V = Qv * P;
        if (V !== undefined && C !== undefined) { if (G !== undefined) o.r3 = V - C - G; else G = V - C; }
        else if (G !== undefined && V !== undefined) C = V - G;
        if (r && G !== undefined && C > 0) o.r4 = 100 * G / C - r.v;
        return o;
      }
      var step = ulp(q), r0 = resid(q.n), r1 = resid(q.n + step);
      function pin(tolUsed, a, b) { if (a === undefined || b === undefined) return; var sens = Math.abs(b - a) / step; if (sens > 0) dq = Math.min(dq, tolUsed / sens); }
      function put(name, val, err, dep) { k[name] = val; e[name] = err; qd[name] = dep; }
      function names(t, roles) { return !t.hint || t.hint === 'x' ? 0 : roles.indexOf(t.hint) >= 0 ? 1 : -1; }
      function long(t) { return t.n < 1 ? 0 : t.dec >= 5 ? 6 : t.dec >= 3 ? 2 : 0; } // 1이 넘으면서 소수점 아래로 긴 숫자는 값이 아니라 수량이에요
      var oriented = false, viol = 0;
      function tok(name, t, want) { put(name, t.n, ulp(t), 'f'); used++; late += t.at; if (t.hint === want) { bonus += 0.05; oriented = true; } else if (t.hint && t.hint !== 'x') { bonus -= 0.05; viol++; } else if (t.hint === 'x') bonus -= 0.08; }
      if (cs && cs.u) tok('A', cs.u, 'A');
      if (cs && cs.t) tok('C', cs.t, 'C');
      if (vs && vs.u) tok('P', vs.u, 'P');
      if (vs && vs.t) tok('V', vs.t, 'V');
      if (g) { put('G', g.v, ulp(g.k), 'f'); used++; late += g.k.at; if (g.k.hint === 'G') { bonus += 0.05; oriented = true; } else if (g.k.hint) { bonus -= 0.05; if (g.k.hint !== 'x') viol++; } if (!g.k.sign && g.v < 0) bonus -= 0.02; if (g.k.sign) oriented = true; }
      if (r) { put('R', r.v, ulp(r.k), 'f'); used++; late += r.k.at; if (r.k.hint === 'R') bonus += 0.05; else if (r.k.hint === 'x') bonus -= 0.08; if (!r.k.sign && r.v < 0) bonus -= 0.02; }
      // 수익률의 부호('+'/'-')는 어느 쪽이 매입이고 어느 쪽이 평가인지 알려 주지만, 그 수익률이 식에 빈틈없이 맞았을 때만 믿어요(느슨하게 맞은 것은 아래쪽의 딴 퍼센트일 수 있어요)
      var rSign = !!(r && r.k.sign);
      if (q.hint && q.hint !== 'Q' && q.hint !== 'x') viol++;
      // 수량 × 단가 = 금액 (짝으로 들어온 것은 이미 맞춰 본 것)
      if (cs && cs.u && cs.t) { pass++; qpass++; if (cs.s) { strong++; pair++; } score += cs.s ? 1 : 0.6; dq = Math.min(dq, (q.n * ulp(cs.u) + ulp(cs.t)) / cs.u.n); } else if (k.A !== undefined) put('C', k.Q * k.A, k.Q * e.A, 'p'); else if (k.C !== undefined) put('A', k.C / k.Q, e.C / k.Q, 'i');
      if (vs && vs.u && vs.t) { pass++; qpass++; if (vs.s) { strong++; pair++; } score += vs.s ? 1 : 0.6; dq = Math.min(dq, (q.n * ulp(vs.u) + ulp(vs.t)) / vs.u.n); } else if (k.P !== undefined) put('V', k.Q * k.P, k.Q * e.P, 'p'); else if (k.V !== undefined) put('P', k.V / k.Q, e.V / k.Q, 'i');
      // 식이 수량에 기대는지: 화면에서 읽은 값끼리만 맞는 식은 수량을 검산해 주지 않아요
      function mix(a, b) { return a === b ? a : 'm'; }
      var costHow = cs && cs.t ? 'screen' : k.C !== undefined ? 'avg' : '', gTok = !!g;
      // 매입금액이 뒷받침되는지(backed): 수량이 맞아도, 종목 아래에 딸려 온 딴 숫자가 느슨한 식에 우연히 맞으면 엉뚱한 매입금액이 나올 수 있어요.
      //  · 화면의 매입금액이 수량 × 매입 단가로 맞아떨어짐  · 매입 쪽 숫자에 그 뜻의 칸 이름이 붙음
      //  · 평가금액 − 매입금액 = 손익이 반올림 범위 안에서 맞음(수수료를 봐주지 않고)  · 손익 ÷ 매입금액 = 수익률이 반올림 범위 안에서 맞고 수익률이 0에 가깝지 않음
      // 가운데 하나는 있어야 해요. 없으면 수량만 내놓아요(finishAny)
      var backed = !!(cs && cs.u && cs.t) || !!(cs && ((cs.t && cs.t.hint === 'C') || (cs.u && cs.u.hint === 'A')));
      // 평가금액 − 매입금액 = 손익 (손익에서 수수료·세금을 미리 뺀 앱이 있어 매입금액의 0.5%까지는 봐줘요. 적힌 손익이 더 큰 쪽으로는 안 봐줘요 — grid.js 의 feeOk)
      if (k.V !== undefined && k.C !== undefined) {
        if (k.G !== undefined) {
          var d = Math.abs(k.V - k.C - k.G), tight = e.V + e.C + e.G;
          if (!MT.Grid.feeOk(k.V - k.C - k.G, tight, k.C, k.G)) return null;
          pass++; score += d <= tight ? 1 : 0.6;
          if (gTok) gOk = true;
          if (d <= tight && gTok) backed = true;
          if (qd.V !== 'f' || qd.C !== 'f') { qpass++; if (d <= tight && tight <= 0.002 * k.C) strong++; pin(d <= tight ? tight : tight + 0.005 * k.C, r0.r3, r1.r3); }
        } else put('G', k.V - k.C, e.V + e.C, mix(qd.V, qd.C));
      } else if (k.G !== undefined && k.V !== undefined) { put('C', k.V - k.G, e.V + e.G, mix(qd.V, qd.G)); put('A', k.C / k.Q, 0, 'm'); costHow = 'pnl'; }
      else if (k.G !== undefined && k.C !== undefined) { put('V', k.C + k.G, e.C + e.G, mix(qd.C, qd.G)); put('P', k.V / k.Q, 0, 'm'); }
      // 손익 ÷ 매입금액 = 수익률
      if (k.R !== undefined) {
        if (k.G !== undefined && k.C > 0) {
          // 손익이 화면에 없어 계산한 값이면(평가금액 − 매입금액) 수수료·세금만큼 어긋날 수 있어 0.35%p 까지 봐줘요(어림으로 맞은 식)
          var want = 100 * k.G / k.C, tolR = Math.max(0.6 * e.R, 0.012) + 100 * (e.G / k.C + Math.abs(k.G) * e.C / (k.C * k.C)), offR = Math.abs(want - k.R);
          // 매입금액을 '평가금액 − 손익'으로 구했을 때: 손익에서 수수료·세금을 미리 뺀 앱이면 그만큼(약 0.3%) 매입금액이 크게 나와, 다시 계산한 수익률이 조금 작게(0에 더 가깝게) 나와요
          var feeR = costHow === 'pnl' && Math.abs(want) < Math.abs(k.R) ? Math.abs(k.R) * 0.005 : 0;
          if (offR > tolR + feeR + (gTok || want < k.R ? 0 : 0.35)) return null;
          pass++; score += offR <= tolR ? 1 : 0.6;
          if (gTok) gOk = true;
          if (rSign && offR <= tolR) oriented = true;
          // 수익률이 반올림 범위 안에서 맞았을 때: 손익에 부호나 칸 이름이 있으면(목록 화면의 '+710 (0.2%)') 그대로 믿고,
          // 부호도 칸 이름도 없는 숫자를 손익으로 본 것이면 수익률이 뚜렷해야(반올림 범위의 60배 이상) 믿어요 — 아래쪽의 작은 딴 숫자와 작은 퍼센트가 우연히 맞기 쉬워서요.
          // 손익을 계산한 값(평가금액 − 매입금액)이면 수익률이 반올림 범위의 2배 이상이면 돼요
          if (offR <= tolR && (gTok ? (g.k.sign || g.k.hint === 'G' || Math.abs(k.R) >= 60 * tolR) : Math.abs(k.R) >= 2 * tolR)) backed = true;
          if (offR <= tolR && gTok && Math.abs(k.R) >= 60 * tolR) rTight = true;
          // 수익률이 0에 가까우면(손익이 아주 작으면) 이 식은 매입금액이 얼마든 맞아 보여요 → 수익률이 반올림 범위의 60배는 넘어야 '빈틈없이 맞은 식', 2배도 안 되면 수량 검산으로 치지 않아요
          if (!(qd.G === qd.C && (qd.G === 'f' || qd.G === 'p')) && Math.abs(k.R) >= 2 * tolR) { qpass++; if (offR <= tolR && Math.abs(k.R) >= 60 * tolR) strong++; pin(offR <= tolR ? tolR : tolR + feeR + (gTok ? 0 : 0.35), r0.r4, r1.r4); }
        } else if (k.V !== undefined && k.C === undefined && 100 + k.R > 0) { put('C', k.V / (1 + k.R / 100), k.V * e.R / 100, qd.V); costHow = 'rate'; backed = true; if (rSign) oriented = true; } // 수익률만으로 어림한 매입금액('어림'으로 표시해요)
        else if (k.C !== undefined && k.V === undefined) { put('V', k.C * (1 + k.R / 100), k.C * e.R / 100, qd.C); if (rSign) oriented = true; }
      }
      if (!(k.C === undefined || k.C > 0) || !(k.V === undefined || k.V >= 0)) return null;
      // 수량 × 단가는 뒤집어도 같은 값이라(10 × 150,000 = 150,000 × 10) 식만으로는 어느 쪽이 수량인지 몰라요.
      // 그 종목의 기준가와 비슷한 쪽이 단가예요. 기준가를 모르면 단가가 수량보다 큰 쪽을 조금 더 믿어요
      // (기준가는 며칠 지난 값이라, 같은 수량 안에서 '매입 쪽이냐 평가 쪽이냐'를 가리는 데는 쓰지 않아요 — 그건 식과 칸 이름으로만)
      // 단가는 '수량 × 단가 = 금액'으로 맞춰 본 짝의 것을 먼저 봐요(짝 없이 혼자 끼어든 숫자가 기준가와 비슷하다고 점수를 주지 않게)
      var unit = vs && vs.u && vs.t ? k.P : cs && cs.u && cs.t ? k.A : k.P !== undefined ? k.P : k.A, refs = ctx.refs || [], rb = 0, near = false, x;
      if (unit > 0 && refs.length) {
        rb = -0.25;
        for (x = 0; x < refs.length; x++) { var off = Math.abs(Math.log(unit / refs[x])); rb = Math.max(rb, off <= 0.92 ? 0.25 * (1 - off / 0.92) : off <= 2.3 ? 0 : -0.25); if (off <= 0.22 && k.P !== undefined) near = true; }
      } else if (unit > 0 && ctx.about > 0 && units.length) {
        // 수량이 적혀 있는 코인: 뒤의 숫자들이 한 개 값인지 전체 금액인지는 어림값에 가까운 쪽으로(어림값은 몇 달 지난 값일 수 있어 넓게 봐요)
        var far = Math.abs(Math.log(unit / ctx.about)); rb = far <= 2.3 ? 0.25 * (1 - far / 2.3) : far <= 3.9 ? 0 : -0.25;
      } else if (unit > k.Q) rb = 0.06;
      // 코인: 기준가가 없어서 수량과 단가를 뒤바꿔 본 풀이도 똑같이 맞아요. 수량이라고 적혀 있지 않으면 어림값·칸 이름·소수 자릿수로 가려요.
      // 분명히 뒤바뀐 풀이는 버리고, 가릴 수 없으면(vague) 바로 넣지 않고 지금 시세로 다시 봐요. 매입 쪽과 평가 쪽 두 짝이 같은 수량으로 맞으면 뒤바꿔 볼 수 없으니 분명해요
      var vague = false, uu = !ctx.coin || units.length ? null : vs && vs.u && vs.t ? vs.u : cs && cs.u && cs.t ? cs.u : (vs && vs.u) || (cs && cs.u) || null;
      if (uu && unit > 0 && !(cs && cs.u && cs.t && vs && vs.u && vs.t && cs.u.n !== vs.u.n)) {
        var lean = MT.Grid.leaning(unit, unit * k.Q / uu.n, ctx.about) + 3 * (names(q, 'Q') + names(uu, 'AP')) + long(q) - long(uu);
        if (lean <= -5 || (ctx.about > 0 && Math.abs(Math.log(unit / ctx.about)) > 5.5)) return null;
        vague = lean < 5;
        if (!vague && uu.n >= 50 * ulp(uu)) near = true;
        rb = Math.max(-0.25, Math.min(0.25, lean / 20));
      }
      // 수량이 적힌 자릿수까지 식으로 잡히는지. 소수 셋째 자리 아래까지 적힌 수량(코인 0.01234567개, 소수점 주식)은 원 단위 금액으로 끝자리까지 가릴 수 없어요 —
      // 식이 수량을 0.1% 안으로 잡아 주면 돼요(그 안에서 틀리게 읽혀도 금액으로는 반올림 범위 안의 차이)
      return { k: k, pass: pass, qpass: qpass, strong: strong, pair: pair, pinned: dq <= 0.5 * step || (q.dec >= 3 && dq <= q.n * 1e-3), oriented: oriented, rTight: rTight, viol: viol, near: near, backed: backed, gOk: gOk, score: score + bonus + used * 0.001 - late * 0.006, rb: rb, vague: vague, flip: uu ? uu.n : 0, costHow: costHow, q: q,
        uses: [q, cs && cs.u, cs && cs.t, vs && vs.u, vs && vs.t, g && g.k, r && r.k] };
    }
    var unitQty = units.length > 0, usd = toks.some(function (t) { return t.unit === 'usd'; });
    if (!all.length) {
      // 식으로 맞춰 볼 것이 없어요. 단위가 붙은 수량이 있으면 그것만(확인은 사용자에게)
      // 표 머리글의 '보유수량' 자리에 온 숫자도 식이 하나도 없을 때는 수량으로 채워 둬요(머리글과 숫자의 순서가 어긋났을 수 있어 확인은 꼭 받아요)
      var hq = unitQty ? qc[0] : headQ();
      return hq ? { qty: hq.n, pass: 0, qpass: 0, strong: 0, pair: 0, pinned: false, left: toks.length - 1, unitQty: unitQty, headQ: !unitQty, amb: false, usd: usd } : null;
    }
    function headQ() {
      if (!toks.length || !toks.every(function (t) { return t.hint && suits(t, t.hint); })) return null;
      var f = toks.filter(function (t) { return t.hint === 'Q' && t.top && t.n > 0 && !t.sign; });
      return f.length === 1 && !(ctx.refs || []).some(function (x) { return f[0].n * x >= 1e10; }) ? f[0] : null;
    }
    // 어느 수량인지: 식 점수 + 기준가 점수. 그 수량 안에서의 풀이(매입 쪽·평가 쪽)는 식 점수만으로
    all.sort(function (a, b) { return (b.score + b.rb) - (a.score + a.rb); });
    // 식 점수가 똑같으면 먼저 맞춰 본 풀이(금액 하나뿐일 때 그것을 평가금액으로 본 쪽)를 골라요. 기준가 점수는 여기서 쓰지 않아요
    // (다만 한 주 값이 기준가의 열 배 넘게 벗어난 풀이는 빼요: '현재가 · 오늘 등락 · 등락률'을 '평가금액 · 손익 · 수익률'로 본 것)
    var top = all[0], best = top, amb = false, costAmb = false;
    all.forEach(function (h) { if (Math.abs(h.k.Q - top.k.Q) <= 1e-9 && !(h.rb < 0 && top.rb >= 0) && (h.score > best.score + 1e-9 || (Math.abs(h.score - best.score) <= 1e-9 && h.seq < best.seq))) best = h; });
    all.forEach(function (h) {
      if (h === best) return;
      // 점수가 거의 같은 다른 풀이: 수량이 다르면 못 믿어요. 매입금액만 다르면(단가·금액 한 짝이 매입 쪽인지 평가 쪽인지 모를 때) 매입금액을 비워요
      if (Math.abs(h.k.Q - best.k.Q) > 1e-9) { if ((top.score + top.rb) - (h.score + h.rb) < 0.12) amb = true; return; }
      if (best.score - h.score >= 0.04) return;
      var c1 = best.k.C, c2 = h.k.C;
      if ((c1 === undefined) !== (c2 === undefined) || (c1 !== undefined && Math.abs(c1 - c2) > Math.max(2, c1 * 0.002))) costAmb = true;
    });
    // 매입 쪽과 평가 쪽이 뒤바뀐 풀이도 식으로는 맞을 수 있어요(손익의 부호만 반대). 그래서 매입금액·평가금액은
    //  · 방향을 뒷받침하는 것(손익·수익률의 '+'/'-' 부호, 뜻이 맞는 칸 이름, 또는 화면의 손익 ÷ 매입금액 = 수익률이 빈틈없이 맞음 — 뒤바꾸면 수익률이 달라져요)이 있고
    //  · 칸 이름과 어긋나게 쓴 숫자가 없고
    //  · 뒤바뀐 풀이가 고른 풀이보다 식 반 개 넘게 덜 맞을 때만 내놓아요. 아니면 수량만 내놓아요
    if (best.k.C !== undefined && best.k.V !== undefined) {
      if (!(best.oriented || best.rTight) || best.viol > 0) costAmb = true;
      all.forEach(function (h) {
        if (h === best || Math.abs(h.k.Q - best.k.Q) > 1e-9 || h.k.C === undefined || h.k.V === undefined) return;
        var tolM = Math.max(2, best.k.C * 0.006);
        if (Math.abs(h.k.C - best.k.V) <= tolM && Math.abs(h.k.V - best.k.C) <= tolM && Math.abs(best.k.C - best.k.V) > tolM && h.score >= best.score - 0.5) costAmb = true;
        // 부호 없이 적힌 손익(색으로만 보여 주는 앱): 매입금액이 화면에 없고 수익률이 0에 가까우면 이익으로 봐도 손해로 봐도 맞아요
        if (best.costHow === 'pnl' && h.uses[5] === best.uses[5] && best.uses[5] && !best.uses[5].sign && h.k.G === -best.k.G && Math.abs(h.k.C - best.k.C) > tolM / 3) costAmb = true;
      });
    }
    // 풀이가 설명하지 못한 숫자: 글자 읽기가 숫자 하나를 틀리게 읽으면 그 숫자는 어느 식에도 맞지 않아 남아요. 남은 숫자가 있으면 '확인됨'으로 치지 않아요.
    // (수량과 같은 값(주문 가능 수량), 딴 숫자로 표시된 것(오늘 등락·비중), 수익률을 이미 쓴 뒤의 퍼센트 하나(비중)는 남아도 괜찮아요)
    // '설명했다'는 것: 고른 풀이와 어긋나지 않는(수량·단가·금액이 같은) 풀이 하나가 그 숫자들을 한꺼번에 쓴 것(고른 풀이가 점수 때문에 안 쓴 숫자일 수 있어서 다른 풀이도 봐요).
    // 여러 풀이가 저마다 하나씩 쓴 것을 합치면 안 돼요: 비어 있는 매입단가 자리에 옆 종목의 숫자를 번갈아 넣어 보면 아무 숫자나 설명한 것이 돼요
    // 0.6%까지 봐주는 것은 한쪽이 계산한 값일 때뿐이에요(손익에서 수수료를 빼는 앱). 같은 뜻으로 화면의 다른 숫자를 썼다면 값이 같아야 해요 — 시가·고가·저가는 현재가와 비슷해서, 봐주면 아무 숫자나 설명한 것이 돼요
    var AT = { A: 1, C: 2, P: 3, V: 4 };
    function agrees(h) {
      if (Math.abs(h.k.Q - best.k.Q) > 1e-9) return false;
      return ['C', 'V', 'A', 'P'].every(function (f) {
        var a = best.k[f], b = h.k[f], t = best.uses[AT[f]], u = h.uses[AT[f]];
        return a === undefined || b === undefined || Math.abs(a - b) <= (t && u ? Math.max(ulp(t), ulp(u)) : Math.max(2, Math.abs(a) * 0.006));
      });
    }
    function leftOf(h) {
      var sparePct = best.k.R !== undefined ? 1 : 0, n = 0;
      toks.forEach(function (t) {
        if (h.uses.indexOf(t) >= 0 || t.hint === 'x' || day.indexOf(t) >= 0 || (!t.pct && Math.abs(t.n - best.k.Q) <= 1e-9)) return;
        // 같은 금액이 위아래로 두 번 적힌 것은 괜찮아요. 다만 그 값이 한 주 값으로도 볼 만하면(시세와 비슷하면) '현재가 = 평가금액'인 1주를 다른 수량으로 읽은 것일 수 있어 남는 숫자로 세요
        if (!t.pct && !t.sign && h.uses.some(function (u) { return u && !u.pct && u.n === t.n; }) && !(ctx.refs || []).some(function (x) { return t.n >= x * 0.5 && t.n <= x * 2; })) return;
        if (t.pct && sparePct > 0) { sparePct--; return; }
        // '오늘 등락 ▼2,220 · -2.65%': 현재가와 등락률에 맞으면 틀리게 읽힌 숫자가 아니라 오늘 오르내린 금액이에요
        if (!t.pct && best.k.P > 0 && toks.some(function (d) { return d.pct && h.uses.indexOf(d) < 0 && [1, -1].some(function (s) { var was = best.k.P - s * t.n; return was > 0 && Math.abs(100 * t.n / was - d.n) <= 0.6 * ulp(d) + 100 * ulp(t) / was; }); })) return;
        n++;
      });
      return n;
    }
    var left = leftOf(best);
    all.forEach(function (h) { if (left > 0 && h !== best && agrees(h)) left = Math.min(left, leftOf(h)); });
    // 뜻이 분명한 숫자끼리(같은 줄에 칸 이름이 붙은 '현재가'와 '평가금액', '평균단가'와 '매입금액') '수량 × 단가 = 금액'이 안 맞으면 셋 가운데 하나가 틀리게 읽힌 거예요.
    // 풀이는 안 맞는 숫자를 빼놓고도 수량이 안 들어간 식(현재가 ÷ 평균단가 = 수익률)으로 맞아 보일 수 있어서 따로 봐요
    function hardOne(role) { var f = plain.filter(function (t) { return t.hard && t.hint === role && !t.sign && t.n > 0 && t !== best.q; }); return f.length === 1 ? f[0] : null; }
    var conflict = false;
    [['A', 'C'], ['P', 'V']].forEach(function (pr) {
      var u = hardOne(pr[0]), t = hardOne(pr[1]);
      if (u && t && Math.abs(best.q.n * u.n - t.n) > best.q.n * ulp(u) + ulp(t) + (best.q.dec > 0 ? u.n * ulp(best.q) : 0) + 1e-9) conflict = true;
    });
    var k = best.k, out = { qty: k.Q, pass: best.pass, qpass: best.qpass, strong: best.strong, pair: best.pair, pinned: best.pinned, left: left, conflict: conflict, unitQty: unitQty, amb: amb, usd: usd, costHow: best.costHow, costBacked: best.backed, at: best.q.at, n: toks.length, vRead: !!best.uses[4], pRead: !!best.uses[3], roles: [],
      named: !!((best.uses[3] && best.uses[3].hint === 'P') || (best.uses[4] && best.uses[4].hint === 'V')) };
    // 칸마다의 뜻(단가 U · 금액 T · 수량 Q · 손익 G · 수익률 R)과, 매입 쪽·평가 쪽을 못 가려 비워 둔 금액도 검산에는 써요(v0: 화면에 적힌 평가금액, c0: 매입금액)
    best.uses.forEach(function (t, n) { if (t) out.roles[t.at] = 'QUTUTGR'.charAt(n); });
    if (best.uses[4]) out.v0 = k.V;
    if (k.C !== undefined) out.c0 = k.C;
    if (Math.abs(k.Q - 1) <= 1e-9 && !unitQty && best.q.hint !== 'Q') out.lone = true;
    if (best.vague) { out.vague = true; out.flip = best.flip; } // flip: 뒤바꿔 봤을 때의 수량
    out.gOk = best.gOk;
    out.pctLeft = toks.filter(function (t) { return t.pct && best.uses.indexOf(t) < 0; }).length;
    if (k.C !== undefined && !costAmb) out.cost = k.C;
    if (k.V !== undefined && !costAmb) out.value = k.V;
    if (k.P !== undefined) out.price = k.P;
    if (k.A !== undefined) out.avg = k.A;
    if (costAmb) out.costHow = '';
    return out;
  }

  // ---- 종목 줄 찾기 -----------------------------------------------------------------
  var COIN_PAGE = /업비트|빗썸|코인원|코빗|고팍스|UPBIT|BITHUMB|매수평균가|원화\s?마켓|보유\s?KRW|\bKRW\b|(?:보유|내)\s?코인|코인\s?(?:잔고|자산|목록)/i;
  var BROKERS = [
    ['토스증권', /토스\s?증권/], ['미래에셋증권', /미래에셋|M-?STOCK/i], ['삼성증권', /삼성증권|mPOP/i], ['NH투자증권', /NH투자|나무증권|QV/], ['한국투자증권', /한국투자|한투/], ['KB증권', /KB증권|M-?able/i],
    ['신한투자증권', /신한투자|신한\s?SOL\s?증권/], ['카카오페이증권', /카카오페이\s?증권/], ['하나증권', /하나증권/], ['대신증권', /대신증권|크레온/], ['메리츠증권', /메리츠증권/], ['키움증권', /키움|영웅문/],
    ['유안타증권', /유안타/], ['한화투자증권', /한화투자/], ['교보증권', /교보증권/], ['현대차증권', /현대차증권/], ['유진투자증권', /유진투자/], ['빗썸', /빗썸|bithumb/i], ['코인원', /코인원/], ['코빗', /코빗/], ['업비트', /업비트|upbit/i]
  ];
  // 미국 종목 기호와 글자가 같지만 증권 앱 화면에 흔히 나오는 낱말(계좌 종류·메뉴): 기호만 덩그러니 있을 때는 종목으로 보지 않아요
  var NOT_TICKER = /^(?:ISA|IRP|CMA|ETF|ETN|ELS|DLS|RP|MMF|KRW|USD|HTS|MTS|AI|IT|TOP|NEW|HOT|BEST|MY|ALL|NOW|CASH|OPEN|DAY|NEWS|LIVE|PLUS|PRO|MAX|MINI|ONE|VIP|OK|ON|OFF|TV|APP|PC|ID|PW|QR|FAQ|TR|PR|BUY|SELL|QTY|COST|LAST|HIGH|LOW|VOL|EPS|PER|PBR|ROE|KOSPI|KOSDAQ|NASDAQ|NYSE|AMEX)$/;
  // 기호가 안 보여도 이름만으로 코인인 줄 아는 것들
  var FAMOUS = /^(?:비트코인|이더리움|리플|엑스알피|솔라나|도지코인|에이다|트론|폴카닷|체인링크|비트코인캐시|이더리움클래식|시바이누|스텔라루멘|아발란체|수이|페페|헤데라|테더|유에스디코인|BITCOIN|ETHEREUM|SOLANA|DOGECOIN|CARDANO)/;
  var KR_CODE = /^A?(\d[0-9A-Z]{4}\d|\d{5}[0-9A-Z])$/; // 국내 종목 코드 여섯 자리(새로 생긴 코드에는 영문이 섞여요)
  /**
   * 이름 앞에 붙은 글이 꼬리표·순번·종목 코드('005930 삼성전자')·기호('AAPL 애플')뿐인지(문장 한가운데의 종목 이름은 보유 종목이 아니에요).
   * 돌려줌: null(아님) 또는 { nums: 앞에 붙은 숫자들, list: 코드·기호로 좁힌 종목들 }
   */
  function leadOf(text, list, book) {
    var out = { nums: [], list: list }, ok = true;
    scan(str(text).replace(/[·•★☆●○■□▶▷:]/g, ' ')).forEach(function (x) {
      if (x.t === 'x') { if (!KR_CODE.test(x.text)) ok = false; else narrow(x.text.replace(/^A/, '')); return; }
      if (x.t === 'n') { if (/^\d{6}$/.test(x.raw) && list.some(function (e) { return e.code === x.raw; })) narrow(x.raw); else out.nums.push(x); return; }
      if (TAGS.test(x.text) || /^\d{1,3}[.)]$/.test(x.text) || !/[0-9A-Za-z가-힣]/.test(x.text)) return;
      if (KR_CODE.test(x.text)) { narrow(x.text.replace(/^A(?=.{6}$)/, '')); return; }
      if (/^[A-Z][A-Z0-9.]{0,6}$/.test(x.text) && narrow(x.text.replace(/\.(?:O|N|K|OQ|US)$/, ''))) return;
      ok = false;
    });
    function narrow(c) { var hit = out.list.filter(function (e) { return e.code === c; }); if (hit.length) out.list = hit; return hit.length > 0; }
    return ok ? out : null;
  }
  /** 이름 뒤에 긴 글이 이어지면(뉴스 제목 등) 보유 종목 줄이 아니에요 */
  function okTail(items) {
    var extra = 0;
    wordsOf(items).forEach(function (w) { if (!TAGS.test(w) && !labelIn(w) && !KR_CODE.test(w) && !/^[A-Z][A-Z0-9.]{0,6}$/.test(w)) extra += nkey(w).length; });
    return extra <= 2;
  }
  // ETF 이름 맨 앞의 상표: 글자 읽기가 O와 0, I와 l·1을 자주 헷갈려요('K0DEX 200', 'TlGER 미국S&P500')
  var BRANDS = {};
  ['KODEX', 'TIGER', 'ACE', 'RISE', 'SOL', 'PLUS', 'KBSTAR', 'ARIRANG', 'HANARO', 'KOSEF', 'KIWOOM', 'KOACT', 'TIMEFOLIO', 'TIME', 'WON', 'FOCUS', 'UNICORN', 'BNK', 'MASTER', 'TREX', 'KINDEX'].forEach(function (b) { BRANDS[canon(b)] = b; });
  // 이름을 바꾼 상표: 예전 이름으로 적힌 화면이면 새 이름으로 찾아요
  var OLD_BRAND = { KBSTAR: 'RISE', ARIRANG: 'PLUS', KINDEX: 'ACE', KOSEF: 'KIWOOM', TIMEFOLIO: 'TIME', KTOP: '1Q', WOORI: 'WON' };
  function canon(s) { return s.toUpperCase().replace(/0/g, 'O').replace(/[1L|!]/g, 'I').replace(/5/g, 'S').replace(/8/g, 'B'); }
  function fixBrand(line) {
    return str(line).replace(/(^|[\s(\[])([A-Za-z0-9|!]{3,9})(?=[\s가-힣]|$)/g, function (m, a, w) {
      var b = /[A-Z]/.test(w) && /[0-9a-z|!]/.test(w) ? BRANDS[canon(w)] : '';
      return b ? a + b : m;
    });
  }
  function newBrand(line, book, mode) {
    var m = /^(\s*)(KBSTAR|ARIRANG|KINDEX|KOSEF|TIMEFOLIO|KTOP|WOORI)(?=[\s가-힣A-Z0-9])/i.exec(line);
    if (!m) return null;
    var t = m[1] + OLD_BRAND[m[2].toUpperCase()] + line.slice(m[0].length), f = book.find(t, { mode: mode });
    return f && f.from === m[1].length ? { text: t, m: f } : null;
  }
  // 증권 앱 이름이 그대로 미국 종목 이름인 것: 화면 맨 위의 앱 제목이면 보유 종목이 아니에요
  var APP_TITLE = /^(?:INTERACTIVEBROKERS|인터랙티브브로커스|ROBINHOOD|로빈후드|COINBASE|코인베이스|CHARLESSCHWAB|SCHWAB|찰스슈왑|SOFI|소파이|WEBULL|위불|ETORO|이토로|FUTU|MOOMOO|TOSS)/;
  /**
   * 줄들에서 종목 줄을 찾아요. 돌려줌: [{ line, list: [종목 후보…], cut: 잘린 이름인지, name: 화면에 적힌 이름, rest: 같은 줄의 나머지 글, also: 이름의 나머지가 있는 줄, weak }]
   */
  function anchors(lines, info, book, mode) {
    var out = [], taken = {}, i, j;
    // 숫자 없이 글자만 있는 줄(칸 이름만 있는 줄은 빼고)
    function textOnly(k) { return !taken[k] && info[k].nums.length === 0 && info[k].raw.length >= 1 && !info[k].labelOnly; }
    function exact(k) {
      var line = lines[k], m = book.find(line, { mode: mode }), nb = !m ? newBrand(line, book, mode) : null;
      if (nb) { line = nb.text; m = nb.m; }
      if (!m || TAGS.test(line.slice(m.from, m.to))) return null;
      var lead = leadOf(line.slice(0, m.from), m.list, book);
      if (!lead) return null;
      var rest = line.slice(m.to), ri = scan(rest), code = /(?:^|[\s(])A?(\d[0-9A-Z]{5})(?=[\s)]|$)/.exec(rest), by = code ? lead.list.filter(function (e) { return e.code === code[1]; }) : [];
      return okTail(ri) ? { m: { list: by.length ? by : lead.list, from: m.from, to: m.to }, line: line, rest: rest, items: ri, lead: lead.nums } : null;
    }
    /** 이름이 한두 글자 틀리게 읽힌 것 같은 줄('삼섬전자'): 숫자 앞의 글이 어느 종목 이름과 글자 한두 개만 다르고 바로 숫자가 이어질 때 */
    function almost(k) {
      var head = headText(info[k]);
      if (head.key.length < 3 || !/[가-힣]{2}|[A-Z]{5}/.test(head.key) || /증권|은행|투자$|메뉴/.test(head.text) || NOT_NAME.test(head.text)) return null;
      if (!info[k].nums.length && !(k + 1 < lines.length && (info[k + 1].nums.length || (k + 2 < lines.length && info[k + 2].nums.length)))) return null;
      var f = book.near(head.text, { mode: mode }), cn = null;
      // 코인 이름('이더리움')을 글자가 비슷한 주식('이퀼리움')으로 보지 않아요
      if (f && mode === 'stock' && (book.lookup(head.text, 'coin').length || ((cn = book.near(head.text, { mode: 'coin' })) && cn.d < f.d))) return null;
      return f && f.list.length <= 4 ? { list: f.list, text: head.text, items: head.rest } : null;
    }
    /**
     * 코인 이름과 기호가 같이 적힌 줄('썬 SUN' · 'KAIA 카이아' · '펄(PRL)'): 둘이 같은 코인을 가리키면 이름이나 기호가 한 글자여도 확실해요.
     * 돌려줌: null 또는 { e: 코인, name: 화면의 이름, rest: 그 뒤의 글 }
     */
    function coinPair(line) {
      var ws = [], j, z, k, e;
      line.replace(/[0-9A-Za-z가-힣]+/g, function (w, at) { ws.push({ w: w, at: at, to: at + w.length }); return w; });
      if (ws.length > 1 && /^\d{1,3}$/.test(ws[0].w)) ws.shift(); // 순번
      function text(a, b) { return line.slice(ws[a].at, ws[b].to); }
      function its(s) { s = nkey(s); return !!s && (s === e.k1 || s === e.k2 || s === e.k3); }
      for (j = 0; j < Math.min(ws.length, 6); j++) {
        if (!/^[0-9A-Z]{1,10}$/.test(ws[j].w) || !(e = book.code(ws[j].w, 'coin'))) continue;
        if (j && its(text(0, j - 1))) return { e: e, name: text(0, j - 1), rest: line.slice(ws[j].to).replace(/^\s*\/\s*KRW\b/, '') };
        if (!j) for (z = Math.min(ws.length - 1, 5); z > 0; z--) if (its(text(1, z))) return { e: e, name: text(1, z), rest: line.slice(ws[z].to) };
      }
      return null;
    }
    for (i = 0; i < lines.length; i++) {
      if (taken[i]) continue;
      var line = lines[i], it = info[i];
      if (i < 4 && /(^|\s)\d{1,2}:\d{2}(\s|$)/.test(line)) continue; // 맨 위 상태 표시줄(통신사 이름·시각)
      if (mode === 'coin') {
        var cp = coinPair(line), two = !cp && textOnly(i) && i + 1 < lines.length && textOnly(i + 1) ? coinPair(line + ' ' + lines[i + 1]) : null;
        if (two && nkey(two.rest)) two = null; // 두 줄이 이름과 기호뿐일 때만
        if (cp || two) {
          var cc = cp || two, ca = { line: i, list: [cc.e], cut: false, name: cc.name, rest: cc.rest, items: scan(cc.rest), pair: true };
          if (two) { ca.also = i + 1; taken[i + 1] = 1; }
          out.push(ca); taken[i] = 1; continue;
        }
      }
      var x = exact(i);
      // 영문 이름이 기호와 같은 코인(XRP·SUI·CELO…)의 '1,000 XRP'는 이름 줄이 아니라 수량 줄이에요: 그 코인의 이름이 이미 나왔으면 숫자 줄로 둬요
      if (x && mode === 'coin' && x.lead.length && x.m.list.length === 1 && nkey(x.line.slice(x.m.from, x.m.to)) === x.m.list[0].code && out.some(function (a) { return a.list.length === 1 && a.list[0] === x.m.list[0]; })) continue;
      if (x) {
        // 이름 앞의 숫자: 하나뿐인 작은 정수는 순번('1 삼성전자')이라 버리고, 나머지는 이 종목의 값(표의 윗줄이 이름 앞에 읽힌 것)
        var lead = x.lead;
        line = x.line;
        if (lead.length === 1 && lead[0].n <= 999 && !lead[0].dec && !lead[0].unit && !lead[0].sign && !lead[0].pct) lead = [];
        var an = { line: i, list: x.m.list, cut: false, name: line.slice(x.m.from, x.m.to), rest: x.rest, items: x.items, lead: lead };
        // 이름이 줄의 끝까지이고 바로 아랫줄과 이으면 더 긴 이름이 될 때('KODEX 미국S&P500' 아래 '(H)')는 긴 쪽
        if (!x.rest.trim() && i + 1 < lines.length && textOnly(i + 1) && lines[i + 1].length <= 14) {
          var longer = book.lookup(line.slice(x.m.from) + lines[i + 1], mode);
          if (longer.length) { an.list = longer; an.name = line.slice(x.m.from) + ' ' + lines[i + 1]; an.also = i + 1; taken[i + 1] = 1; }
        }
        out.push(an); taken[i] = 1; continue;
      }
      // 괄호 속 종목 코드나 A005930
      var cm = mode === 'stock' ? /(?:\(|\bA)(\d{5}[0-9A-Z])\)?(?![0-9A-Z])/.exec(line) : null, ce = cm ? book.code(cm[1], 'stock') : null;
      if (ce && ce.market === 'KR') { out.push({ line: i, list: [ce], cut: false, name: ce.name, rest: line.slice(cm.index + cm[0].length), items: scan(line.slice(cm.index + cm[0].length)), byCode: true }); taken[i] = 1; continue; }
      if (mode === 'stock') {
        // 영문 기호 줄: 'MSFT' · 'MSFT 12 $4,410.00'. 한두 글자 기호는 그 줄에 기호만 있을 때만
        var w = wordsOf(it.items), tk = w.length ? w[0] : '';
        var te = /^[A-Z][A-Z0-9]{0,4}(?:\.[A-Z])?$/.test(tk) && !NOT_TICKER.test(tk) && it.items[0].t === 'w' && it.items[0].text === tk ? book.code(tk, 'stock') : null;
        if (te && te.market === 'US' && (tk.length >= 3 || w.length === 1) && w.slice(1).every(function (y) { return /^[a-z .,'’:;_~^=+*\-]{1,12}$/.test(y) || labelIn(y) || TAGS.test(y); })) {
          out.push({ line: i, list: [te], cut: false, name: tk, rest: line, items: it.items.slice(1), weak: true, ticker: true }); taken[i] = 1; continue;
        }
      }
      if (!textOnly(i) && it.nums.length && it.items[0].t === 'w' && it.name.length >= 3) {
        var al = almost(i);
        if (al) { out.push({ line: i, list: al.list, cut: false, name: al.text, rest: '', items: al.items, fuzzy: true }); taken[i] = 1; }
        continue;
      }
      if (!textOnly(i) || it.name.length < 3) continue;
      // 이름이 잘린 줄('ACE 미국빅테크TOP7 Pl...')
      var cutM = /^(.*?)\s*\.{2,}\s*$/.exec(line), pf = cutM && nkey(cutM[1]).length >= 4 ? book.prefix(cutM[1], mode, 6) : [];
      if (pf.length) { out.push({ line: i, list: pf, cut: true, name: cutM[1].trim(), rest: '', items: [] }); taken[i] = 1; continue; }
      // 두 줄로 꺾인 이름: 아래 몇 줄 안의 글자 줄과 이으면 목록의 이름이 될 때(아랫줄이 그것만으로 다른 종목 이름이어도 이은 쪽이 맞아요)
      var joined = false;
      for (j = i + 1; j <= Math.min(lines.length - 1, i + 8) && !joined; j++) {
        if (!textOnly(j)) continue;
        var both = book.lookup(line + lines[j], mode), cut2 = !both.length && /\.{2,}\s*$/.test(lines[j]) ? book.prefix(line + lines[j].replace(/\.{2,}\s*$/, ''), mode, 4) : [];
        if (both.length || cut2.length) { out.push({ line: i, list: both.length ? both : cut2, cut: !both.length, name: (line + ' ' + lines[j]).replace(/\s*\.{2,}\s*$/, ''), rest: '', items: [], also: j }); taken[i] = 1; taken[j] = 1; joined = true; }
        else if (exact(j)) break; // 아랫줄이 다른 종목이면 거기서 멈춰요
      }
      if (joined) continue;
      // 말줄임표 없이 잘린 이름: 그 글자들로 시작하는 종목이 딱 하나일 때만
      if (it.name.length >= 5 && !(mode === 'coin' && book.code(it.name, 'coin'))) { var one = book.prefix(line, mode, 2); if (one.length === 1) { out.push({ line: i, list: one, cut: true, name: line.trim(), rest: '', items: [] }); taken[i] = 1; continue; } }
      var near = almost(i);
      if (near) { out.push({ line: i, list: near.list, cut: false, name: near.text, rest: '', items: [], fuzzy: true }); taken[i] = 1; }
    }
    // 이름을 못 찾은 코인도 수량 옆의 기호('26,387.6 RE')로 알 수 있어요. 그 코인의 이름이 따로 적힌 줄('리')이 있으면 확실하고, 바로 위의 이름 줄이 조금 다르게 읽혔으면(그 줄에 다른 뜻이 없을 때) 물어봐요
    if (mode === 'coin') for (i = 0; i < lines.length; i++) info[i].nums.forEach(function (t) {
      var e = t.sym && t.n > 0 && !t.sign && !t.pct ? book.code(t.sym, 'coin') : null, k, at = -1;
      if (!e || out.some(function (a) { return a.list.indexOf(e) >= 0; })) return;
      function own(n) { var s = nkey(lines[n]); return s === e.k1 || s === e.k2 || s === e.k3; }
      for (k = 0; k < lines.length; k++) if (textOnly(k) && own(k) && (at < 0 || k < i)) at = k;
      if (at >= 0) { out.push({ line: at, list: [e], cut: false, name: lines[at].trim(), rest: '', items: [] }); taken[at] = 1; return; }
      for (k = i - 1; k >= Math.max(0, i - 8) && !taken[k] && at < 0; k--) if (textOnly(k)) at = k;
      if (at < 0 || NOT_NAME.test(info[at].raw) || COIN_PAGE.test(lines[at]) || info[at].name.length > 14) return;
      out.push({ line: at, list: [e], cut: false, name: lines[at].trim(), rest: '', items: [], fuzzy: true }); taken[at] = 1;
    });
    // 이름이 한 글자인 코인('리' · '썬'): 다른 코인이 있는 화면에서 그 글자만 있는 줄 바로 아래에 칸 이름이나 숫자가 이어질 때만. 그래도 늘 한 번은 물어봐요(weak)
    if (mode === 'coin' && out.length) for (i = 0; i + 1 < lines.length; i++) {
      var tiny = textOnly(i) && info[i].raw.length === 1 && (info[i + 1].nums.length || info[i + 1].labelOnly) ? book.tiny(info[i].raw) : null;
      if (tiny && !out.some(function (a) { return a.list.indexOf(tiny) >= 0; })) { out.push({ line: i, list: [tiny], cut: false, name: lines[i].trim(), rest: '', items: [], weak: true, tiny: true }); taken[i] = 1; }
    }
    out.sort(function (a, b) { return a.line - b.line; });
    // 기호 줄 바로 아래에 같은 종목의 이름 줄이 또 있으면 하나로
    return out.filter(function (a, k) {
      var p = out[k - 1];
      if (p && p.list.length === 1 && a.list.indexOf(p.list[0]) >= 0 && a.line - p.line <= 2 && !between(info, p, a)) { p.items = p.items.concat(a.items); p.also2 = a.line; if (!a.weak) p.weak = false; return false; }
      return true;
    });
  }
  /** 줄 맨 앞의 글(첫 숫자 앞까지)과 그 뒤 */
  function headText(it) {
    var w = [], k = 0;
    while (k < it.items.length && it.items[k].t !== 'n') { if (it.items[k].t === 'w' && !TAGS.test(it.items[k].text)) w.push(it.items[k].text); k++; }
    return { text: w.join(' '), key: nkey(w.join('')), rest: it.items.slice(k) };
  }
  function between(info, a, b) { var n = a.items.filter(function (x) { return x.t === 'n'; }).length, k; for (k = a.line + 1; k < b.line; k++) n += info[k].nums.length; return n > 0; }

  // ---- 화면 한 장 읽기 ---------------------------------------------------------------
  // 산 날·판 날의 기록(체결·주문·거래·배당 내역): 여기 적힌 수량은 가진 수량이 아니에요
  var TRADES = /(?:체결|주문|거래|매매|매수|매도|배당금?|권리)\s?(?:내역|일지|기록|조회)|미체결|배당금?\s?(?:입금|지급)|예상\s?배당/;
  var HOLDINGS = /평가\s?금액|평가\s?손익|수익률|손익률|매입\s?(?:가|금액|단가|평균)|평균\s?단가|평단|보유\s?(?:수량|주식|종목|자산)|잔고\s?수량/;
  // 잔고 화면에만 나오는 칸 이름: 관심 종목 화면(현재가·전일 종가·시가·거래량)에는 없어요. '1'이 수량인지 순번인지 가릴 때 봐요
  var HELD = /평가\s?금액|평가\s?손익|매입\s?(?:가|금액|단가|평균)|평균\s?단가|평단|매수\s?평균|(?:보유|잔고)\s?수량|market\s?value|cost\s?basis|av(?:era)?g\.?\s?(?:cost|price)/i;
  // 주문 한 건의 결과 화면('주문 체결 완료' · '구매 완료' · '10주를 샀어요')에만 나오는 글과 칸 이름
  var ORDER_DONE = /(?:구매|판매|매수|매도|주문|체결|취소)(?:이|가|를|을)?\s?(?:완료|접수|됐|되었|했)/, ORDER_CELL = /(?:체결|주문|거래)\s?(?:수량|금액|단가|가격|번호|일시|시각|시간)|체결가(?=[\s\d]|$)/g;
  function isOrder(flat) {
    // 잔고 화면에만 있는 칸 이름이 있으면(주문 화면에 같이 적힌 '보유수량') 보통대로 읽어요. '체결 평균단가'는 그날 사고판 값이라 빼고 봐요
    if (HELD.test(flat.replace(/체결\s?평균\s?(?:단가|가격|가)|평균\s?체결\s?(?:단가|가격|가)/g, ' '))) return false;
    if (ORDER_DONE.test(flat)) return true;
    var seen = {}, n = 0;
    (flat.match(ORDER_CELL) || []).forEach(function (w) { w = w.replace(/\s/g, ''); if (!seen[w]) { seen[w] = 1; n++; } });
    return n >= 2;
  }
  function isTrades(lines) {
    var flat = lines.join(' '), days = 0, acts = 0;
    if (isOrder(flat)) return true;
    if (!TRADES.test(flat) || HOLDINGS.test(flat)) return false;
    lines.forEach(function (l) {
      if (/(?:^|\s)(?:\d{4}[.\/\-]\s?)?\d{1,2}[.\/\-]\s?\d{1,2}(?:[\s.(]|$)|\d{1,2}월\s?\d{1,2}일/.test(l)) days++;
      if (/(?:^|\s)(?:매수|매도|구매|판매|체결|배당|배당금|입금)(?:\s|$)|체결\s?완료/.test(l)) acts++;
    });
    return days + acts >= 2;
  }
  function lineInfo(l) {
    var items = scan(l), words = wordsOf(items), run = words.join('');
    return { items: items, nums: numsOf(items), raw: nkey(run), name: nkey(words.filter(function (w) { return !TAGS.test(w); }).join('')), labelOnly: words.length > 0 && restAfterLabels(run.replace(/종목명|종목/g, '')) === 0 };
  }
  var UNIT = /^(?:원|주|좌|개|건|KRW|USD)*$/;
  /** 칸 이름만 있는 줄 → 그 뜻들 [{ k: 뜻, name }]. 칸 이름이 아닌 글이 섞였으면 null. '오늘 손익'·'일간 수익률'은 통째로 딴 숫자(x)예요 */
  function typesOf(it) {
    var k = nkey(wordsOf(it.items).join('')).replace(/종목명|종목/g, ''), out = [], n;
    while (k && !UNIT.test(k)) {
      for (n = 0; n < LABELS.length && k.indexOf(LABELS[n][0]) !== 0; n++);
      if (n === LABELS.length) { if (!out.length || !/^(?:원|주|좌|개)/.test(k)) return null; k = k.slice(1); continue; } // '보유수량(주) 매입단가(원)'
      out.push({ k: LABELS[n][1], name: LABELS[n][0] }); k = k.slice(LABELS[n][0].length);
    }
    for (n = 0; n + 1 < out.length; n++) if (out[n].k === 'x' && (out[n + 1].k === 'G' || out[n + 1].k === 'R')) out.splice(n + 1, 1);
    return out.length ? out : null;
  }
  /** 그 뜻의 칸에 이런 꼴의 숫자가 올 수 있는지(수익률 자리에 큰 금액, 수량 자리에 '원'이 붙은 값은 올 수 없어요) */
  function suits(t, k) {
    if (k === 'x') return true;
    if (k === 'R') return t.pct || (!t.unit && (t.dec > 0 || t.n < 1000));
    if (t.pct || (t.sign && k !== 'G')) return false;
    return k === 'Q' ? t.unit !== 'krw' && t.unit !== 'usd' : t.unit !== 'qty';
  }
  // 종목 이름일 리 없는 글(모르는 이름의 줄을 찾을 때)
  var NOT_NAME = /^(?:해외|국내|미국|일본|중국|홍콩)?\s?(?:주식|펀드|채권|연금|코인|상품|기타)$|합계|총|예수금|현금|원화|외화|환율|잔고|계좌|자산|평가|손익|수익|주문|매수|매도|체결|이체|출금|입금|조회|설정|정렬|필터|더보기|메뉴|기준|안내|공지|수수료|세금|종목|전체|보유|관심|지수|시장|뉴스|이벤트|비중|수량|단가|금액|오늘|어제|전일|배당|업비트|빗썸|코인원|코빗|고팍스/;
  var CORP = /증권|은행|뱅크|금융|투자|카드|보험|생명|화재|캐피탈|저축|페이$/; // 주식 이름이기도 하고 화면 위의 회사 이름이기도 한 것
  function modeOf(ns) { var by = {}, best = 0; ns.forEach(function (x) { if (x >= 2) by[x] = (by[x] || 0) + 1; }); Object.keys(by).forEach(function (k) { if (!best || by[k] > by[best] || (by[k] === by[best] && +k > best)) best = +k; }); return by[best] >= 2 ? best : 0; }
  /**
   * 읽은 글 한 장 → { kind: 'any', mode, broker, rows: [{ list, name, cut, weak, how: solve 의 결과, tm: 표 전체를 맞춰 본 결과 }], cash } 또는 null(종목을 하나도 못 찾음)
   */
  function readAny(lines, book) {
    if (!book || !lines || !lines.length) return null;
    lines = lines.map(fixBrand);
    var flat = lines.join(' '), info = lines.map(lineInfo);
    // 코인 화면인지 주식 화면인지: 그 화면다운 낱말이나 증거가 있고, 이름이 더 많이 잡히는 쪽
    var sa = anchors(lines, info, book, 'stock'), ca = anchors(lines, info, book, 'coin'), mode = coinPage() ? 'coin' : 'stock', list = mode === 'coin' ? ca : sa;
    // 화면 맨 위의 앱 이름('Interactive Brokers' · 'Robinhood')은 그 회사 주식이 아니에요
    if (list.length > 1 && list[0].line <= 5 && !numsOf(list[0].items).length && APP_TITLE.test(nkey(list[0].name))) list = list.slice(1);
    if (!list.length) return null;
    if (isTrades(lines)) return { kind: 'any', trades: true, mode: mode, broker: '', rows: [] };
    var memo = {}, codes = {}, held = heldPage(list[0].line);
    list.forEach(function (a) { a.list.forEach(function (e) { codes[e.code] = 1; }); });
    var tied = tieAll(list);
    var best = solveList(list), extra = strangers(list, best);
    // 이름을 못 알아본 줄을 끼워 넣어 다시 맞춰 봐요. 표가 더 잘 맞을 때만 받아요
    if (extra.length) {
      var alt = solveList(list.concat(extra).sort(function (a, b) { return a.line - b.line; }));
      if (alt.tm && fits(alt) > fits(best) && alt.list.some(function (a, k) { return a.unknown && alt.tm.rows[k] && !alt.tm.rows[k].bad; })) best = alt;
    }
    function fits(s) { return s.tm ? s.tm.rows.filter(function (x) { return x && !x.bad; }).length : 0; }

    /**
     * 코인 화면인지. 캡처에는 거래소 이름이 안 보이기 쉬워서(목록만 찍은 사진) 코인 이름 옆의 기호로도 알아봐요: '비트코인 BTC' · '0.0125 BTC'.
     * 코인 이름에는 '리스크'·'보라'·'가스' 같은 보통 낱말이 많아 이름만으로는 안 되고, 누구나 아는 코인 몇 가지만 보유 화면에서 이름으로 알아봐요
     */
    function coinPage() {
      if (!ca.length) return false;
      var at = {}, sym = {}, twin = {}, proof = 0;
      ca.forEach(function (a, k) {
        var ls = symbolBy(a, k);
        if (!a.fuzzy) twin[a.line] = nkey(a.name).length;
        if (!ls.length && !a.pair) return;
        proof++; at[a.line] = nkey(a.name).length;
        if (a.also !== undefined) at[a.also] = nkey(lines[a.also]).length;
        if (a.also2 !== undefined) at[a.also2] = nkey(lines[a.also2]).length;
        ls.forEach(function (n) { sym[n] = a.list; });
      });
      // 이름으로 잡힌 주식 줄: 'BTC' 같은 기호는 미국 종목 기호와 겹쳐서 빼고(weak), 글자가 비슷할 뿐인 줄(fuzzy)과 코인으로 밝혀진 이름·기호 줄도 빼요.
      // 이름이 코인과 똑같은 종목('솔라나' · '하이브')은 어느 쪽인지 알려 주지 않으니 세지 않아요. 같은 줄에서 주식 이름이 더 길면('엘프 뷰티' 안의 '엘프') 주식이에요
      var strong = sa.filter(function (a) {
        return !a.weak && !a.fuzzy && !(at[a.line] >= nkey(a.name).length) && !(twin[a.line] >= nkey(a.name).length) && !(sym[a.line] && sym[a.line].some(function (e) { return e.code === nkey(a.name); }));
      }).length;
      if (COIN_PAGE.test(flat)) return ca.filter(function (a) { return !a.tiny; }).length >= strong;
      if (proof) return !strong || (proof >= 2 && proof > strong);
      // 기호도 거래소 이름도 안 보이는 화면: 주식 이름이 없고 '10주' 같은 수량도 없을 때, 널리 알려진 코인이 있거나(잔고 화면의 칸 이름이나 긴 소수와 함께)
      // 주식에는 없는 코인 이름이 있으면서 소수점 아래 다섯 자리 넘는 수량이 있거나, 그런 이름이 둘 이상이고 잔고 화면의 칸 이름이 있을 때
      function deep(d) { return info.some(function (x) { return x.nums.some(function (t) { return t.dec >= d && !t.pct; }); }); }
      var known = ca.some(function (a) { return !a.fuzzy && FAMOUS.test(nkey(a.list[0].name)); }), pure = ca.filter(function (a) { return !a.fuzzy && !a.cut && !a.tiny && !sa.some(function (s) { return s.line === a.line && !s.fuzzy; }); }).length;
      if (strong || info.some(function (x) { return x.nums.some(function (t) { return t.unit === 'qty'; }); }) || !((known && (HOLDINGS.test(flat) || deep(4))) || (pure && deep(5)) || (pure >= 2 && HOLDINGS.test(flat)))) return false;
      // 이름만 보고 코인으로 본 화면에서 이름이 똑같은 주식도 있는 줄(솔라나)은 바로 넣지 않고 물어봐요
      ca.forEach(function (a) { if (sa.some(function (s) { return s.line === a.line && !s.fuzzy; })) a.weak = true; });
      return true;
    }
    /** 코인 이름 바로 옆(같은 줄, 바로 윗줄, 다음 종목 전까지의 몇 줄)에 그 코인의 기호가 있는 줄들 */
    function symbolBy(a, k) {
      var codes = a.list.map(function (e) { return e.code; }).filter(function (c) { return c.length >= 2; }), n, out = [], to = k + 1 < ca.length ? ca[k + 1].line : lines.length;
      function has(s) { return s.toUpperCase().split(/[^A-Z0-9]+/).some(function (w) { return codes.indexOf(w) >= 0; }) && /[A-Z]{2}/.test(s); }
      if (a.fuzzy || !codes.length) return out;
      // 기호와 영문 이름이 같은 코인(LINEA · 리네아)은 한글 이름 줄이 따로 있을 때
      if (has(a.also2 !== undefined && /[가-힣]/.test(lines[a.also2]) ? lines[a.line] : lines[a.line].replace(a.name, ' '))) out.push(a.line);
      if (a.line > 0 && !info[a.line - 1].nums.length && has(lines[a.line - 1])) out.push(a.line - 1);
      // 윗줄에 칸 이름이 있는 화면은 수량이 이름에서 열 줄 넘게 아래에 있기도 해요. 멀리 있으면 숫자 바로 옆의 기호('4,942.25 CASHCAT')만 봐요
      for (n = a.line + 1; n < to && n <= a.line + 14; n++) if (n <= a.line + 6 ? has(lines[n]) : info[n].nums.some(function (t) { return codes.indexOf(t.sym) >= 0; })) out.push(n);
      return out;
    }

    /** 잔고 화면의 칸 이름이 있는지. 첫 종목 위에서는 표 머리글만 봐요: 값이 딸린 합계('총 평가금액 1,234원')는 빼고, 그 아래에서 '관심 종목'·'인기 순위'가 새로 시작하면 처음부터 다시 봐요 */
    function heldPage(top) {
      var on = false, n, next;
      for (n = 0; n < lines.length; n++) {
        if (SUMMARY_LINE.test(lines[n])) continue;
        if (n < top) {
          if (/관심|순위|랭킹|인기|상위|추천/.test(lines[n])) on = false;
          next = info[n + 1];
          if (info[n].nums.length || (next.nums.length && !next.name && !(n && info[n - 1].labelOnly && !info[n - 1].nums.length))) continue;
        }
        if (HELD.test(lines[n])) on = true;
      }
      return on;
    }

    /**
     * 칸 이름과 값이 다른 줄에 놓인 화면(윗줄에 이름, 아랫줄에 이름, 왼쪽에 이름들·오른쪽에 값들): 종목 하나에 딸린 줄들에서 '이름 묶음'과 '값 묶음'이 같은 개수로 번갈아 나오면 차례대로 이어요.
     * 개수가 안 맞거나 꼴이 안 맞는 짝(수익률 자리에 큰 금액)이 하나라도 있으면 그 종목은 잇지 않아요(값 하나가 안 읽혀 밀린 것일 수 있어서).
     * 돌려줌: { below: 이름이 값의 아랫줄에 있는 화면인지, end: 마지막 종목에서 이은 마지막 줄 }
     */
    function tieAll(list) {
      var isA = {}, ways = [], up = 0, down = 0, one = list.length === 1;
      list.forEach(function (a) { isA[a.line] = 1; if (a.also !== undefined) isA[a.also] = 1; if (a.also2 !== undefined) isA[a.also2] = 1; });
      list.forEach(function (a, k) {
        var seq = [], n, last = k + 1 === list.length, to = last ? lines.length : list[k + 1].line;
        for (n = a.line + 1; n < to; n++) if (!isA[n]) entry(seq, n, a.list[0].code);
        // 이름표가 종목 이름보다 위에 몰려 있는 화면(왼쪽 칸: 종목명·보유수량·…, 오른쪽 칸: 삼성전자·10·…)
        if (one && !seq.some(function (e) { return e.l; })) {
          var up0 = [];
          for (n = a.line - 1; n >= 0 && !info[n].nums.length; n--) { var ty = typesOf(info[n]); if (ty) up0.unshift({ l: ty, n: n }); else if (info[n].labelOnly || !info[n].raw.length) continue; else break; }
          if (up0.length > 1) seq = up0.concat(seq);
        }
        var w = pairUp(seq, last);
        ways.push(w);
        if (w) { if (w.below) down++; else up++; }
      });
      var below = down > up, out = { below: below, end: -1 };
      ways.forEach(function (w, k) {
        if (!w || w.below !== below || down === up) return;
        w.pairs.forEach(function (p) { p.t.hint = p.k; p.t.hard = true; delete p.t.decl; said(p.t, p.name); });
        if (k + 1 === list.length) out.end = w.end;
      });
      return out;
    }
    /** 한 줄을 이름 줄(l)·모르는 글 줄(u)·값 줄(v)로. 이름과 값이 한 줄에 같이 있는 줄은 이미 뜻을 알아서 빼요 */
    function entry(seq, n, code) {
      var it = info[n], ty;
      if (it.nums.length) {
        var bare = it.nums.filter(function (t) { return !t.hint; }), odd = wordsOf(it.items).filter(function (w) { return !UNIT.test(nkey(w)) && w !== code && !TAGS.test(w); });
        if (bare.length && (!odd.length || (it.items[0].t === 'n' && !it.items[0].hint && nkey(odd.join('')).length <= 8))) seq.push({ v: bare, n: n });
        return;
      }
      if (it.items.some(function (t) { return t.t === 'x'; })) { seq.push({ v: [null], n: n }); return; } // 날짜·'3만원'처럼 숫자로 안 읽는 값도 자리는 차지해요
      if (!it.raw.length || UNIT.test(it.raw) || it.raw === code) return;
      ty = typesOf(it);
      seq.push(ty ? { l: ty, n: n } : { u: 1, n: n });
    }
    function pairUp(seq, last) {
      var blocks = [], pairs = [], sure = false, i, end = -1, first;
      seq.forEach(function (e) { var v = !!e.v, b = blocks[blocks.length - 1]; if (!b || b.v !== v) blocks.push(b = { v: v, rows: [] }); b.rows.push(e); });
      for (first = 0; first < blocks.length && !blocks[first].v && !blocks[first].rows.some(function (e) { return e.l; }); first++);
      if (first >= blocks.length) return null;
      var below = blocks[first].v, done = 0, stop = false;
      for (i = first; i + 1 < blocks.length && !stop; i += 2) {
        var L = below ? blocks[i + 1] : blocks[i], V = below ? blocks[i] : blocks[i + 1], got = match(L.rows, V.rows, below);
        if (!got) { if (!last || done < 2) return null; stop = true; break; }
        got.forEach(function (p) { pairs.push(p); if (p.k !== 'x') done++; if ((p.k === 'R' && p.t.pct) || (p.k === 'Q' && p.t.unit === 'qty') || (p.k === 'G' && p.t.sign)) sure = true; });
        end = blocks[i + 1].rows[blocks[i + 1].rows.length - 1].n;
      }
      if (!done) return null;
      // 짝이 없이 남은 칸 이름이나 값: 이름이 윗줄인지 아랫줄인지 거꾸로 본 것일 수 있어요. 꼴로 확인된 짝(수익률 ↔ '%', 수량 ↔ '주', 손익 ↔ 부호)이 있을 때만 믿어요
      var rest = blocks.slice(i).some(function (b) { return b.rows.some(function (e) { return e.v ? !last : e.l && e.l.some(function (y) { return y.k !== 'x' && !/^(?:잔고|보유)$/.test(y.name); }); }); });
      return rest && !sure ? null : { below: below, pairs: pairs, end: end };
    }
    /** 이름 줄들과 값 줄들을 차례대로. 줄 수가 같으면 줄끼리, 아니면 개수로 */
    function match(ls, vs, below) {
      var known = ls.filter(function (e) { return e.l; }), near = below ? ls.slice(0, vs.length) : ls.slice(-vs.length), out = null;
      [known, ls, near].some(function (rows, way) {
        if (way === 2 && known.some(function (e) { return near.indexOf(e) < 0; })) return false;
        out = join(rows, vs);
        return !!out;
      });
      return out;
    }
    function join(rows, vs) {
      var out = [], ok = true;
      function add(t, y) { if (!t) return; if (!suits(t, y.k)) ok = false; out.push({ t: t, k: y.k, name: y.name }); }
      function types(e) { return e.l || [{ k: 'x', name: '' }]; }
      if (!rows.some(function (e) { return e.l; })) return null;
      if (rows.length === vs.length && rows.every(function (e, i) { var a = types(e).length, b = vs[i].v.length; return a === b || (a === 1 && b > 1); })) {
        rows.forEach(function (e, i) {
          var y = types(e), v = vs[i].v;
          if (y.length === v.length) { y.forEach(function (z, j) { add(v[j], z); }); return; }
          // 이름 하나에 숫자 둘: '평가손익 +280,000 (18.67%)' · '수익률 18.67% (+280,000)' · '현재가 178,000 ▲2,000 1.14%'
          var turn = y[0].k === 'R' && v[0] && v[1] && !v[0].pct && v[1].pct;
          if (turn) { add(v[0], { k: 'G', name: '' }); add(v[1], y[0]); } else add(v[0], y[0]);
          if (!turn && v[1]) { if (y[0].k === 'G' && v[1].pct) add(v[1], { k: 'R', name: '' }); else if (y[0].k === 'R' && !v[1].pct) add(v[1], { k: 'G', name: '' }); else if (y[0].k === 'P' || y[0].k === 'x') v.slice(1).forEach(function (t) { add(t, { k: 'x', name: '' }); }); }
        });
      } else {
        var ys = [].concat.apply([], rows.map(types)), ns = [].concat.apply([], vs.map(function (e) { return e.v; }));
        if (ys.length !== ns.length) return null;
        ys.forEach(function (y, j) { add(ns[j], y); });
      }
      return ok ? out : null;
    }

    /** 종목 줄 사이사이의 숫자들. gaps[k] = k번째 종목 줄 다음부터 그다음 종목 줄 전까지(같은 줄의 나머지 포함), pre = 첫 종목 줄 앞의 숫자들 */
    function gather(list) {
      var isAnchor = {};
      list.forEach(function (a) { isAnchor[a.line] = a; if (a.also !== undefined) isAnchor[a.also] = { skip: true }; if (a.also2 !== undefined) isAnchor[a.also2] = { skip: true }; });
      var gaps = list.map(function () { return []; }), pre = [], cur = -1, i, lastLine = list[list.length - 1].line, span = 0;
      for (i = 1; i < list.length; i++) span = Math.max(span, list[i].line - list[i - 1].line);
      // 마지막 종목 아래의 딴 숫자(지수 전광판 등)를 덜 끌어오게 끊어요. 이름들이 먼저 몰려 나온 화면은 숫자가 그 뒤에 몰려 있어 넉넉히 봐요
      var tail = 1;
      while (tail < list.length && list[list.length - tail].line - list[list.length - tail - 1].line === 1 && !numsOf(list[list.length - tail - 1].items).length) tail++;
      var limit = Math.max(lastLine + Math.max(list.length === 1 ? 10 : 6, span + 2, tail > 1 ? tail * 8 : 0), tied.end);
      // 마지막 종목이 어디서 끝나는지: 그 종목의 숫자를 하나라도 모은 뒤에 나오는 보통 글 줄(칸 이름·꼬리표·단위가 아닌 글)이나 합계·지수 줄은 다음 덩어리의 시작이라 거기서 끊어요
      // (아래쪽 메뉴의 배지, 다른 묶음의 합계, 목록에 없는 종목의 숫자가 마지막 종목에 딸려 오지 않게).
      // 다만 다른 종목들을 보니 숫자 줄 사이에 글 줄이 끼는 화면이면(종목 안에 글 줄이 있는 모양) 끊지 않아요. 이름이 먼저 몰려 나온 화면도 끊지 않아요
      var inner = tail > 1, k0, n0;
      for (k0 = 0; k0 + 1 < list.length && !inner; k0++) {
        var seenNum = numsOf(list[k0].items).length > 0, textAt = -1;
        for (n0 = list[k0].line + 1; n0 < list[k0 + 1].line && !inner; n0++) {
          if (isAnchor[n0]) continue;
          if (info[n0].nums.length) { if (textAt >= 0) inner = true; seenNum = true; }
          else if (seenNum && plainText(n0)) textAt = n0;
        }
      }
      function put(to, t, ln) {
        // 이름 옆이나 아래에 따로 적힌 종목 코드('373220')는 숫자가 아니에요
        if (/^\d{6}$/.test(t.raw) && codes[t.raw]) return;
        t.ln = ln; to.push(t);
      }
      var gotLast = 0;
      for (i = 0; i < lines.length && i <= limit; i++) {
        var a = isAnchor[i];
        if (a && a.skip) continue;
        if (a) { cur++; (a.lead || []).concat(numsOf(a.items)).forEach(function (t) { put(gaps[cur], t, i); }); if (cur === list.length - 1) gotLast = numsOf(a.items).length; continue; }
        if (cur === list.length - 1 && gotLast > 0 && !inner && i > tied.end && (plainText(i) || INDEX_LINE.test(lines[i]) || SUMMARY_LINE.test(lines[i]))) break;
        if (INDEX_LINE.test(lines[i]) || SUMMARY_LINE.test(lines[i])) continue;
        // 첫 종목 위의 '보유 종목 4' · '보유 코인 3개': 종목이 몇 개인지 적은 것이라 첫 종목의 값이 아니에요
        if (cur < 0 && info[i].nums.length === 1 && info[i].nums[0].n < 1000 && !info[i].nums[0].dec && !info[i].nums[0].sign && !info[i].nums[0].pct && info[i].nums[0].unit !== 'qty' && info[i].nums[0].unit !== 'krw' && /종목|코인|주식|자산|계좌|개수|목록/.test(info[i].raw)) continue;
        // 윗줄이 칸 이름 하나뿐이면 그 뜻을 귀띔으로(칸 이름 줄이 여러 줄 이어진 것은 표 머리글이라, 바로 아랫줄 숫자의 이름이 아니에요)
        var prevLabel = i > 0 && !tied.below && info[i - 1].labelOnly && !info[i - 1].nums.length && !(i > 1 && info[i - 2].labelOnly && !info[i - 2].nums.length) ? labelIn(lines[i - 1]) : '';
        info[i].nums.forEach(function (t) { if (!t.hint && prevLabel && info[i].nums.length === 1) { t.hint = prevLabel; t.top = true; } put(cur < 0 ? pre : gaps[cur], t, i); });
        if (cur === list.length - 1) gotLast += info[i].nums.length;
      }
      return { gaps: gaps, pre: pre, isAnchor: isAnchor, stop: i };
      function plainText(n) { return !isAnchor[n] && info[n].nums.length === 0 && !info[n].labelOnly && info[n].name.length >= 2 && !/^(?:원|주|개|건|KRW|USD)+$/.test(info[n].name); }
    }

    /** 종목 줄이 정해졌을 때: 줄마다 풀고(solve), 표 전체로도 맞춰 봐요(MT.Grid.fit) */
    function solveList(list) {
      var g = gather(list), gaps = g.gaps, pre = g.pre, i, k, c;
      // 같은 칸 이름이 글 줄을 사이에 두고 한 번 더 나오면('수량 10 … 어떤글 … 수량 20'), 그 글 줄은 이름을 못 알아본 다른 종목이에요. 그 아래의 숫자는 이 종목의 것이 아니에요
      gaps = gaps.map(function (ts) {
        var seen = {}, n, m, w;
        for (n = 0; n < ts.length; n++) {
          w = ts[n].hint && ts[n].hint !== 'x' && (ts[n].hard || ts[n].top) ? ts[n].hint : '';
          if (!w) continue;
          if (seen[w] === undefined) { seen[w] = ts[n].ln; continue; }
          for (m = seen[w] + 1; m < ts[n].ln; m++) if (!g.isAnchor[m] && !info[m].nums.length && !info[m].labelOnly && info[m].raw.length && !UNIT.test(info[m].raw)) return ts.filter(function (t) { return t.ln < m; });
        }
        return ts;
      });
      // 이름을 못 찾은 코인의 수량('0.5 XYZ')부터는 윗코인의 숫자가 아니에요
      if (mode === 'coin') gaps = gaps.map(function (ts) { for (var n = 1; n < ts.length; n++) { var al = ts[n].sym ? book.code(ts[n].sym, 'coin') : null; if (al && !codes[al.code]) return ts.slice(0, n); } return ts; });
      // 국내 종목만 있는 화면에는 소수 셋째 자리까지 적는 숫자가 없어요. '1,500.000'·'12.345'는 쉼표를 마침표로 읽은 것
      if (mode === 'stock' && list.every(function (a) { return a.list[0].market === 'KR'; })) pre.concat.apply(pre, gaps).forEach(function (t) { if (t.dec === 3 && !t.pct && t.unit !== 'qty' && t.n >= 1) { t.n = Math.round(t.n * 1000); t.dec = 0; } });
      var minus = pre.concat.apply(pre, gaps).some(function (t) { return t.pct && t.sign === '-'; });
      // 표 머리글: 첫 종목 줄 위에서 칸 이름만 있는 줄들(한 줄에 여러 개든 한 줄에 하나씩이든)을 읽은 순서대로 모아요
      var head = [], hi;
      for (hi = 0; hi < list[0].line; hi++) {
        // 머리글과 첫 종목 사이에 글자 줄이 끼면(합계·안내 글) 그 위의 칸 이름은 표 머리글이 아니에요. 숫자만 있는 줄(첫 종목의 윗줄 값)은 괜찮아요
        if (!info[hi].labelOnly || info[hi].nums.length) { if (head.length && !info[hi].labelOnly && info[hi].raw.length > 0) head = []; continue; }
        wordsOf(info[hi].items).forEach(function (w) {
          var k = nkey(w).replace(/종목명|종목/g, ''), n;
          while (k) { for (n = 0; n < LABELS.length && k.indexOf(LABELS[n][0]) !== 0; n++); if (n === LABELS.length) break; head.push(LABELS[n][1]); k = k.slice(LABELS[n][0].length); }
        });
      }
      /** 한 줄의 숫자 개수가 머리글의 칸 수와 같으면, 귀띔이 없는 숫자에 칸 이름을 순서대로 붙여요 */
      function withHead(toks) {
        if (!head.length || toks.length !== head.length) return toks;
        // 칸이 한둘뿐인 머리글('보유수량 평가금액')은 우연히 개수가 맞기 쉬워요. 수량 칸이 있고 숫자들의 꼴이 모두 그 뜻에 맞을 때만
        if (head.length <= 2 && !(head.indexOf('Q') >= 0 && toks.every(function (t, n) { return suits(t, head[n]); }))) return toks;
        // 머리글은 줄마다, 숫자는 칸마다 읽힌 화면이면 순서가 서로 달라요. '%'가 붙은 숫자가 수익률 자리가 아니거나 수익률 자리에 큰 정수가 있으면 붙이지 않아요
        if (toks.some(function (t, n) { return t.pct ? head[n] !== 'R' && head[n] !== 'x' : head[n] === 'R' && !(t.dec > 0 || t.n < 1000); })) return toks;
        return toks.map(function (t, n) { if (t.hint) return t; var c = {}, f; for (f in t) c[f] = t[f]; c.hint = head[n]; c.top = true; return c; });
      }
      function ctxOf(a) {
        var e = a.list[0], refs = [];
        a.list.forEach(function (c) { if (c.price > 0) { refs.push(c.price); if (c.market === 'US') refs.push(c.price * (book.fx || 1400)); } });
        return { coin: mode === 'coin', sym: mode === 'coin' && a.list.length === 1 ? e.code : '', refs: refs, about: mode === 'coin' && a.list.length === 1 ? e.about || 0 : 0, memo: memo, minus: minus };
      }
      function atOf(base) { return function (k) { var a = list[base + k]; var x = ctxOf(a); return { refs: x.refs, about: x.about, e: a.list.length === 1 && a.list[0].market === 'KR' && !a.unknown ? a.list[0] : null }; }; }
      function scoreOf(h) { return h ? (h.pass > 0 ? 1 + h.pass + h.qpass : h.headQ ? 0 : 0.5) : 0; }
      // 이름과 같은 줄에 있는 숫자는 그 종목 것이에요. '이름 앞에 숫자가 오는' 배치에서도 다음 종목에 넘기지 않아요(순위 목록에서 윗종목의 저가가 아랫종목의 금액이 되지 않게)
      var free = gaps.map(function (ts, n) { var f = 0; while (f < ts.length && ts[ts.length - 1 - f].ln !== list[n].line) f++; return f; });
      /** n 번째 종목 아래의 숫자 가운데 다음 종목에 넘길 개수 */
      function given(n, L) { return n + 1 < list.length ? Math.min(L, free[n]) : 0; }
      /** 이름 앞에 숫자가 L개 오는 배치에서 n 번째 종목의 숫자: { lead: 이름 앞의 것, own: 이름 뒤의 것 } */
      function partOf(n, L) {
        var up = n ? gaps[n - 1] : pre, take = n ? given(n - 1, L) : Math.min(L, pre.length);
        return { lead: up.slice(up.length - take), own: gaps[n].slice(0, gaps[n].length - given(n, L)) };
      }
      // 숫자가 종목 이름 '뒤에' 오는 화면이 보통이지만, 표로 된 화면은 윗줄 숫자가 이름 '앞에' 읽히기도 해요.
      // 이름 앞에 오는 숫자 개수(lead)를 0~4로 바꿔 가며 식이 가장 잘 맞는 쪽을 골라요
      function tryLead(lead) {
        // 마지막 종목은 아래쪽의 딴 숫자가 딸려 오기 쉬워요. 다른 종목들이 이름 뒤에 숫자를 모두 같은 개수(own)만큼 가진 가지런한 화면이면, 마지막 종목도 그만큼만 보고 풀어 봐요.
        // 그 풀이가 남는 숫자 없이 다른 종목들만큼 식이 맞으면 그쪽을 쓰고(그 뒤의 숫자는 딴 숫자), 아니면(마지막 종목 안에 딴 숫자가 끼었거나 숫자가 더 있는 종목) 전부 보고 푼 쪽을 써요
        var own = -1, n2;
        for (n2 = 0; n2 + 1 < list.length && own !== -2; n2++) { var c2 = gaps[n2].length - given(n2, lead); own = own === -1 || own === c2 ? c2 : -2; }
        var total = 0, passed = 0, rows = [], minPass = Infinity;
        list.forEach(function (a, k) {
          var part = partOf(k, lead), lead0 = part.lead, mine = gaps[k], last = k + 1 === list.length, toks = withHead(lead0.concat(part.own));
          var h = toks.length ? solve(toks, ctxOf(a)) : null;
          if (last && k > 0 && own >= 2 && mine.length > own && minPass < Infinity) {
            var cutT = withHead(lead0.concat(mine.slice(0, own))), cutH = solve(cutT, ctxOf(a));
            if (cutH && cutH.left === 0 && !cutH.conflict && cutH.pass >= minPass) { toks = cutT; h = cutH; }
          }
          if (h && !last) minPass = Math.min(minPass, h.pass);
          total += scoreOf(h);
          if (h && h.pass > 0) passed++;
          rows.push({ h: h, n: toks.length, toks: toks });
        });
        return { rows: rows, total: total, passed: passed };
      }
      // 식이 하나라도 맞은 종목 수가 많은 쪽, 같으면 맞은 식이 많은 쪽(숫자를 옆 종목에 몰아 주면 우연히 맞는 식이 늘 수 있어서, 종목 수를 먼저 봐요)
      // 종목이 셋 이상인 화면에서, 숫자가 모두 이름 뒤에 오는 보통 배치(0)로 모든 종목이 빈틈없이 맞으면(남는 숫자 없이 식이 둘 이상) 다른 배치는 풀어 보지 않아요
      // (종목이 많은 표 화면에서 시간이 줄어요. 진짜 배치가 따로 있다면 종목마다 다음 종목의 숫자가 섞여 들어와 남는 숫자가 생겨요).
      // 종목이 한둘이면 끝까지 견줘요: 아래쪽의 딴 숫자와 우연히 식이 맞아 보이는 배치가 있을 수 있고, 진짜 배치(이름 앞의 숫자까지 쓰는 쪽)가 식이 더 많이 맞아요
      function perfect(t) { return t.rows.length >= 3 && t.rows.every(function (r) { return r.h && r.h.pass >= 2 && r.h.strong > 0 && r.h.left === 0 && !r.h.conflict && !r.h.amb; }); }
      var bestL = tryLead(0), L;
      // 다른 배치로 바꾸려면, 지금 배치에서 식이 맞은 종목이 그 배치에서도 모두 맞아야 해요. 진짜 배치라면 종목마다 숫자가 더 채워질 뿐 잃는 종목이 없어요.
      // (한 종목의 숫자가 틀리게 읽혀 그 종목만 안 맞을 때, 숫자를 한 칸씩 밀어 '맞은 종목 수'만 같게 만든 배치 — 윗종목의 숫자를 아랫종목 것으로 읽는 배치 — 를 고르지 않게)
      function keeps(t, b) { return b.rows.every(function (r, n) { return !(r.h && r.h.pass > 0) || (t.rows[n].h && t.rows[n].h.pass > 0); }); }
      // 첫 종목 위에 그만큼의 숫자가 있어야 '이름 앞에 숫자가 오는' 배치예요. 하나둘 안 읽혔을 수 있어 모자라도 되지만, 그때는 숫자를 통째로 잃는 종목이 없고 두 종목 이상이 맞아야 해요
      // (종목 둘 가운데 첫 종목의 숫자를 다음 종목에 몰아 주면, 매입단가로 잘못 본 숫자와 수익률이 우연히 맞기도 해요)
      function roomy(t, L) { return pre.length >= L || (t.passed >= 2 && t.rows.every(function (r, n) { return r.n > 0 || !bestL.rows[n].n; })); }
      var whole = perfect(bestL);
      for (L = whole ? 5 : 1; L <= 4; L++) { var t = tryLead(L); if (roomy(t, L) && keeps(t, bestL) && (t.passed > bestL.passed || (t.passed === bestL.passed && t.total > bestL.total + 0.01))) bestL = t; }
      var sol = bestL.rows.map(function (r) { return r.h; }), cnts = bestL.rows.map(function (r) { return r.n; }), tokOf = bestL.rows.map(function (r) { return r.toks; });
      // 이름들이 먼저 쭉 나오고 숫자가 뒤에 몰려 나오는 화면(세로로 읽힘): 숫자를 종목 수로 똑같이 나눠 봐요
      var run0 = 0, runs = [];
      for (i = 0; i <= list.length; i++) {
        if (i < list.length && (i === run0 || gaps[i - 1].length === 0)) continue;
        if (i - run0 >= 2) runs.push({ from: run0, n: i - run0, pool: gaps[i - 1] });
        run0 = i;
      }
      runs.forEach(function (rn) {
        var cnt = rn.n, pool = rn.pool, per, old = 0, bestP = null, end = rn.from + cnt - 1;
        for (k = 0; k < cnt; k++) old += scoreOf(sol[rn.from + k]);
        // 종목마다 숫자가 per 개씩. 끝에 딴 숫자가 붙었을 수 있어 per 를 줄여 가며, 가로로 읽힌 경우(종목별로 붙어 있음)와 세로로 읽힌 경우(칸별로 붙어 있음)를 다 맞춰 봐요
        for (per = Math.min(8, Math.floor(pool.length / cnt)); per >= 2; per--) {
          var ways = MT.Grid.splits(pool, cnt, per), good = ways.filter(evenly);
          // 단위도 '%'도 없는 화면은 나누는 방법이 너무 많아요. 가장 흔한 둘만 봐요
          (good.length > 8 ? ways.slice(0, 2).filter(evenly) : good).forEach(function (parts) {
            var hs = [], ts = [], sum = 0, hit = 0, all = true;
            for (k = 0; k < cnt; k++) {
              var part = withHead(parts[k]), h = solve(part, ctxOf(list[rn.from + k]));
              hs.push(h); ts.push(part); sum += scoreOf(h);
              if (h && h.pass > 0) hit++; else if (!(h && h.unitQty)) all = false;
            }
            // 바르게 나눴으면 (한 줄쯤 빼고) 모든 종목이 풀려요. 숫자가 남으면 하나가 빠졌거나 끼어들어 밀린 것일 수 있어 빠짐없이 맞아야 해요
            if (!(hit === cnt || (pool.length === per * cnt && (hit >= cnt - (cnt > 2 ? Math.max(1, Math.floor(cnt * 0.2)) : 0) || (!hit && all))))) return;
            if (sum > old && (!bestP || sum > bestP.sum)) bestP = { sum: sum, hs: hs, ts: ts };
          });
        }
        // 나누지 못했으면 마지막 종목이 가져간 숫자는 여러 종목의 것이 섞인 거예요. 빈틈없이 맞은 풀이가 아니면 비워 둬요(옆 종목의 수량을 채워 두지 않게)
        if (!bestP && pool.length >= cnt * 2 && list.slice(rn.from, end + 1).filter(function (a) { return !CORP.test(a.list[0].name); }).length >= 2) {
          var z = sol[end];
          if (!(z && z.left === 0 && z.strong > 0 && z.pinned && !z.amb && !z.conflict)) { sol[end] = null; tokOf[end] = []; }
        }
        if (bestP) for (k = 0; k < cnt; k++) { sol[rn.from + k] = bestP.hs[k]; cnts[rn.from + k] = bestP.ts[k].length; tokOf[rn.from + k] = bestP.ts[k]; if (bestP.hs[k]) bestP.hs[k].pooled = true; }
        if (!bestP) for (k = 0; k < cnt; k++) cnts[rn.from + k] = Math.floor(pool.length / cnt); // 이름이 몰려 나온 줄도 종목 줄이에요(숫자는 똑같이 나눠 가졌다고 봐요)
      });
      /** 제대로 나눴으면 같은 칸의 숫자는 종목마다 같은 모양이에요('%'끼리, '주'끼리) */
      function evenly(parts) { return parts[0].every(function (t, c) { return parts.every(function (x) { return x[c].pct === t.pct && (x[c].unit === 'qty') === (t.unit === 'qty'); }); }); }
      // 단가가 짧아(200원) 수량의 끝자리까지는 잡히지 않는 줄이 있으면 표로도 맞춰 봐요
      var tm = whole && sol.every(function (h) { return h && h.pinned; }) ? null : table();
      // 이름이 몰려 나온 묶음의 숫자를 표로 나눴으면 줄마다의 풀이도 그렇게 나눈 숫자로 다시 해요(묶음의 마지막 종목이 숫자를 통째로 가져가, 옆 종목의 수량을 제 것으로 알지 않게)
      if (tm && tm.split) tm.split.forEach(function (ts, n) { var at = tm.from + n, h = solve(ts, ctxOf(list[at])); if (h) h.pooled = true; sol[at] = h; cnts[at] = ts.length; tokOf[at] = ts; });
      return { list: list, g: g, sol: sol, cnts: cnts, tokOf: tokOf, tm: tm };

      /** 표 전체로 맞추기: 이름 앞에 오는 숫자 개수를 바꿔 가며, 그리고 이름이 몰려 나온 묶음은 숫자를 나누는 방법을 바꿔 가며 */
      function table() {
        var tm = null, G = MT.Grid, LL;
        if (!G) return null;
        // 이름 둘 이상이 먼저 몰려 나오고 숫자가 모두 그 뒤에 있으면, 그 숫자를 마지막 종목 한 줄로 보지 않아요(화면 위의 회사 이름은 빼고 세요)
        var names = list.filter(function (a) { return !CORP.test(a.list[0].name); }).length, stacked = names >= 2 && runs.length === 1 && runs[0].n === list.length && runs[0].pool.length >= names * 2;
        for (LL = 0; LL <= Math.min(4, pre.length) && !stacked; LL++) { // 첫 종목 위에 그만큼의 숫자가 있어야 '이름 앞에 숫자가 오는' 배치예요
          var rt = list.map(function (a, k) { var part = partOf(k, LL); return withHead(part.lead.concat(part.own)); });
          // 마지막 종목은 다른 종목만큼만(아래쪽의 딴 숫자)
          var usual = modeOf(rt.slice(0, -1).map(function (t) { return t.length; })) || (rt.length === 2 ? rt[0].length : 0), z = rt.length - 1;
          if (usual && rt[z].length > usual) rt[z] = rt[z].slice(0, usual);
          var f = rt.some(function (t) { return t.length; }) ? G.fit(rt, atOf(0)) : null;
          if (f && G.better(f, tm)) tm = f;
        }
        runs.forEach(function (rn) {
          if (rn.pool.length < rn.n * 2) return;
          var b = null, per;
          for (per = Math.min(8, Math.floor(rn.pool.length / rn.n)); per >= 2; per--) {
            G.splits(rn.pool, rn.n, per).forEach(function (rs) { rs = rs.map(withHead); var f = G.fit(rs, atOf(rn.from)); if (f && (f.okRows === rn.n || rn.pool.length === per * rn.n) && G.better(f, b)) { b = f; b.split = rs; b.from = rn.from; } });
            if (b && b.okRows === rn.n && b.hasQ) break;
          }
          if (!b || !G.better(b, rn.n === list.length ? tm : tm && tm.okRows > b.okRows ? tm : null)) return;
          var full = []; b.rows.forEach(function (x, k) { full[rn.from + k] = x; });
          b.rows = full; tm = b;
        });
        return tm;
      }
    }

    /**
     * 이름을 못 알아본 종목 줄: 다른 종목들과 숫자 개수가 똑같은 간격으로 놓인 글 줄(목록에 없는 이름이거나 글자가 틀리게 읽힌 것).
     * 이름이 몰려 나온 화면에서는 이름들 사이에 낀 글 줄
     */
    function strangers(list, s) {
      var out = [], gaps = s.g.gaps, at = s.g.isAnchor, m = modeOf(gaps.map(function (t) { return t.length; })), k, i;
      if (list.length < 2) return out;
      function named(n) { if (at[n] || info[n].labelOnly || INDEX_LINE.test(lines[n]) || SUMMARY_LINE.test(lines[n])) return null; var h = headText(info[n]); return h.key.length >= 2 && !NOT_NAME.test(h.text) && !/^(?:원|주|개|건|KRW|USD)+$/.test(h.key) && /[가-힣]{2}|[A-Z]{3}/.test(h.key) ? h : null; }
      function add(n, h) { out.push({ line: n, list: [{ code: '', name: h.text, market: 'KR', type: mode === 'coin' ? '코인' : '주식', price: 0 }], cut: false, name: h.text, rest: '', items: h.rest, unknown: true }); }
      // 이름이 몰려 나온 묶음
      for (k = 0; k + 1 < list.length; k++) if (!gaps[k].length) for (i = list[k].line + 1; i < list[k + 1].line; i++) if (!info[i].nums.length) { var h0 = named(i); if (h0) add(i, h0); }
      if (!m) {
        // 묶음의 첫 이름 바로 위나 마지막 이름 바로 아래
        [list[0].line - 1, list[list.length - 1].line + 1].forEach(function (n) { if (n >= 0 && n < lines.length && !info[n].nums.length) { var h1 = named(n); if (h1) add(n, h1); } });
        return out;
      }
      // 종목마다 숫자가 m 개씩: 숫자 m 개가 지난 자리에 나오는 글 줄
      for (k = 0; k < list.length; k++) {
        var seen = numsOf(list[k].items).length + (list[k].lead || []).length, end = k + 1 < list.length ? list[k + 1].line : Math.min(lines.length, list[k].line + 40);
        for (i = list[k].line + 1; i < end; i++) {
          if (at[i]) continue;
          var h = seen === m ? named(i) : null;
          if (h) { add(i, h); seen = 0; }
          if (!INDEX_LINE.test(lines[i]) && !SUMMARY_LINE.test(lines[i])) seen += info[i].nums.length;
        }
      }
      // 첫 종목 위쪽
      for (i = list[0].line - 1, k = 0; i >= 0; i--) {
        k += info[i].nums.length;
        if (k > m) break;
        var hh = k === m ? named(i) : null;
        if (hh) { add(i, hh); k = 0; }
      }
      return out;
    }

    var sol = best.sol, tm = best.tm, cnts = best.cnts;
    var rows = best.list.map(function (a, k) {
      // 수량을 못 읽은 줄: '원'이 붙은(또는 부호 없는 가장 큰) 금액을 평가금액으로 보고 적어 둬요
      var won = sol[k] ? [] : best.tokOf[k].filter(function (t) { return !t.pct && !t.sign && t.n > 0 && t.unit === 'krw'; });
      var val = won.reduce(function (m, t) { return t.n > m ? t.n : m; }, 0);
      return { list: a.list, name: a.name, cut: !!a.cut, weak: !!a.weak, ticker: !!a.ticker, fuzzy: !!a.fuzzy, unknown: !!a.unknown, how: sol[k], tm: (tm && tm.rows[k]) || null, n: cnts[k], valueOnly: val, line: a.line, toks: best.tokOf[k] };
    });
    // 숫자가 하나도 안 딸린 줄은 종목 줄이 아니에요(위쪽 메뉴의 '키움증권', 관심 종목 이름 등). 이름을 못 알아본 줄은 표와 꼭 맞을 때만 보여 줘요
    rows = rows.filter(function (r) { return r.n > 0 && !(r.unknown && !(r.tm && !r.tm.bad && tm.okRows >= 3)); });
    // 이름이 틀리게 읽힌 것 같은 줄은 숫자가 뒷받침할 때만(식이 맞거나, 표와 맞거나, 다른 종목들과 숫자 개수가 같을 때). 아무 글이나 종목으로 보지 않게
    var usualN = modeOf(rows.filter(function (r) { return !r.fuzzy; }).map(function (r) { return r.n; }));
    rows = rows.filter(function (r) { return !r.fuzzy || (r.how && r.how.pass > 0) || (r.tm && !r.tm.bad) || (usualN && Math.abs(r.n - usualN) <= 1); });
    // 회사 이름이기도 한 종목(KB금융 · 삼성증권): 다른 종목만큼 숫자가 딸려 있거나 표와 맞으면 가진 종목이고, 아니면 화면 위의 회사 이름이에요
    var most = rows.reduce(function (z, r) { return CORP.test(r.list[0].name) ? z : Math.max(z, r.n); }, 0);
    // 종목마다 숫자가 한둘뿐인 화면('58 · 32,074,000원')에서는 개수가 같고, 다른 종목들 사이에 있거나 숫자의 꼴까지 같을 때 가진 종목으로 봐요
    function shape(r) { return r.toks.map(function (t) { return t.pct ? '%' : t.sign ? '±' : t.unit || 'n'; }).join(' '); }
    var top0 = rows.filter(function (r) { return !CORP.test(r.list[0].name); })[0];
    rows = rows.filter(function (r) {
      return r.how || (r.tm && !r.tm.bad && (r.tm.qty > 0 || tm.okRows >= 3)) || (most >= 3 && r.n >= most - 1) || !CORP.test(r.list[0].name) ||
        (most > 0 && r.n === most && (r.line > top0.line || (most > 1 && shape(r) === shape(top0))));
    });
    // 수량을 못 읽은 줄은 풀린 줄이 하나라도 있으면 빼고(기호만 덩그러니 잡힌 것), 하나도 없으면 이름만이라도 보여 줘요
    var solved = rows.some(function (r) { return r.how || (r.tm && r.tm.qty > 0); });
    rows = rows.filter(function (r) { return (solved && (r.how || r.tm)) || !r.weak; });
    if (!rows.length) return null;
    // 증권사 이름: 종목 줄이 아닌 줄에서만 찾아요('삼성증권' 주식을 가진 화면을 삼성증권 계좌로 보지 않게)
    var rowLine = {}, broker = '';
    rows.forEach(function (r) { rowLine[r.line] = 1; });
    var others = lines.filter(function (l, n) { return !rowLine[n]; }).join(' ');
    BROKERS.forEach(function (b) { if (!broker && b[1].test(others)) broker = b[0]; });
    return { kind: 'any', mode: mode, broker: broker, number: '', label: broker, rows: rows, held: held, market: mode === 'coin' && /\/(?:KRW|BTC|USDT)(?![A-Z])/.test(flat) && /\d\s?백만/.test(flat), grid: tm ? { okRows: tm.okRows, qRows: tm.qRows, n: tm.n, amb: tm.amb, ones: tm.ones } : null, cash: mode === 'stock' ? cashOf(lines, info) : null, totals: {}, fx: book.fx };
  }
  /** 화면의 예수금(원). 줄에 '예수금 1,234,567원'처럼 하나만 적혀 있거나 바로 아랫줄에 있을 때 */
  function cashOf(lines, info) {
    var re = [/^D\s?\+\s?2\s?(?:추정\s?)?예수금|^예수금\s?\(?\s?D\s?\+\s?2/, /^(?:원화\s?)?예수금|^원화\s?(?:예수금|잔고)?(?=\s|$)|^주문\s?가능\s?(?:원화|현금)/], i, k;
    for (k = 0; k < re.length; k++) {
      for (i = 0; i < lines.length; i++) {
        if (!re[k].test(lines[i])) continue;
        var ns = info[i].nums.length ? info[i].nums : i + 1 < lines.length && !wordsOf(info[i + 1].items).filter(function (w) { return !/^원$/.test(w); }).length ? info[i + 1].nums : [];
        ns = ns.filter(function (t) { return !t.pct && !t.sign && t.unit !== 'usd' && t.dec === 0; });
        if (/D\s?\+\s?2/.test(lines[i]) && ns.length > 1 && ns[0].n === 2) ns = ns.slice(1);
        if (ns.length === 1 && ns[0].n >= 100) return ns[0].n;
      }
    }
    return null;
  }

  /**
   * 화면의 단가를 그 종목의 기준가와 견줘요(읽은 숫자가 터무니없지 않은지). 미국 종목은 달러로 적힌 화면인지 원으로 적힌 화면인지도 같이 봐요.
   * 돌려줌: 'krw' · 'usd'(그 통화로 보면 맞음) · ''(어느 쪽으로도 안 맞음) · null(견줄 값이 없음). wide: 매입 단가처럼 오래된 값일 때 넓게, 'near': 기준가의 ±20% 안일 때만
   */
  function refFit(e, unit, usd, fx, wide) {
    // 코인의 어림값은 견줘서 맞다고 할 만큼 정확하지 않아요. 터무니없이 다를 때(50배, 매입 단가면 천 배)만 알려 줘요
    if (e && e.about > 0 && unit > 0) { var x = wide === 'near' ? 0 : wide ? 1000 : 50; return x && (unit > e.about * x || unit < e.about / x) ? '' : null; }
    if (!e || !(e.price > 0) || !(unit > 0)) return null;
    var lo = wide === 'near' ? 0.8 : wide ? 0.05 : 0.4, hi = wide === 'near' ? 1.25 : wide ? 20 : 2.5;
    function ok(ref) { return unit >= ref * lo && unit <= ref * hi; }
    if (e.market !== 'US') return ok(e.price) ? 'krw' : '';
    if (usd) return ok(e.price) ? 'usd' : '';
    return ok(e.price * (fx || 1400)) ? 'krw' : ok(e.price) ? 'usd' : '';
  }
  function won(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

  /** 여러 장을 한 계좌로 묶고, 줄마다 종목·수량·매입금액과 '확인됨'을 정해요 */
  function finishAny(pages, book) {
    var first = pages[0], items = [], by = {}, fx = first.fx, cash = null, G = MT.Grid;
    pages.forEach(function (p) {
      if (cash === null && p.cash > 0) cash = p.cash;
      // 표의 칸 뜻을 두 줄 이상이 함께 뒷받침할 때만 표의 결과를 믿어요
      var many = !!(p.grid && p.grid.qRows >= 2 && !p.grid.amb), ones = !!(p.grid && p.grid.ones);
      // '10주'처럼 적힌 화면에서 평가금액 ÷ 수량이 호가 단위에 맞는지. 셋 이상이 모두 안 맞으면 평가금액에서 수수료를 뺀 화면이라 이 검산을 쓸 수 없어요
      var tried = 0, hits = 0;
      p.rows.forEach(function (r) { var h = r.how || {}, f = r.list.length === 1 && !h.usd ? G.tickFit(r.list[0], h.v0, h.qty) : null; if (f !== null) { tried++; if (f) hits++; } });
      var tickOn = !(tried >= 3 && !hits);
      // '주'도 칸 이름도 없는 '1'은 순번이나 배지일 수 있어요. '1 × 현재가 = 현재가'는 늘 맞고, 관심 종목의 '전일 종가 · 현재가 · 등락 · 등락률'은 '매입단가 · 현재가 · 손익 · 수익률'과 똑같이 맞아 보여요.
      // 그래서 이런 줄은 ㉠ 잔고 화면에만 있는 칸 이름(평가금액·매입단가 …)이 보이고 화면의 모든 종목이 빈틈없이 맞거나(순위 목록이면 '2'·'3'이 붙은 줄이 안 맞아요), ㉡ 같은 자리의 다른 종목 수량이 1이 아닐 때만 바로 넣어요
      function tidy(h) { return !!h && h.strong > 0 && h.pinned && !(h.left > 0) && !h.conflict && !h.amb; }
      var loneOk = p.held && p.rows.every(function (r) { return !r.how || tidy(r.how); });
      function sameCol(h) { return p.rows.some(function (r) { var o = r.how; return tidy(o) && !o.lone && o.qty !== 1 && o.at === h.at && o.n === h.n; }); }
      // 같은 자리의 숫자는 종목마다 뜻이 같아요. 다른 종목들(둘 이상)에서는 금액인 자리를 이 종목만 단가로(또는 거꾸로) 봐야 맞으면, 수량이 틀리게 읽힌 거예요. 1주는 단가와 금액이 같아 견주지 않아요.
      // 다른 종목들에서는 매입단가인 자리를 이 종목만 손익으로 본 것('G')도 마찬가지예요(매입단가 ÷ 평가금액이 오늘 등락률과 우연히 같을 때). 단가인지 손익인지는 1주에서도 가려져요
      function moved(h, least) {
        return (h.roles || []).some(function (c, i) {
          if (!(c === 'G' || (h.qty !== 1 && (c === 'U' || c === 'T')))) return false;
          var same = 0, other = 0;
          p.rows.forEach(function (r) { var o = r.how; if (!o || o === h || o.n !== h.n || (o.qty === 1 && c !== 'G') || o.left > 0 || o.conflict || !o.pass) return; if (o.roles[i] === c) same++; else if (o.roles[i] === 'U' || o.roles[i] === 'T') other++; });
          return other >= least && other > same;
        });
      }
      // 다른 종목들은 화면의 숫자가 빈틈없이 맞는데 이 줄에만 안 맞는 숫자가 남았는지(그 줄의 숫자 하나가 틀리게 읽혔다는 신호)
      function alone(h) {
        var good = 0, bad = 0;
        if (!(h.left > 0) && !h.conflict) return false;
        p.rows.forEach(function (r) { var o = r.how; if (!o || o === h || o.n !== h.n || !o.pass) return; if (o.left > 0 || o.conflict) bad++; else good++; });
        return good > bad;
      }
      // 국내 종목의 현재가는 늘 호가 단위에 맞아요. '수량 × 단가 = 금액'이 맞는데 그 단가가 호가 단위에 안 맞으면 현재가·평가금액이 아니라 매입단가·매입금액이에요(수익률이 작으면 거꾸로 봐도 비슷하게 맞아요).
      // 화면에 '현재가'·'평가금액'이라는 칸 이름이 있으면(named) 그 이름을 따라요
      function asCost(e, h) {
        if (!(h.pair > 0) || h.named || !h.vRead || !h.pRead || h.costHow === 'screen' || h.usd || h.left > 0 || h.conflict || G.onTick(e, h.price) !== false || G.tickFit(e, h.v0, h.qty) !== false) return h;
        var o = {}, k, up = !(h.cost > 0) ? null : h.costHow === 'pnl' ? h.v0 - h.cost : h.v0 * (h.v0 / h.cost - 1);
        for (k in h) o[k] = h[k];
        o.cost = o.c0 = h.v0; o.costHow = 'screen'; o.costBacked = true; o.avg = o.pairUnit = h.price; o.vRead = o.pRead = false; o.v0 = 0;
        o.value = up === null ? 0 : h.v0 + up; o.price = up === null ? 0 : o.value / h.qty;
        return o;
      }
      // 한 주만 가진 종목은 '오늘 오르내린 금액 · 등락률'도 '손익 · 수익률'과 똑같이 맞아요. 다른 종목들에서는 그 자리가 손익이 아니면 'no', 견줄 종목이 없는데 뜻을 모르는 퍼센트가 남았으면 'maybe'
      function today(h) {
        var i = (h.roles || []).indexOf('G'), same = 0, other = 0;
        if (h.qty !== 1 || i < 0 || h.costHow !== 'pnl') return '';
        p.rows.forEach(function (r) { var o = r.how; if (!o || o === h || o.n !== h.n || o.qty === 1 || !o.pass) return; if (o.roles[i] === 'G' && o.gOk) same++; else other++; });
        return other > same ? 'no' : !same && h.pctLeft > 0 ? 'maybe' : '';
      }
      /** 맞춰 볼 식이 없는 줄인지: 단가·금액·손익·수익률 가운데 셋만 있어도 식이 하나는 나와요. 셋 이상인데 하나도 안 맞으면 틀리게 읽힌 숫자가 있는 거예요 */
      function few(ts) {
        var m = 0, s = 0, c = 0;
        (ts || []).forEach(function (t) { if (t.hint === 'x' || t.unit === 'qty' || t.decl) return; if (t.pct) c = 1; else if (t.sign) s = 1; else if (t.hint !== 'Q') m++; });
        return m + s + c < 3;
      }
      // 종목마다 1, 2, 3 …으로 하나씩 커지는 숫자는 수량이 아니라 순위예요
      var ranks = rankOf(p.rows), unitish = p.mode === 'coin' ? unitPage(p.rows) : false;
      // 손익·수익률·단가로 계산한 표(calc)는 반올림 범위 안에 정수가 하나인지만 본 거예요. '현재가 × 수량 = 평가금액'이 딱 떨어지는 줄이 다른 수량을 가리키면 자리를 잘못 본 표라 버려요
      var calcs = p.rows.filter(function (r) { return r.tm && r.tm.how === 'calc'; });
      if (calcs.some(function (r) {
        var e = r.list.length === 1 ? r.list[0] : null, ts = r.toks || [], w = e && e.market === 'KR' && e.price > 0 ? quotient(e, ts, e.price) : null;
        // 시세와 비슷한 값이 똑같이 두 번 나오면(현재가 = 평가금액) 1주예요
        var k = w ? w.k : e && e.price > 0 && ts.some(function (t) { return amount(t) && Math.abs(t.n / e.price - 1) <= 0.3 && ts.some(function (u) { return u !== t && amount(u) && u.n === t.n; }); }) ? 1 : 0;
        return k > 0 && k !== r.tm.qty;
      })) calcs.forEach(function (r) { r.tm = null; });
      p.rows.forEach(function (r) {
        var h = r.how || {}, tr = r.tm, T = tr && !tr.bad && tr.qty > 0 ? tr : null, cands = r.list.slice(), e = cands[0], note = '', sure = false;
        // 표 머리글만 보고 채운 수량(headQ)보다 식·호가로 맞춰 본 표의 결과가 믿을 만해요. 표가 수량 칸을 못 찾아 계산한 값(calc)이면 머리글 쪽을 써요
        if (h.headQ && T) { if (T.how === 'calc' && T.qty !== h.qty) T = tr = null; else h = {}; }
        // 손익·수익률·단가로 계산한 수량(calc)은 정수라, 소수점 아래까지 있는 코인에는 맞지 않아요
        if (T && p.mode === 'coin' && T.how === 'calc') T = tr = null;
        var unit = h.price > 0 ? h.price : h.qty > 0 && h.value > 0 ? h.value / h.qty : 0, cunit = h.avg > 0 ? h.avg : 0;
        // 이름이 같은 종목이 여럿이면(국내 주식과 미국 주식, 정방향과 인버스) 화면의 단가가 기준가와 맞는 쪽
        if (cands.length > 1 && (unit || cunit || T)) {
          var u0 = unit || cunit || (T.price > 0 ? T.price : T.value / T.qty);
          var fit = cands.filter(function (c) { return !!refFit(c, u0, h.usd || (T && T.usd), fx, !unit && !!cunit); });
          if (fit.length === 1) { e = fit[0]; cands = [e]; }
        }
        if (cands.length === 1 && !r.unknown) { h = asCost(e, h); unit = h.price > 0 ? h.price : h.qty > 0 && h.value > 0 ? h.value / h.qty : 0; cunit = h.avg > 0 ? h.avg : 0; }
        var one = cands.length === 1 && !r.unknown, ok = false, need = false, soft = false, vRead = !!h.vRead;
        var rf = refFit(e, unit, h.usd, fx, false), rfC = unit ? null : refFit(e, cunit, h.usd, fx, true), ref = rf === null ? null : !!rf, refC = rfC === null ? null : !!rfC;
        var usd = h.usd || rf === 'usd' || rfC === 'usd', near = !!refFit(e, h.pairUnit || unit, h.usd, fx, 'near'); // 짝(수량 × 단가 = 금액)이 맞은 그 단가
        var type = e.type, o = { type: type, code: one ? e.code : '', name: one ? e.name : r.name, market: e.market, kind: e.kind, first: r.name, cut: r.cut };
        if (h.qty > 0) o.qty = h.qty;
        // 달러로 적힌 금액은 매입금액(원)으로 쓰지 못해요
        if (h.cost > 0 && !(usd && e.market !== 'KR')) {
          o.cost = Math.round(h.cost);
          if (h.costHow !== 'screen') { o.costApprox = true; o.costLoose = h.costHow === 'rate' || (h.costHow === 'avg' && h.avg < 1000); }
        }
        if (h.value > 0 && !usd) o.value = Math.round(h.value);
        if (h.price > 0) o.price = h.price;
        if (!(h.qty > 0)) {
          // 수량이 화면에 없으면 지어내지 않아요(목록의 기준가는 며칠 지난 값이라 평가금액 ÷ 기준가로는 수량을 맞힐 수 없어요). 읽은 평가금액만 알려 줘요
          note = r.valueOnly > 0 ? '수량이 이 화면에 없어요(평가금액 ' + won(r.valueOnly) + '원). 수량을 넣어 주세요.' : NOTE.none;
          if (r.valueOnly > 0) o.value = r.valueOnly;
        }
        else if (!one) note = r.cut ? '이름이 잘려 있어요. 어느 종목인지 골라 주세요.' : '이름이 같은 종목이 여럿이에요. 어느 종목인지 골라 주세요.';
        else if (r.cut && ref !== true) note = '이름이 잘려 있어요. 종목이 맞는지 확인해 주세요.';
        else if (h.amb || h.vague) note = '수량으로 볼 수 있는 숫자가 여럿이에요. 맞는지 확인해 주세요.';
        else if (ref === false || refC === false) note = '읽은 값이 이 종목의 시세와 많이 달라요. 수량과 금액을 확인해 주세요.';
        // 수량은 적혀 있는데('10주' · '보유수량 10') 맞춰 볼 식이 없는 줄: 금액이 한두 가지뿐이면 어긋난 것이 아니라 견줄 숫자가 모자란 거예요. 지금 시세로 다시 봐요(useQuotes)
        else if (!(h.pass > 0) && !h.conflict && few(r.toks)) { soft = true; note = NOTE.check; }
        // 확인됨(sure, 바로 넣음): 수량이 들어간 식이 화면의 숫자로 빈틈없이 맞고, 그 식이 수량을 적힌 자릿수까지 잡아 줌(pinned: 1,342주와 1,343주가 구별됨)
        //   — 식이 둘 이상 맞았거나, '수량 × 단가 = 금액' 짝이 맞고 그 단가가 기준가의 ±20% 안.
        //   (숫자가 여럿이면 식 하나쯤은 우연히도 맞고, 관심 종목 목록의 '순번 1 · 현재가 · 등락 · 등락률'은 '1주 · 현재가 · 손익 · 수익률'과 똑같이 맞아서 식 하나로는 안 돼요)
        // 읽음(ok, 한 번 보고 넣음): '10주'처럼 단위가 붙은 수량 + 금액끼리 식이 맞고 + 한 주 값이 기준가와 어긋나지 않음. 수량을 검산할 식이 화면에 없어서, 수량의 숫자 하나가 틀리게 읽혀도 알 수 없어요.
        // 어느 쪽이든 풀이가 설명하지 못한 숫자가 남으면 안 돼요(틀리게 읽힌 숫자가 있다는 신호).
        // 국내 종목의 현재가와 '평가금액 ÷ 수량'은 늘 호가 단위에 맞아요. 평가 쪽으로 본 숫자는 안 맞는데 매입 쪽으로 본 숫자가 맞으면, 둘이 뒤바뀌었거나 어느 숫자가 틀리게 읽힌 거예요
        else if (h.left > 0 || h.conflict || (h.pRead && h.avg > 0 && G.onTick(e, h.price) === false && G.onTick(e, h.avg) === true) || (tickOn && !usd && G.tickFit(e, h.v0, h.qty) === false && (h.avg > 0 ? G.onTick(e, h.avg) : G.tickFit(e, h.c0, h.qty)) === true)) note = '화면의 숫자끼리 맞지 않는 것이 있어요. 수량과 금액을 확인해 주세요.';
        else if (moved(h, 2)) { note = '화면의 다른 종목들과 숫자 자리가 달라요. 수량을 확인해 주세요.'; delete o.cost; delete o.costApprox; delete o.costLoose; }
        else if (h.pooled) { note = NOTE.check; need = true; }
        else if (h.strong > 0 && h.pinned && ((h.pass >= 2 && (ref === true || (ref === null && !r.weak))) || (h.pair > 0 && near))) {
          if (!h.lone || loneOk || (many && !ones && T && T.qty === 1) || sameCol(h)) sure = true;
          else { soft = true; note = NOTE.check; }
        }
        else if (h.unitQty && h.pass > 0 && (ref === true || (ref === null && h.qpass > 0 && !r.weak))) ok = true;
        else { soft = h.pass > 0; note = h.pass > 0 || h.unitQty ? NOTE.check : '숫자의 뜻을 확실히 알 수 없었어요. 수량과 금액을 확인해 주세요.'; need = h.unitQty ? h.pass > 0 || !(h.left > 0) : p.mode === 'coin' && h.qpass > 0 && !r.weak; }
        if (ok && !sure && h.unitQty && !usd && tickOn && G.tickFit(e, h.v0, h.qty) === false) { ok = false; note = '평가금액을 수량으로 나눈 값이 실제 주식 값과 맞지 않아요. 수량을 확인해 주세요.'; }
        if (ok && !sure && moved(h, 1)) { ok = false; note = '화면의 다른 종목과 숫자 자리가 달라요. 수량을 확인해 주세요.'; }
        var td = sure || ok ? today(h) : '';
        if (td === 'no') { delete o.cost; delete o.costApprox; delete o.costLoose; }
        else if (td) { sure = false; ok = false; soft = true; note = '손익이 아니라 오늘 오르내린 금액일 수도 있어요. 매입금액이 맞으면 넣어 주세요.'; }
        // '10주'만 있고 한 주 값이 없는 화면: 숫자 하나만 다른 수량이 시세에 훨씬 가까우면 물어봐요('8주'가 '7주'로 읽힌 것)
        var bare = ok && !sure && h.unitQty && !(h.qpass > 0) && !usd && (h.value > 0 || h.v0 > 0);
        if (bare && G.suspect(e, h.value || h.v0, h.qty, e.price, 0.05)) { ok = false; need = true; note = NOTE.check; }
        // 표 전체로 본 결과
        if (one && tr && many) {
          // 수량이 다르거나, '읽음'인 줄의 금액이 다르면(옆 종목의 숫자를 가져와도 식이 우연히 맞을 때가 있어요) 물어봐요
          var far = function (x, y) { return x > 0 && y > 0 && Math.abs(x / y - 1) > 0.02; };
          if ((sure || ok) && T && (T.how === 'prod' || T.how === 'tick') && (Math.abs(T.qty - o.qty) > 1e-9 || (!sure && !T.usd && !h.usd && !T.swap && (far(T.value, h.value) || far(T.cost, h.cost))))) { sure = false; ok = false; need = false; note = '화면의 다른 종목들과 숫자 자리가 달라요. 수량을 확인해 주세요.'; }
          else if (ok && !sure && tr.bad) { ok = false; need = false; note = NOTE.odd; }
        }
        if (one && !sure && !ok && tr) {
          var tu = T ? (T.price > 0 ? T.price : T.value / T.qty) : 0, tf = T ? refFit(e, tu, tr.usd, fx, false) : null, tUsd = tr.usd || tf === 'usd';
          if (T && tf !== '') {
            var sameQ = !(h.qty > 0) || Math.abs(h.qty - T.qty) <= 1e-9, readQ = h.qty;
            if (!many && h.qty > 0 && sameQ) T = null; // 종목이 하나뿐이면 표로 새로 알 것이 없어요
            else {
              o.qty = T.qty; if (T.price > 0) o.price = T.price; vRead = !!T.vRead;
              if (!tUsd || e.market === 'KR') { o.value = Math.round(T.value); o.cost = Math.round(T.cost); o.costApprox = !T.cRead; o.costLoose = !T.cRead && T.avg > 0 && T.avg < 1000; } else if (tUsd) { delete o.cost; delete o.value; usd = true; }
              need = false; note = NOTE.check;
            }
            if (!T) ok = false;
            else if (T.loose) note = NOTE.odd;
            // '1주'로 읽혔는데 매입단가·현재가·손익으로 따져 보면 10주일 때: 계산한 쪽을 채우고 알려 줘요
            else if (!sameQ && h.unitQty) note = '수량이 ' + readQ + (p.mode === 'coin' ? '개' : '주') + '로 읽혔는데, 다른 숫자들로 계산하면 ' + T.qty + (p.mode === 'coin' ? '개' : '주') + '예요. 맞는지 확인해 주세요.';
            else if (T.swap) note = '어느 숫자가 매입 쪽인지 확실하지 않아요. 매입금액을 확인해 주세요.';
            else if (T.how === 'calc') { soft = true; note = '화면에 수량이 없어서 손익·수익률·매입단가로 계산했어요. 맞으면 넣어 주세요.'; }
            // 확인된 수량이 모두 1이면 관심 종목 목록일 수도 있어요. 지금 시세와 견줘도 똑같이 맞아서(1 × 현재가) 늘 물어봐요
            else if (ones) soft = many;
            else if (!many) need = true;
            else if (T.how === 'prod') ok = true;
            else if (alone(h)) note = NOTE.odd;
            // 한 주 값이 화면에 없을 때: 수량의 숫자 하나가 틀리게 읽혀도 호가 단위와 시세에 맞아 보이는 다른 수량이 있으면 물어봐요(지금 시세를 받을 수 있으면 그걸로 다시 봐요)
            else if (T.how === 'tick' && refFit(e, tu, false, fx, 'near') === 'krw' && !G.lookalike(e, T.value, T.qty, e.price * 0.7, e.price * 1.4)) ok = bare = true;
            // 코인 수량은 소수점 아래로 길어서 끝자리까지는 늘 못 가려요. 수량 × 단가가 맞은 줄이면 지금 시세로 다시 보고, 못 보면 한꺼번에 넣게만 해요
            else { need = T.how !== 'unit' || p.mode === 'coin'; soft = need; }
            if (ok) note = '';
          } else if (T) { if (!(o.qty > 0)) o.qty = T.qty; note = '읽은 값이 이 종목의 시세와 많이 달라요. 수량과 금액을 확인해 주세요.'; }
          else if (tr.bad) { if (many && tr.qty > 0 && !(h.qty > 0)) o.qty = tr.qty; if (many) { need = false; if (o.qty > 0) note = NOTE.odd; } }
          else if (!(h.qty > 0) && tr.cost > 0 && !tUsd && !unitish) { o.cost = Math.round(tr.cost); o.costApprox = !tr.cRead; o.value = Math.round(tr.value); note = NOTE.noQty; }
        }
        if (r.unknown) {
          if (T) { o.qty = T.qty; o.cost = Math.round(T.cost); o.value = Math.round(T.value); }
          else if (tr) { o.cost = Math.round(tr.cost); o.value = Math.round(tr.value); }
          sure = false; ok = false; need = false; note = '이름을 종목 목록에서 찾지 못했어요. 어느 종목인지 골라 주세요.';
        }
        if (r.fuzzy) { sure = false; ok = false; need = false; note = !one ? '이름이 조금 다르게 읽혔어요(' + r.name + '). 어느 종목인지 골라 주세요.' : nkey(r.name) === nkey(e.name) ? '이름 옆에 다른 글이 섞여 있어요. 종목과 수량이 맞는지 확인해 주세요.' : '이름이 조금 다르게 읽혔어요(' + r.name + '). 종목과 수량이 맞는지 확인해 주세요.'; }
        if (e.market === 'KR' && o.qty > 0 && Math.abs(o.qty - Math.round(o.qty)) > 1e-9 && !h.unitQty) { sure = false; ok = false; need = false; note = note || '수량이 소수예요. 맞는지 확인해 주세요.'; }
        // 화면에 없는 금액이 백억 원을 넘게 계산되면(화면에 있는 금액이면 천억 원) 한 주 값 같은 딴 숫자를 수량으로 본 거예요
        if (Math.max(o.value || 0, o.cost || 0) >= (vRead || h.costHow === 'screen' ? 1e11 : 1e10)) { sure = false; ok = false; need = false; soft = false; delete o.qty; delete o.cost; delete o.value; note = NOTE.none; }
        // 물어보는 줄인데 수량 칸에 한 주 값 같은 숫자가 들어가면 채워 두지 않아요
        if (!sure && !ok && o.qty >= 1000 && !h.unitQty && e.price > 0 && o.qty >= e.price * 0.5 && o.qty <= e.price * 2) { delete o.qty; delete o.cost; delete o.value; need = false; soft = false; note = NOTE.none; }
        if (usd && e.market !== 'KR' && (sure || ok)) o.usdNote = true;
        // 바로 넣거나 한 번 보고 넣는 줄: 뒷받침되지 않은 매입금액은 넣지 않아요(수량만). 물어보는 줄에는 읽은 값을 그대로 채워 둬요(사람이 보고 고침)
        if ((sure || ok) && o.cost > 0 && !h.costBacked && !(ok && T)) { delete o.cost; delete o.costApprox; delete o.costLoose; }
        o.sure = sure; o.ok = sure || ok; o.note = note;
        // 거래소의 시세 목록 화면('BTC/KRW' · '1,234백만')은 보유 화면이 아니라, 시세와 견주지도 한꺼번에 넣지도 않아요
        if (p.market) need = soft = false;
        // 확인받을 줄이지만 화면의 숫자끼리 어긋난 것은 없는 줄(soft). 이런 줄이 여럿이면 화면에서 한꺼번에 넣을 수 있어요.
        // 그 뒤에 다른 까닭이 적혔거나(note 가 바뀜), 숫자 하나만 다른 수량이 시세에 훨씬 가까우면 하나씩 보게 해요
        if (one && soft && !o.ok && o.qty > 0 && !r.cut && /맞으면 넣어 주세요\.$/.test(note) && !(!usd && o.value > 0 && G.suspect(e, o.value, o.qty, e.price, 0.05))) o.soft = true;
        // 지금 시세로 한 번 더 검산해 볼 수 있는 줄(useQuotes). 평가금액이 화면에 있을 때만: '수량 × 현재가'로 계산한 값은 수량이 틀려도 시세와 늘 맞아요
        if (one && need && vRead && !o.ok) o.need = true;
        // 코인은 정확한 기준가가 없어요(목록의 값은 어림값). 단위가 붙은 수량과 '현재가 ÷ 매입단가 = 수익률'만 있는 줄은, 화면의 현재가가 지금 시세와 비슷하면 한꺼번에 넣을 수 있게만 해요(소수 자릿수가 많은 수량을 검산할 길이 없어서 '읽음'으로는 보지 않아요)
        if (one && need && !vRead && !o.ok && p.mode === 'coin' && h.unitQty && h.pass > 0 && h.pRead && h.price > 0 && !(h.left > 0) && !h.conflict) o.needP = h.price;
        // 수량과 단가 가운데 어느 쪽이 수량인지 못 가린 코인: 지금 시세로 가려요(flip: 뒤바꿔 봤을 때의 수량)
        if (one && h.vague && !o.ok && !p.market && !h.amb && !(h.left > 0) && !h.conflict && !r.weak && ref !== false && o.qty === h.qty && h.flip > 0 && o.value > 0) o.flip = h.flip;
        if ((o.need || o.flip) && !T && o.cost > 0 && !h.costBacked) o.weakCost = true; // 시세로는 수량만 검산돼요. 매입금액은 뒷받침되지 않은 줄
        // 식으로 검산하지 못했거나 수량을 못 찾은 줄은 그 줄의 숫자들을 넘겨 둬요: 한 주 값(며칠 지난 기준가, 그다음 지금 시세)과 맞춰 봐요
        if (one && !o.ok && !usd && !r.fuzzy && !p.market && (r.toks || []).length && ((h.qty > 0 && !(h.pass > 0) && o.qty === h.qty) || !(o.qty > 0))) {
          o.nums = r.toks.map(function (t) { return { n: t.n, sign: t.sign, pct: t.pct, unit: t.unit || (mine(t) ? 'qty' : ''), dec: t.dec, hint: t.hint, hard: !!t.hard, rank: ranks.indexOf(t.n) >= 0 && !t.unit && !t.hint }; });
          o.said = h.qty > 0 && !!h.unitQty; o.held = !!p.held;
          // 적힌 수량 옆에 '매입금액'이나 '매입단가'라고 적힌 숫자가 있으면 그것도 채워 둬요
          var paid = o.said && !(o.cost > 0) ? costOf(r.toks, h.qty, !!h.headQ) : null;
          if (paid) { o.cost = Math.round(paid.cost); if (paid.approx) o.costApprox = true; if (paid.loose) o.costLoose = true; }
          // 코인 수량은 소수점 아래로 길게 적혀요. 다섯 자리 넘는 숫자가 하나뿐이면 채워 두고 물어봐요(목록의 값은 어림값이라, 지금 시세를 받기 전에는 제대로 견줄 수 없어요)
          var deep = p.mode === 'coin' && !(o.qty > 0) ? r.toks.filter(function (t) { return t.dec >= 5 && t.n > 0 && !t.pct && !t.sign && t.unit !== 'krw' && t.unit !== 'usd' && (!t.hint || t.hint === 'Q') && !(e.about > 0 && t.n * e.about < 1); }) : []; // 다 해도 1원이 안 되면 수량이 아니라 한 개 값이에요(시바이누 0.01678)
          if (deep.length === 1) { o.qty = deep[0].n; o.deep = true; o.soft = o.held; o.note = NOTE.seems; }
          if (e.price > 0) matchPrice(o, e.market === 'US' ? e.price * (fx || 1400) : e.price, false);
          else if (unitish && tr && !tr.bad && tr.value > 0) matchPrice(o, tr.value, false);
        }
        function mine(t) { return p.mode === 'coin' && !!t.sym && t.sym === e.code; }
        if (one && ok && !sure && bare && o.value > 0) o.bare = true; // '읽음'이지만 한 주 값이 화면에 없던 줄. 지금 시세를 알면 다시 봐요
        if (r.unknown) { var nr = book ? book.near(r.name, { mode: p.mode }) : null; cands = nr ? nr.list : []; }
        if (!one && cands.length) o.cands = cands.slice(0, 5).map(function (c) { return { code: c.code, name: c.name, market: c.market, type: c.type }; });
        var key = r.unknown ? '?' + nkey(r.name) : e.market + ':' + e.code, old = one || r.unknown ? by[key] : null;
        if (old) {
          // 겹치게 찍은 사진의 같은 종목은 한 번만. 수량이 다르면 물어봐요. 더 확실한 쪽을 남겨요
          if (old.qty > 0 && o.qty > 0 && Math.abs(old.qty - o.qty) > 1e-9) { old.sure = false; old.ok = false; old.need = false; old.note = '같은 종목이 두 번 나오는데 수량이 달라요(' + old.qty + ' · ' + o.qty + '). 맞는지 확인해 주세요.'; }
          else if ((!old.sure && o.sure) || (!old.ok && o.ok) || (!(old.qty > 0) && o.qty > 0)) { items[items.indexOf(old)] = o; by[key] = o; }
          return;
        }
        if (one || r.unknown) by[key] = o;
        items.push(o);
      });
    });
    var broker = '';
    pages.forEach(function (p) { if (!broker && p.broker) broker = p.broker; });
    var acc = {
      source: 'any', mode: first.mode, broker: broker || (first.mode === 'coin' ? '코인 거래소' : '증권 앱'), label: '보유 종목', number: '', items: items, cash: cash, cashSure: false,
      complete: false, totals: {}, pages: pages.length, notes: []
    };
    allOnes(acc);
    acc.notes = notesOf(acc);
    return acc;
  }
  /** 계산한 수량이 모든 종목에서 1주면, 평가금액이 아니라 현재가를 읽은 거예요(수량이 안 보이는 화면). 채운 것을 지우고 비워 둬요 */
  function allOnes(acc) {
    var calc = acc.items.filter(function (it) { return it.calc > 0 && !it.ok; });
    if (calc.every(function (it) { return it.calc === 1; })) calc.forEach(function (it) { delete it.qty; delete it.calc; it.soft = false; it.note = '수량이 화면에 없어요. 수량을 넣어 주세요.'; });
  }
  var NOTE = {
    check: '화면의 숫자로 수량을 검산하지 못했어요. 맞으면 넣어 주세요.',
    odd: '화면의 숫자끼리 맞지 않는 것이 있어요(틀리게 읽혔을 수 있어요). 수량과 금액을 확인해 주세요.',
    noQty: '수량을 찾지 못했어요. 매입금액은 읽었으니 수량만 넣어 주세요.',
    seems: '수량으로 보이는 숫자를 채워 뒀어요. 맞으면 넣어 주세요.',
    none: '수량을 읽지 못했어요. 수량을 넣어 주세요.'
  };
  function notesOf(acc) {
    var notes = [], items = acc.items;
    if (items.some(function (x) { return x.usdNote; })) notes.push('달러로 적힌 금액은 매입금액으로 넣지 않았어요. 종목을 눌러 원화 매입금액을 넣으면 손익이 나와요.');
    if (items.some(function (x) { return x.ok && !(x.cost > 0) && !x.usdNote; })) notes.push('매입금액이 화면에 없는 종목은 수량만 넣어요. 종목을 눌러 매입금액을 넣으면 손익이 나와요.');
    notes.push('화면에 안 보인 종목은 조금 올려서 한 장 더 캡처해 주세요. 겹친 종목은 한 번만 넣어요.');
    return notes;
  }

  /** 종목마다 하나씩 커지는 작은 숫자들(1, 2, 3 …)의 값. 이웃한 종목의 절반 넘게 그래야 해요 */
  function rankOf(rows) {
    var out = [], hit = 0, i;
    function ints(r) { return (r.toks || []).filter(function (t) { return !t.pct && !t.sign && !t.unit && !t.hint && !t.dec && t.n < 1000; }).map(function (t) { return t.n; }); }
    for (i = 1; i < rows.length; i++) {
      var a = ints(rows[i - 1]), b = ints(rows[i]), f = a.filter(function (n) { return b.indexOf(n + 1) >= 0; });
      if (f.length) { hit++; f.forEach(function (n) { out.push(n, n + 1); }); }
    }
    return hit * 2 > rows.length - 1 ? out : [];
  }

  /**
   * 전체 금액 없이 한 개 값만 적힌 코인 화면인지('25,000 · 97.10 · 132 · +35.94%'): 표에서 매입금액·평가금액으로 본 두 숫자가 어림값에 가깝고,
   * 남은 숫자로 나누면 어림값에서 훨씬 멀어지면 그 둘은 금액이 아니라 매입단가·현재가예요
   */
  function unitPage(rows) {
    var L = 0;
    rows.forEach(function (r) {
      var t = r.tm, e = r.list.length === 1 ? r.list[0] : null; if (!t || t.bad || t.qty > 0 || !(t.value > 0) || !e || !(e.about > 0)) return;
      var rest = (r.toks || []).filter(function (x) { return !x.pct && !x.sign && x.n > 0 && x.n !== t.value && x.n !== t.cost; });
      L += rest.length ? Math.max(-8, Math.min(8, MT.Grid.leaning(t.value, t.value / rest[0].n, e.about))) : 0;
    });
    return L > 0;
  }

  // ---- 한 주 값(시세)과 맞춰 보기 --------------------------------------------------------
  /**
   * 식으로 검산하지 못한 줄(it.nums: 그 줄의 숫자들)을 한 주 값 p 와 맞춰 봐요. live: p 가 지금 시세인지(며칠 지난 기준가면 채워 두기만 하고 물어봐요).
   *  ① 수량 × 시세가 화면의 금액과 맞는 짝(국내 ±3%에 호가 단위까지, 코인·소수 수량 ±1%)이 하나면 '읽음'. 매입금액은 칸 이름이 분명할 때만 넣고, 아니면 채워 두고 물어봐요
   *  ② ±30% 안의 짝이 하나면 채워 두고 물어봐요
   *  ③ 한 주 값만 보이는 줄: 남은 숫자가 하나면 그것이 수량. 채워 두고 물어봐요
   *  ④ 수량으로 볼 숫자가 아예 없는 줄: 평가금액 ÷ 시세가 딱 떨어지면 그 수량을 채워 두고 물어봐요
   * 돌려줌: 바뀐 것이 있는지
   */
  function matchPrice(it, p, live) {
    var G = MT.Grid, coin = it.type === '코인', ns = it.nums, near = [], exact = [], best;
    function money(t) { return amount(t) && !(coin && t.dec >= 5 && t.n >= 1); }
    function count(t) {
      if (t.pct || t.sign || !(t.n > 0) || t.unit === 'krw' || t.unit === 'usd') return false;
      if (it.said) return Math.abs(t.n - it.said0) <= 1e-9;
      if (t.rank) return false; // 순위 숫자가 거래대금 같은 딴 금액과 우연히 맞을 수 있어요
      return (!t.hint || t.hint === 'Q') && !t.unit && t.n !== 1 && (coin ? Math.abs(t.n / p - 1) > 0.5 : it.market !== 'KR' || !t.dec);
    }
    // 기준가로 한 번 채워 둔 것은 지우고, 처음 읽은 값에서 다시 시작해요
    var F = ['qty', 'cost', 'costApprox', 'costLoose', 'value', 'soft', 'note', 'calc'];
    if (!it.was) { it.was = {}; F.forEach(function (f) { it.was[f] = it[f]; }); if (it.said) it.said0 = it.qty; }
    else F.forEach(function (f) { if (it.was[f] === undefined) delete it[f]; else it[f] = it.was[f]; });
    ns.forEach(function (q) {
      if (count(q)) ns.forEach(function (v) {
        if (v === q || !money(v)) return;
        var off = Math.abs(v.n / q.n / p - 1), tol = coin || q.dec ? 0.01 : 0.03, z = { q: q, v: v, off: off };
        if (off > 0.3) return;
        near.push(z);
        if (live && off <= tol && G.tickFit(it, v.n, q.n) !== false && (coin || q.dec || !G.lookalike(it, v.n, q.n, p * (1 - tol), p * (1 + tol)))) exact.push(z);
      });
    });
    function only(list) { // 수량이 하나로 정해지면 그 짝들 가운데 '평가금액' 칸 이름이 붙은 것, 없으면 가장 가까운 것
      if (!list.length || list.some(function (z) { return Math.abs(z.q.n - list[0].q.n) > 1e-9; })) return null;
      return list.slice().sort(function (a, b) { return (b.v.hint === 'V') - (a.v.hint === 'V') || a.off - b.off; })[0];
    }
    best = only(exact);
    // 시세와 거의 같은 숫자가 따로 있고 그 숫자와 다른 숫자의 비율이 수익률과 맞으면(현재가 ÷ 매입단가), 어림으로 맞은 짝은 보지 않아요
    if (!best && ns.some(function (t) { return plain(t) && Math.abs(t.n / p - 1) <= 0.05 && avgOf(t); })) near = [];
    if (best || (best = only(near))) {
      var ok = exact.indexOf(best) >= 0, c = costFrom(ns, best);
      it.qty = best.q.n; it.value = Math.round(best.v.n);
      delete it.cost; delete it.costApprox; delete it.costLoose;
      if (c) { it.cost = Math.round(c.cost); if (c.approx) it.costApprox = true; if (c.loose) it.costLoose = true; }
      if (ok && !(c && !c.backed)) { it.ok = true; it.soft = false; it.note = ''; }
      else { it.soft = !(c && c.clash) && !(live && best.off > 0.1); it.note = c && c.clash ? NOTE.odd : ok ? '수량은 지금 시세와 맞아요. 매입금액도 맞으면 넣어 주세요.' : NOTE.check; }
      return true;
    }
    // 채워 둔 수량은 그대로 두고, 화면의 금액이 시세와 동떨어져 있으면 한꺼번에 넣는 줄에서만 빼요
    function strange() { if (!it.soft || !ns.some(money) || ns.some(function (t) { return money(t) && Math.abs(t.n / p - 1) <= 0.3; })) return false; it.soft = false; return true; }
    if (it.said) return strange();
    if (it.qty > 0 && !it.deep) return false;
    // 한 주 값: 시세에 가장 가까운 숫자. '한 주 값 ÷ 다른 숫자 = 수익률'이 맞으면 그 다른 숫자가 매입단가예요
    function avgOf(t) { return avgIn(ns, t); }
    var one = null, avg = null, off1 = 0.3;
    ns.forEach(function (t) {
      if (!plain(t) || !(!t.hint || t.hint === 'P' || t.hint === 'V') || Math.abs(t.n / p - 1) > off1) return;
      var a = avgOf(t);
      if (!one || (!!a && !avg) || (!!a === !!avg && Math.abs(t.n / p - 1) < Math.abs(one.n / p - 1))) { one = t; avg = a; }
    });
    // 수량이 없어도 한 주 값과 금액이 나란히 보이면 그 몫이 수량이에요
    var w = coin || it.deep ? null : quotient(it, ns, p);
    if (w) {
      var got = w.unsure ? null : paidFor(ns, w, one && one.n === w.u.n ? avg : avgOf(w.u));
      it.qty = w.k; delete it.cost; delete it.costApprox; delete it.costLoose; delete it.value;
      if (w.v && !w.unsure) it.value = Math.round(w.v.n);
      if (got) { it.cost = Math.round(got.cost); if (got.approx) it.costApprox = true; if (got.loose) it.costLoose = true; }
      if (!w.named) it.calc = w.k;
      it.soft = (w.named || (!!it.held && w.k > 1)) && (!w.v || Math.abs(w.v.n / w.k / p - 1) <= 0.3);
      it.note = w.v ? '화면에 수량이 없어서 평가금액을 현재가로 나눴어요. 맞으면 넣어 주세요.' : '화면에 수량이 없어서 매입금액을 매입단가로 나눴어요. 맞으면 넣어 주세요.';
      return true;
    }
    // 부호 없이 적힌 손익이나 오늘 등락(62,200 · 1,084 · 1.77%)은 수량이 아니에요
    function moved(t) { return !!one && ns.some(function (r) { return r.pct && r.n > 0 && [1, -1].some(function (s) { var b = one.n - s * t.n; return b > 0 && Math.abs(100 * t.n / b - r.n) <= 0.02 + 100 * ulp(t) / b; }); }); }
    var left = ns.filter(function (t) { return count(t) && t !== one && t !== avg && !moved(t) && !(t.n >= p * 0.2 && t.n <= p * 5) && t.n * p < 1e10; });
    if (one && left.length && left.every(function (t) { return t.n === left[0].n; }) && (coin ? it.held : left[0].n <= 10000)) { // 단위 없이 1만이 넘으면 수량이 아니라 금액일 수 있어요
      it.qty = left[0].n; it.value = Math.round(one.n * it.qty); it.soft = !!it.held;
      delete it.cost; delete it.costApprox; delete it.costLoose;
      if (avg) { it.cost = Math.round(avg.n * it.qty); it.costApprox = true; it.costLoose = avg.n < 1000; }
      it.note = NOTE.seems;
      return true;
    }
    if (it.deep) {
      if (Math.abs(it.qty / p - 1) > 0.5 && it.qty * p >= 1) return strange();
      delete it.qty; it.soft = false; it.note = NOTE.none; // 수량이 아니라 한 개 값이었어요(값이 1원도 안 되는 코인)
      return true;
    }
    var named = labeled(ns, 'V'), val = named ? named.n : it.value, unit = labeled(ns, 'P'), hit = named, two = false;
    // 칸 이름이 없으면 어느 쪽이 평가금액인지 몰라요(매입금액 · 평가금액). 지금 시세로 딱 나눠지는 쪽이 하나면 그것이 평가금액이에요
    if (live && !coin && !named && it.market === 'KR') ns.forEach(function (t) {
      if (!amount(t) || (t.hint && t.hint !== 'V') || (t.unit !== 'krw' && t.n !== it.value)) return;
      var k = G.qtyByPrice(it, t.n, p, 0.015);
      if (!k) return;
      if (hit && G.qtyByPrice(it, hit.n, p, 0.015) !== k) two = true; else hit = hit && hit.n === it.value ? hit : t;
    });
    if (two) return false;
    if (hit) val = hit.n;
    if (!live || coin || !(val > 0) || (!named && unit && Math.abs(unit.n - val) < 1)) return false;
    var n = G.qtyByPrice(it, val, p, it.market === 'KR' ? 0.015 : 0.01);
    // 1주로 나오면 평가금액이 아니라 현재가를 읽은 것일 수 있어요(관심 종목 화면, 수량을 못 읽은 줄). '현재가'라고 적혀 있거나 수량으로 볼 숫자가 따로 있으면 채우지 않고, 채워도 한꺼번에 넣는 줄로 치지 않아요
    if (!n || (n === 1 && !named && ns.some(function (t) { return (t.hint === 'P' && Math.abs(t.n / p - 1) <= 0.03) || count(t); }))) return false;
    // 화면에 수량일 만한 다른 숫자가 있으면(평가금액이 아니라 매입금액을 본 것일 수 있어요: '2 · 83,236원') 계산한 수량을 채우지 않아요
    if (ns.some(function (t) { return count(t) && t.n !== n && Math.abs(Math.log(val / t.n / p)) <= 1.1; })) return false;
    if (hit) {
      // 다른 숫자를 평가금액으로 보고 정한 매입금액은 버리고 다시 찾아요
      if (it.value !== val) { it.value = Math.round(val); delete it.cost; delete it.costApprox; delete it.costLoose; }
      var pay = it.cost > 0 ? null : paidFor(ns, { k: n, u: one && one !== hit ? one : { n: p }, v: hit }, avg);
      if (pay) { it.cost = Math.round(pay.cost); if (pay.approx) it.costApprox = true; if (pay.loose) it.costLoose = true; }
    }
    it.calc = named ? 0 : n; // 칸 이름 없이 계산한 줄. 모든 종목이 1주로 나오면 현재가를 읽은 것이라 useQuotes 가 지워요
    it.qty = n; it.soft = n !== 1 || !!named; it.note = '화면에 수량이 없어서 평가금액과 지금 시세로 계산했어요. 맞으면 넣어 주세요.';
    return true;
  }
  /** 금액(평가금액·매입금액)일 수 있는 숫자인지 / 한 주 값일 수 있는 숫자인지 */
  function amount(t) { return !t.pct && !t.sign && t.n > 0 && t.unit !== 'qty' && t.unit !== 'usd' && t.unit !== 'ea' && t.hint !== 'x' && t.hint !== 'Q' && !(t.hard && t.hint !== 'V'); }
  function plain(t) { return !t.pct && !t.sign && t.n > 0 && t.unit !== 'qty' && t.unit !== 'usd' && t.hint !== 'x'; }
  /** 현재가로 보는 t 와 '현재가 ÷ 매입단가 = 수익률'이 맞는 매입단가 */
  function avgIn(ns, t) { return ns.filter(function (u) { return u !== t && plain(u) && (!u.hint || u.hint === 'A' || u.hint === 'C') && ns.some(function (r) { return r.pct && r.n > 0 && (r.sign ? [r.sign === '-' ? -1 : 1] : [1, -1]).some(function (s) { return Math.abs(100 * (t.n / u.n - 1) - s * r.n) <= 0.02 + 100 * (ulp(u) + ulp(t)) / u.n; }); }); })[0] || null; }
  /** 그 칸 이름이 분명히 붙은 금액(하나일 때만) */
  function labeled(ns, hint) { var f = ns.filter(function (t) { return t.hint === hint && t.hard && !t.pct && !t.sign && t.n > 0 && t.unit !== 'usd' && t.unit !== 'qty'; }); return f.length === 1 ? f[0] : null; }
  /**
   * 수량이 화면에 없는 주식: '현재가 × 수량 = 평가금액', '매입단가 × 수량 = 매입금액'이 딱 떨어지는 몫. 칸 이름이 있으면 그 칸끼리 보고,
   * 없으면(국내만) 시세와 비슷한 값과 그 배수를 봐요. 몫이 하나로 정해질 때만. 돌려줌: { k: 수량, u: 한 주 값, v: 평가금액(매입 쪽으로 구했으면 null), named } 또는 null
   */
  function quotient(it, ns, p) {
    function times(u, t, slack) { var k = Math.round(t.n / u.n); return k >= 1 && k <= 1e6 && Math.abs(u.n * k - t.n) <= 1 + slack * k && (slack * k + 1) * 2 < u.n ? k : 0; }
    var P = labeled(ns, 'P'), V = labeled(ns, 'V'), A = labeled(ns, 'A'), C = labeled(ns, 'C'), whole = [];
    // 국내 주식의 현재가는 원 단위라 딱 맞고, 매입단가와 원으로 바꾼 해외 주식 값은 반올림한 값이에요
    var a = P && V ? times(P, V, it.market === 'KR' ? 0 : 0.5) : 0, b = A && C ? times(A, C, 0.5) : 0;
    if (a && b && a !== b) return null;
    if (a || b) return { k: a || b, u: a ? P : A, v: a ? V : V && Math.abs(V.n / b / p - 1) <= 0.3 ? V : null, named: true };
    if (it.market !== 'KR' || (P && V) || (A && C)) return null; // 칸 이름이 있는데 안 맞으면 틀리게 읽힌 숫자가 있는 거예요
    ns.forEach(function (u) {
      if (!plain(u) || (u.hint && u.hint !== 'P') || Math.abs(u.n / p - 1) > 0.3) return;
      ns.forEach(function (t) {
        if (t === u || (t.hint && t.hint !== 'V') || !amount(t) || (!t.unit && !t.hint && t.n <= 10000 && t.n !== u.n)) return; // 단위 없는 작은 숫자는 수량일 수도 있어요
        var k = times(u, t, 0);
        if (k >= 1) whole.push({ k: k, u: u, v: t, named: false });
      });
    });
    // 똑같은 값이 두 번(현재가 = 평가금액)이면 1주예요. 시가·고가가 현재가와 같은 것일 수도 있어서, 몫이 2 이상인 짝이 있으면 그쪽을 봐요
    if (whole.some(function (x) { return x.k > 1; })) whole = whole.filter(function (x) { return x.k > 1; });
    if (!whole.length || whole.some(function (x) { return x.k !== whole[0].k; })) return null;
    // 매입단가 × 수량 = 매입금액도 딱 떨어지면 짝이 둘이에요. 지금 값인 쪽은 수익률, 부호 있는 손익, 시세 차례로 가려요
    if (whole.length > 1) {
      var by = [
        function (x) { return !!avgIn(ns, x.u); },
        // 수수료를 뺀 수익률은 조금 어긋나요(-16.27%가 -16.47%로)
        function (x) { return whole.some(function (y) { return y.u.n !== x.u.n && ns.some(function (r) { return r.pct && r.n > 0 && (r.sign ? [r.sign === '-' ? -1 : 1] : [1, -1]).some(function (s) { return Math.abs(100 * (x.u.n / y.u.n - 1) - s * r.n) <= 0.6; }); }); }); },
        function (x) { return whole.some(function (y) { return y.v.n !== x.v.n && ns.some(function (g) { return !g.pct && g.sign && Math.abs((g.sign === '-' ? -g.n : g.n) - (x.v.n - y.v.n)) <= Math.max(2, y.v.n * 0.005); }); }); },
        function (x) { return Math.abs(x.u.n / p - 1) <= 0.02; }
      ];
      for (var i = 0; i < by.length; i++) {
        var some = whole.filter(by[i]);
        if (some.length && some.every(function (x) { return x.v.n === some[0].v.n && x.u.n === some[0].u.n; })) return some[0];
      }
      if (whole.some(function (x) { return x.v.n !== whole[0].v.n; })) whole[0].unsure = true;
    }
    return whole[0];
  }
  /** 몫으로 구한 수량(w)의 매입금액. avg: 수익률과 맞은 매입단가. 어느 쪽인지 분명하지 않으면 null(비워 두고 사람이 넣어요). 돌려줌: { cost, approx, loose } 또는 null */
  function paidFor(ns, w, avg) {
    var c = costOf(ns, w.k, false), i, j;
    if (c) return c;
    if (avg) return { cost: avg.n * w.k, approx: true, loose: avg.n < 1000 };
    if (!w.v || !w.u) return null;
    var m = ns.filter(function (t) { return t !== w.u && t !== w.v && !t.hint && !t.pct && !t.sign && t.n > 0 && t.unit !== 'qty' && t.unit !== 'usd'; });
    for (i = 0; i < m.length; i++) for (j = 0; j < m.length; j++) if (i !== j && w.k > 1 && Math.abs(m[i].n * w.k - m[j].n) <= 1 + 0.5 * w.k && Math.abs(Math.log(m[j].n / w.v.n)) <= 1.1) return { cost: m[j].n };
    if (m.length === 1) {
      var x = Math.abs(Math.log(m[0].n / w.u.n)), y = Math.abs(Math.log(m[0].n / w.v.n));
      if (x <= 0.9 && y > 0.9) return { cost: m[0].n * w.k, approx: true, loose: m[0].n < 1000 };
      return y <= 0.9 && x > 0.9 ? { cost: m[0].n, approx: true } : null;
    }
    if (m.length) return null;
    // 평가금액 − 손익 = 매입금액. 칸 이름이 없으면 손익과 수익률이 서로 맞을 때만 믿어요(하나뿐이면 오늘 오르내린 것일 수도 있어요)
    var v = w.v.n, side = function (t) { return t.sign === '-' ? -1 : 1; }, gs = ns.filter(function (t) { return t.sign && !t.pct && t.n > 0 && t.unit !== 'usd' && (!t.hint || t.hint === 'G'); }), rs = ns.filter(function (t) { return t.pct && t.n > 0 && (!t.hint || t.hint === 'R'); });
    for (i = 0; i < gs.length; i++) {
      var g = side(gs[i]) * gs[i].n, paid = v - g;
      if (paid > v * 0.05 && ((gs[i].hint === 'G' && gs[i].hard) || rs.some(function (r) { return (!r.sign || side(r) === side(gs[i])) && Math.abs(Math.abs(100 * g / paid) - r.n) <= 0.02; }))) return { cost: paid, approx: true };
    }
    var R = rs.filter(function (r) { return r.hint === 'R' && r.hard && r.sign; });
    return R.length === 1 && 100 + side(R[0]) * R[0].n > 5 ? { cost: v / (1 + side(R[0]) * R[0].n / 100), approx: true, loose: true } : null;
  }
  /** 칸 이름이 분명한 매입금액, 없으면 수량 × 매입단가. top: 표 머리글에서 온 칸 이름도 믿을지. 돌려줌: { cost, approx, loose } 또는 null */
  function costOf(ns, q, top) {
    function of(k) { var f = ns.filter(function (t) { return t.hint === k && (t.hard || (top && t.top)) && !t.sign && !t.pct && t.n > 0 && t.unit !== 'usd'; }); return f.length === 1 ? f[0] : null; }
    var C = of('C'), A = of('A');
    return C ? { cost: C.n } : A ? { cost: A.n * q, approx: true, loose: A.n < 1000 } : null;
  }
  /** 수량 × 시세가 맞은 짝을 빼고 남은 숫자에서 매입금액 찾기. backed: 칸 이름이 뜻을 분명히 알려 주는지(표 머리글은 '수량'·'평가금액' 자리가 시세와 맞았을 때만 믿어요). 돌려줌: { cost, approx, loose, backed } 또는 null */
  function costFrom(ns, z) {
    var v = z.v.n, q = z.q.n, sure = z.q.hint === 'Q' && z.v.hint === 'V', rest = ns.filter(function (t) { return t !== z.v && t !== z.q && t.hint !== 'x' && t.hint !== 'P' && t.hint !== 'Q' && t.unit !== 'qty' && t.unit !== 'usd' && t.n > 0 && Math.abs(t.n - v) > 1e-9; });
    function fine(c) { return c > v * 0.05 && c < v * 20; }
    function of(k) { var f = rest.filter(function (t) { return t.hint === k; }); return f.length === 1 ? f[0] : null; }
    function side(t) { return t.sign === '-' ? -1 : 1; }
    var C = of('C'), A = of('A'), g = of('G'), r = of('R'), c;
    // 매입금액·매입단가·손익·수익률이 저마다 알려 주는 매입금액. 여럿이면 서로 맞아야 믿어요(하나가 틀리게 읽힌 것일 수 있어서)
    var says = [];
    if (C && !C.sign && !C.pct && fine(C.n)) says.push({ cost: C.n, backed: C.hard || sure });
    if (A && !A.sign && !A.pct && fine(A.n * q)) says.push({ cost: A.n * q, approx: true, loose: A.n < 1000, backed: A.hard || sure });
    // 손익이나 수익률 하나로 계산한 매입금액은 화면에 그대로 적힌 값이 아니라, 틀리게 읽혔어도 보고 알아채기 어려워요. 둘이 서로 맞을 때만 믿어요
    if (g && !g.pct && fine(v - side(g) * g.n)) says.push({ cost: v - side(g) * g.n, approx: true, backed: false });
    if (r && 100 + side(r) * r.n > 0 && fine(c = v / (1 + side(r) * r.n / 100))) says.push({ cost: c, approx: true, loose: true, backed: false });
    if (says.length) {
      if (says.some(function (x) { return Math.abs(x.cost / says[0].cost - 1) > 0.006; })) { says[0].backed = false; says[0].clash = true; }
      else if (says.length > 1) says[0].backed = true;
      return says[0];
    }
    // 칸 이름이 없는 숫자: 하나뿐일 때만 어림해 채우고 물어봐요
    rest = rest.filter(function (t) { return !t.hint; });
    var m = rest.filter(function (t) { return !t.pct && !t.sign && fine(t.n); }), s = rest.filter(function (t) { return !t.pct && t.sign; }), k = rest.filter(function (t) { return t.pct; });
    if (m.length === 1) return { cost: m[0].n, approx: true, backed: false };
    if (!m.length && s.length === 1 && fine(v - side(s[0]) * s[0].n)) return { cost: v - side(s[0]) * s[0].n, approx: true, backed: false };
    if (!m.length && !s.length && k.length === 1 && 100 + side(k[0]) * k[0].n > 0 && fine(c = v / (1 + side(k[0]) * k[0].n / 100))) return { cost: c, approx: true, loose: true, backed: false };
    return null;
  }

  // ---- 지금 시세로 한 번 더 검산 --------------------------------------------------------
  function quoteKey(it) { return (it.type === '코인' ? 'coin:' : it.market === 'US' ? 'us:' : 'stock:') + it.code; }
  /** 지금 시세가 있으면 검산하거나 수량을 구할 수 있는 종목들의 시세 이름('stock:005930' …) */
  function quoteNeeds(accounts) {
    var out = [];
    (accounts || []).forEach(function (acc) {
      if (acc.source !== 'any') return;
      acc.items.forEach(function (it) { var k = quoteKey(it); if (it.code && ((it.nums && !it.ok) || (it.needP && !it.ok) || (it.value > 0 && (it.need || it.flip || it.bare || !(it.qty > 0)))) && out.indexOf(k) < 0) out.push(k); });
    });
    return out;
  }
  /**
   * quotes: { 'stock:005930': { price: 원 } … }
   *  · 수량을 검산하지 못한 줄: 평가금액 ÷ 수량이 지금 시세의 ±3% 안이고, 숫자 하나가 틀리게 읽혔다면 나올 다른 수량은 그 안에 없으면 '읽음'으로
   *  · 한 주 값 없이 읽은 줄(bare): 지금 시세와 많이 다르거나, 숫자 하나만 다른 수량이 훨씬 잘 맞으면 물어보는 줄로 되돌려요
   *  · 수량이 화면에 없는 줄: 평가금액 ÷ 지금 시세가 딱 떨어지는 수량이 하나뿐이면 채워 두고 물어봐요
   */
  function useQuotes(accounts, quotes) {
    var n = 0;
    (accounts || []).forEach(function (acc) {
      if (acc.source !== 'any') return;
      acc.items.forEach(function (it) {
        var q = quotes && quotes[quoteKey(it)], p = q ? Number(q.price) : 0;
        if (!(p > 0) || !it.code || it.sure) return;
        if (it.nums && !it.ok) { if (matchPrice(it, p, true)) n++; return; }
        if (it.needP && !it.ok) { var alike = Math.abs(it.needP / p - 1) <= 0.1; if (it.soft !== alike) { it.soft = alike; n++; } return; }
        if (!(it.value > 0)) return;
        if (it.flip && !it.ok) {
          // 평가금액 ÷ 수량이 지금 시세와 맞는 쪽이 수량이에요. 두 쪽이 비슷해서 못 가리면 그대로 물어봐요(뒤바꿔도 매입금액과 평가금액은 같아요)
          var a = Math.abs(Math.log(it.value / it.qty / p)), b = Math.abs(Math.log(it.value / it.flip / p));
          if (Math.min(a, b) > 0.03 || Math.max(a, b) < 0.7) return;
          if (b < a) it.qty = it.flip;
          it.flip = 0; n++;
          if (it.weakCost) { it.soft = true; it.note = '수량은 지금 시세와 맞아요. 매입금액도 맞으면 넣어 주세요.'; return; }
          it.ok = true; it.soft = false; it.note = '';
          return;
        }
        if (it.ok) {
          if (!it.bare || !(it.qty > 0)) return;
          var ratio = it.value / it.qty / p;
          if (ratio < 0.7 || ratio > 1.43 || MT.Grid.suspect(it, it.value, it.qty, p, 0.03)) { it.ok = false; it.bare = false; it.soft = false; it.note = '평가금액을 수량으로 나눈 값이 지금 시세와 달라요. 수량을 확인해 주세요.'; n++; }
          return;
        }
        if (it.qty > 0) {
          if (it.soft && Math.abs(it.value / it.qty / p - 1) > 0.3) it.soft = false;
          // 코인과 소수 수량은 '숫자 하나가 틀리게 읽힌 다른 수량'이 늘 가까이에 있어요. 대신 ±1% 안까지 맞을 때만 받아요(그 안에서 틀려도 금액은 1% 안의 차이)
          var fine = it.type === '코인' || Math.abs(it.qty - Math.round(it.qty)) > 1e-9, off = Math.abs(it.value / it.qty / p - 1);
          if (!it.need || off > (fine ? 0.01 : 0.03) || MT.Grid.tickFit(it, it.value, it.qty) === false || (!fine && MT.Grid.lookalike(it, it.value, it.qty, p * 0.97, p * 1.03))) return;
          it.need = false; n++;
          if (it.weakCost) { it.soft = true; it.note = '수량은 지금 시세와 맞아요. 매입금액도 맞으면 넣어 주세요.'; return; }
          it.ok = true; it.soft = false; it.note = '';
        }
      });
      allOnes(acc);
      acc.notes = notesOf(acc);
    });
    return n;
  }

  var Cap = MT.Capture || (MT.Capture = {});
  /** 글에 적힌 증권사·거래소 이름 모두(여러 증권사를 모아 보여 주는 화면은 둘 이상이에요) */
  Cap.brokersOf = function (text) { return BROKERS.filter(function (b) { return b[1].test(str(text)); }).map(function (b) { return b[0]; }); };
  /** 글(계좌 이름·화면의 글)에 적힌 증권사·거래소 이름('' = 없음) */
  Cap.brokerOf = function (text) { for (var i = 0; i < BROKERS.length; i++) if (BROKERS[i][1].test(str(text))) return BROKERS[i][0]; return ''; };
  Cap.readAny = readAny; Cap.finishAny = finishAny; Cap.scanLine = scan; Cap.solveNums = solve; Cap.quoteNeeds = quoteNeeds; Cap.useQuotes = useQuotes;
})(MT);

;
/*
 * 실시간 가계부 — 은행 잔액 화면 읽기
 * 은행·페이·증권 앱의 '전체 계좌' 화면이나 계좌 하나의 상세 화면을 캡처해 읽은 글에서 통장 이름·계좌번호·잔액을 꺼내요
 * (입출금·예적금·대출·페이 머니·CMA·펀드·외화 통장).
 * 은행마다 놓인 순서(이름 → 번호 → 금액, 금액 → 이름 …)가 달라서, 글을 이름·번호·금액·제목 조각으로 나눈 뒤
 * 화면 전체에 가장 잘 맞는 순서를 골라 짝지어요. 금액 앞의 말(잔액·출금가능·한도·이자 …)로 잔액이 아닌 금액은 빼요.
 * 화면에 합계가 적혀 있으면 읽은 잔액을 더해 맞춰 봐요. 딱 맞으면 '확인됨(sure)'이에요.
 * 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  var PART = (MT.Importer && MT.Importer.PART_LINE) || '--- 다음 캡처 ---';

  function str(v) { return v == null ? '' : String(v); }
  function digits(s) { return str(s).replace(/\D/g, ''); }
  function toNum(s) { var n = Number(str(s).replace(/[^\d]/g, '')); return isFinite(n) ? n : 0; }
  function flat(s) { return str(s).replace(/\s+/g, ''); }
  function linesOf(text) {
    return str(text).replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n').replace(/[\u200B\u00A0]/g, ' ').replace(/[−–—﹣－]/g, '-').replace(/[，]/g, ',').replace(/[：]/g, ':')
      .replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 65248); })
      .replace(/[＊∗✱⁎﹡]/g, '*').replace(/([\d*-])([●•]{2,})/g, function (m, a, b) { return a + new Array(b.length + 1).join('*'); }) // 가린 번호의 별표
      .replace(/(\d)\s?[,.]\s?[,.]\s?(?=\d{3}(?!\d))/g, '$1,')
      .split('\n').map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(function (l) { return l && !/^_{3,}$/.test(l); });
  }

  // ---- 어느 은행인지 -----------------------------------------------------------------
  // 통장·적금 이름만 봐도 어느 은행인지 아는 것들. 위에서부터 봐요('우리아이통장'은 우리은행이 아니에요)
  var BRANDS = [
    ['카카오뱅크', /카카오\s*뱅크|카뱅|세이프\s*박스|26\s*주\s*적금|^[가-힣]{2,4}의\s*통장$|우리\s*아이\s*(?:통장|적금|서비스)|한\s*달\s*적금|기록\s*통장/i],
    ['토스뱅크', /토스\s*뱅크|나눠\s*모으기|키워\s*봐요|먼저\s*이자\s*받는|굴비\s*적금|이자\s*받는\s*저금통/i],
    ['케이뱅크', /케이\s*뱅크|K\s*뱅크|코드\s*K|듀얼\s*K|플러스\s*박스|챌린지\s*박스|^생활\s*통장$|궁금한\s*적금|^MY\s*입출금\s*통장$/i],
    ['SBI저축은행', /SBI|사이다/i], ['OK저축은행', /OK\s*저축/i], ['웰컴저축은행', /웰컴|웰뱅/], ['저축은행', /저축\s*은행/],
    ['KB국민', /KB(?!\s*(?:증권|손해|손보|캐피탈|라이프|국민카드|카드|Pay))|국민\s*은행|국민\s*(?:수퍼|슈퍼)|직장인\s*우대\s*종합/i],
    ['신한', /신한(?!\s*(?:카드|투자|금융투자|라이프|증권))|쏠\s*편한|알\.?\s*쏠/],
    ['우리', /우리\s*은행|우리\s*(?:SUPER|슈퍼|WON|꿈|첫\s*급여|닷컴|사랑|주거래|급여|스무살|주택\s*청약|정기|전세|스마트|e\b|청년|장병|재형|보통|저축\s*예금|신용\s*대출|비상금\s*대출|퇴직|ISA|IRP)|(?:^|\s)WON\s*(?:통장|적금|예금|플러스|모아|파킹)|^\s*우리\s*$|^우리\s+\d/i],
    ['하나', /하나\s*은행|하나\s*원큐|영\s*하나|하나\s*(?:의|플러스|머니|주거래|급여|멤버스|행복|저축|통장|빅팟|정기|적금|자유|청년|장병|재형|보통|신용\s*대출|비상금\s*대출|퇴직|ISA|IRP)|^\s*하나\s*$|^하나\s+\d/],
    ['NH농협', /농협|NH(?!\s*(?:투자|나무))|올원|채움/i],
    ['IBK기업', /IBK(?!\s*(?:투자|연금|카드))|기업\s*은행|i-?\s?ONE(?![a-z])|평생\s*한\s*가족|석\s*7\s*조|중기\s*근로자|중금채|중소기업\s*금융\s*채권/i],
    ['SC제일', /SC\s*제일|제일\s*(?:은행|EZ)|SC\s*은행|퍼스트\s*(?:정기|가계|론|기업)|그린\s*세이브|내\s*지갑\s*통장|마이\s*100/i], ['씨티', /씨티/], ['새마을금고', /새마을|MG(?:\s|금고|더|체크)|상상\s*모바일/], ['신협', /신협/], ['우체국', /우체국|우정사업|다드림|듬뿍\s*우대|챔피언|가치\s*모아|Postbank/i], ['수협', /수협|Sh\s*(?:은행|수협)/],
    ['iM뱅크', /iM\s*뱅크|대구\s*은행|DGB|^iM\s*[가-힣]/], ['부산은행', /부산\s*은행|BNK\s*부산/], ['경남은행', /경남\s*은행|BNK\s*경남/], ['광주은행', /광주\s*은행/], ['전북은행', /전북\s*은행/],
    ['제주은행', /제주\s*은행/], ['산업은행', /산업\s*은행|KDB(?!\s*(?:생명|대우))/i], ['산림조합', /산림\s*조합/],
    ['토스', /토스\s*(?:페이)?\s*머니/], ['카카오페이', /카카오\s*페이(?!\s*증권)/], ['네이버페이', /네이버\s*페이|N\s*pay|페이\s*머니/i], ['페이코', /페이코|PAYCO/i], ['삼성페이', /삼성\s*(?:페이|월렛)/]
  ];
  var SEC = /(키움|미래에셋|삼성|NH\s*투자|한국투자|KB|신한\s*투자|토스|대신|하나|메리츠|유안타|한화\s*투자|교보|DB\s*금융투자|현대차|IBK\s*투자|유진\s*투자|LS|SK|iM|우리\s*투자|카카오페이|신영|다올\s*투자|BNK\s*투자)\s*증권/;
  // 은행 이름만 적힌 조각: '신한은행', 'KB국민은행', '토스뱅크'
  var INST_ONLY = /^(?:KEB\s*하나|(?:KB\s*)?국민|신한|우리|하나|NH\s*농협|농협|IBK\s*기업|IBK|기업|SC\s*제일|SC|씨티|한국\s*씨티|산업|KDB\s*산업|부산|BNK\s*부산|경남|BNK\s*경남|광주|전북|제주|대구|수협|Sh\s*수협)\s*(?:은행|중앙회)?$|^(?:카카오|토스|케이|K|iM)\s*뱅크$|^(?:MG\s*)?새마을\s*금고$|^신협$|^우체국(?:\s*예금)?$|^(?:SBI|OK|웰컴)\s*저축\s*은행$|^[가-힣A-Z]{2,8}\s*증권$|^(?:카카오페이|네이버페이|페이코|토스)$/i;
  // 앞에 은행 이름이 붙은 상품 이름: 'IBK기업은행 i-ONE 개인통장'
  var BANK_HEAD = /^((?:KB\s*)?(?:국민|KEB\s*하나|신한|우리|하나|NH\s*농협|농협|IBK\s*기업|기업|SC\s*제일|한국\s*씨티|씨티|산업|부산|경남|광주|전북|제주|대구|수협)\s*은행|(?:MG\s*)?새마을\s*금고|신협)\s+(.+)$/i;
  // 계좌번호 모양이 그 은행뿐인 것만(다른 은행과 겹치는 모양은 쓰지 않아요)
  var NUMS = [
    ['우리', /^100[2-9]-\d{3}-\d{6}$/], ['신한', /^110-\d{3}-\d{6}$/], ['카카오뱅크', /^(?:3333|3355|3388|3650|7979|7942)-\d{2}-\d{7}$/], ['토스뱅크', /^1[09]\d{2}-\d{4}-\d{4}$/],
    ['NH농협', /^3(?:0[12]|1[25]|5[1-6])-\d{4}-\d{4}-\d{2}$/], ['하나', /^\d{3}-\d{6}-\d{5}$/], ['IBK기업', /^\d{3}-\d{6}-\d{2}-\d{3}$/], ['KB국민', /^\d{6}-(?:01|03|04|21|24|25|81)-\d{6}$/]
  ];
  function instIn(text) {
    var m = SEC.exec(str(text)), i;
    if (m) return m[0].replace(/\s+/g, '');
    for (i = 0; i < BRANDS.length; i++) if (BRANDS[i][1].test(str(text))) return BRANDS[i][0];
    return '';
  }
  function instByNumber(no) {
    for (var i = 0; i < NUMS.length; i++) if (NUMS[i][1].test(no)) return NUMS[i][0];
    return '';
  }
  /** 은행 이름만 적힌 글('대구', '기업')에서 */
  function instOf(t) { return instIn(t) || instIn(str(t) + '은행'); }
  /** 화면에 적을 이름: '우리' → '우리은행' */
  function instLabel(name) { return !name || /은행|뱅크|금고|신협|우체국|수협|증권|페이|조합|카드|토스/.test(name) ? str(name) : name + '은행'; }

  // ---- 금액 앞의 말 ------------------------------------------------------------------
  // 잔액이 아닌 금액(한도·이자·월 납입·만기 예상 …)을 먼저 가르고, 남은 것에서 잔액을 봐요
  var L_AVAIL = /(?:출금|이체|인출|사용|결제|송금|지급)\s*가능\s*(?:금액|잔액|액)?$|가용\s*(?:금액|액)$/;
  var L_COST = /(?:투자|매입|매수|납입|불입|가입)\s*원금$|(?:총\s*)?(?:매입|매수|투자|순투자)\s*(?:금액|액)$|^원금$/;
  var L_VALUE = /평가\s*(?:금액|액|잔액)$|환매\s*(?:예상)?\s*금액$/;
  var L_OTHER = /한도(?:\s*(?:금액|액))?$|약정\s*(?:금액|액)?$|(?:최초\s*)?대출\s*(?:금액|금|실행\s*금액?|신청\s*금액?|원금)$|이자(?:\s*(?:금액|액|합계))?$|이번\s*(?:달|주|회)?[^\d]{0,14}$|지난\s*(?:달|주)[^\d]{0,14}$|(?:^|\s)[매월]\s*(?:월|달|주|일)?\s*(?:납입|저축|이체|자동|상환|불입|적립)?[^\d]{0,8}$|월\s*(?:납입|저축|이체|자동|상환|불입|적립)[^\d]{0,8}$|만기[^\d]{0,14}$|예[상정]\s*[^\d]{0,10}$|다음\s*[^\d]{0,14}$|(?:평가)?\s*손익$|수익(?:금|률|액)?$|수수료$|금리$|이율$|우대[^\d]{0,8}$|목표[^\d]{0,8}$|최[고대소저][^\d]{0,8}$|혜택[^\d]{0,8}$|캐시백$|적립\s*(?:예정|포인트)[^\d]{0,6}$|카드\s*값$|청구\s*(?:금액|액)$|결제\s*(?:금액|액|예정)[^\d]{0,6}$|이용\s*(?:금액|액)$|세[전후][^\d]{0,8}$|지출[^\d]{0,6}$|수입[^\d]{0,6}$|(?:입금|출금|납입|상환)\s*(?:금액|액)?\s*(?:예정|예상)[^\d]{0,6}$|상환\s*(?:금액|액|원금)$|회차[^\d]{0,6}$|\d\s*회$|부족[^\d]{0,6}$/;
  var L_BAL = /(?:현재|계좌|통장|예금|적금|원화|거래\s*후|대출|원금|이체\s*후)?\s*잔\s*[액고](?:\s*(?:은|는|이))?$|보유\s*(?:금액|잔액|액)$|(?:현재\s*|누적\s*|총\s*)?(?:납입|저축|적립|불입|모은|쌓인|예치)\s*(?:금액|잔액|총액|누계액?|액|금|돈)$|(?:남은|잔여)\s*(?:대출\s*)?(?:대출금|금액|원금|금)$|갚을\s*(?:금액|돈)$|^(?:고객\s*)?(?:예수금|예탁금)$|(?:사용|대출)\s*중(?:인\s*금액)?$/;
  // 합계를 말하는 줄: '총 1,534,567원', '총 잔액', '내 자산'
  var L_SUM = /^(?:총|합계|합|전체|모두|총\s*(?:잔액|금액|액|합계|계좌\s*잔액?|자산|예금|보유|평가\s*금액|대출(?:\s*잔액)?|부채|\d+\s*(?:개|건|계좌)?)|(?:전체|내|나의|우리|모든)?\s*(?:계좌|통장)?\s*(?:총\s*)?(?:합계|총액|총\s*잔액|총\s*금액)|(?:내|나의|순|총|금융|전체)\s*(?:총\s*)?(?:순)?\s*자산(?:\s*(?:합계|총액))?|(?:은행|계좌|통장)\s*(?:전체\s*)?합계|(?:전체|모든|총)\s*(?:은행|계좌|통장)\s*(?:잔액|금액))\s*:?$/;
  // 묶음 제목: '입출금 2', '예/적금(1)', '대출 1건'
  var SECTIONS = [
    ['입출금', '(?:수시|자유|일반)?\\s*입출금(?:\\s*(?:예금|통장|계좌|자유))?|수시\\s*입출|현금(?:성)?|요구불'],
    ['예적금', '(?:정기\\s*)?예\\s*[\\/·,&]?\\s*적금|예금\\s*[\\/·,&]\\s*적금|적금|저축(?:성)?|정기\\s*예금|정기\\s*예적금|거치식|적립식|청약|주택\\s*청약|청약\\s*저축|모으기'],
    ['예금', '예금|예금\\s*[\\/·,&]\\s*신탁|수신'],
    ['대출', '대출|부채|빚|대출\\s*[\\/·,&]\\s*마이너스|마이너스\\s*통장'],
    ['펀드', '펀드|투자\\s*상품|신탁\\s*[\\/·,&]\\s*펀드|펀드\\s*[\\/·,&]\\s*신탁'],
    ['투자', '신탁|연금|퇴직\\s*연금|연금\\s*[\\/·,&]\\s*(?:IRP|ISA)|ISA|IRP|CMA|투자|증권'],
    ['외화', '외화|외환|외화\\s*예금'],
    ['페이', '페이|머니|포인트|(?:페이\\s*)?머니\\s*[\\/·,&]\\s*포인트|포인트\\s*[\\/·,&]\\s*머니|간편\\s*결제|선불'],
    ['카드', '카드'], ['보험', '보험'], ['', '은행|계좌|통장|기타|내\\s*계좌|전체\\s*계좌|보유\\s*계좌']
  ].map(function (s) { return [s[0], new RegExp('^(?:내\\s*|나의\\s*)?(?:' + s[1] + ')(?:\\s*(?:계좌|자산|상품|현황))?\\s*(?:총\\s*)?([\\(\\[]?\\s*\\d{1,2}\\s*(?:개|건|좌|계좌)?\\s*[\\)\\]]?)?\\s*(?:총|합계)?\\s*:?$', 'i')]; });
  function sectionOf(t) { return section1(t) || (/[가-힣]\s+[가-힣]/.test(t) ? section1(t.replace(/([가-힣])\s+(?=[가-힣])/g, '$1')) : null); }
  function section1(t) { for (var i = 0; i < SECTIONS.length; i++) { var m = SECTIONS[i][1].exec(t); if (m) return { name: SECTIONS[i][0], cnt: !!m[1], n: +digits(m[1]) || 0 }; } return null; }

  // 단추·메뉴·안내 글(계좌 이름이 아니에요)
  var UI = new RegExp('^(?:' + [
    '(?:바로\\s*|간편\\s*)?(?:이체|송금|보내기|채우기|충전|입금|출금|납입|상환|환전|결제|인출)(?:하기|내역)?', '(?:거래|입출금|이체|납입|사용|이용|상환|대출)\\s*내역(?:\\s*(?:조회|보기))?', '조회(?:하기)?', '내역(?:\\s*(?:보기|조회))?',
    '상세(?:\\s*(?:보기|조회|내역|정보))?', '(?:계좌|통장|잔액|자산)?\\s*(?:관리|편집|설정|정렬|숨기기|숨김|보기|복사|추가|연결|개설|만들기|상세|정보|번호|조회)(?:하기)?', '전체(?:\\s*(?:보기|메뉴|계좌(?:\\s*조회)?|통장))?(?:\\s*조회)?', '더\\s*보기',
    '순서\\s*(?:변경|편집)', '가져오기', '열기', '접기', '펼치기', '꺼내기', '넣기', '모으기', '(?:지금\\s*)?이자\\s*받기', '해지(?:하기)?', '홈', '(?:금융\\s*)?상품(?:\\s*(?:가입|추천|찾기|몰))?', '금융', '혜택(?:\\s*모아보기)?', '이벤트', '알림', '자산', '메뉴',
    '검색', '설정', '마이(?:\\s*페이지)?', 'MY', '내\\s*정보', '주거래', '대표(?:\\s*계좌)?', '즐겨\\s*찾기', '최근(?:\\s*거래)?', '한도\\s*(?:제한)?\\s*계좌', '체크\\s*카드', '자동\\s*이체(?:\\s*(?:등록|내역|관리))?', 'QR(?:\\s*\\S+)?', 'ATM(?:\\s*\\S+)?',
    '스마트\\s*출금', '(?:다른|타)\\s*(?:은행|금융|기관|금융기관)(?:\\s*(?:계좌|보기))?', '오픈\\s*뱅킹', '원화', 'KRW', '원', '건', '개', '닫기', '확인', '취소', 'NEW', 'N', 'TOP', '맨\\s*위로', '소비', '지출', '생활', '커뮤니티', '챗봇', '고객\\s*센터', '인증', '로그아웃', '가입(?:하기)?',
    '신규(?:일)?', '활성', '정상', '사용\\s*중', '연결\\s*됨', '계좌\\s*[\\/·,&]?\\s*카드', '카드', '결제\\s*[·\\/]\\s*송금', '받기', '신청(?:하기)?', '비교하기', '시작하기', '알아보기', '바로\\s*가기', '증명서', '명세서', '서비스', '뒤로', '이전', '다음', '안녕하세요', '반가워요',
    'LTE', '5G', '4G', 'Wi-?Fi', 'KT', 'SKT', 'LG\\s*U\\+?', 'AM', 'PM', '오전', '오후', '월', '연', '총', '중', '세전', '세후', '만기', '기준', '까지', '부터',
    '관심\\s*종목', '현재가', '주문', '차트', '종목', '랭킹', '뉴스', '시세', '호가', '체결', '미체결'
  ].join('|') + ')$', 'i');
  // 권하는 글·문장: '연 3.5% 이자 받기', '통장 쪼개기 해보세요', '적금 만들기'
  var PROMO = /(?:요|죠|까|세요|습니다|니다|네요|해봐|하자|보기|하기|만들기|받기|개설|가입|추천|신청|알아보기|시작|안내|이벤트|쿠폰|혜택|출시|오픈)\s*[!?.~]*$|[!?]|최대|최고|매일\s*이자|당첨|응모|무료|기회|지금\s*바로/;
  var PW = '(?:통장|예금|적금|저축|세이프\\s*박스|플러스\\s*박스|챌린지\\s*박스|박스|저금통|청약|CMA(?:-?[A-Z]+)?|대출|[가-힣]론|머니|포인트|계좌|신탁|펀드|ISA|IRP|연금|파킹|모으기|부금|공제|예탁금|발행\\s*어음|MMDA|MMF|MMW|ELS|ELB|DLS|DLB|채권|국채|금고|지갑|챌린지|주식|카드|보험|랩|금현물|골드\\s*뱅킹)';
  // 상품 이름을 이루는 말이 끝이나 띄어쓴 곳·괄호 앞에 오면 상품 이름이에요('급여이체 실적'은 아님)
  var PRODUCT = new RegExp(PW + '(?=$|[\\s(\\[\\-·_/\\d]|[A-Z*]|이용|플러스|우대|형)', 'i');
  var ENDS_PRODUCT = new RegExp('(?:통장|예금|적금|저축|박스|저금통|청약|대출|펀드|신탁|CMA|계좌|모으기|IRP|ISA|연금)(?:\\s*[(\\[][^)\\]]*[)\\]]?)?\\s*\\d{0,2}$', 'i');
  // 사람들이 통장에 붙이는 별명
  var NICK = /급여|생활비|비상금|월급|용돈|모임|잔돈|여행|곗돈|경조사|저축|전세|월세|관리비|공과금|학원비|결혼|육아|노후|목돈|세금|보험료|병원비|식비|주식|투자/;
  // 계좌 줄에 붙어 있는 단추
  var MAYBE_BTN = /^(?:카드|대출|투자|펀드|보험|외화|연금|머니|포인트|통장|계좌|증권|예금|신탁)$/;
  var ACT = /^(?:이체|송금|보내기|채우기|충전|결제)(?:하기)?$/, BTN = /^(?:이체|송금|보내기|채우기|충전|입금|출금|결제|조회|거래\s*내역|내역|상세|더\s*보기|관리|ATM.*|스마트\s*출금|환전|납입|상환|꺼내기|넣기|이자\s*받기|가져오기)(?:하기)?$/;
  // 상세 화면에만 나오는 말
  var DETAIL = /가입일|신규일|개설일|만기일|만기\s*예정일|금리|이율|이자율|납입\s*(?:회차|횟수|방법)|월\s*납입|계약\s*기간|가입\s*기간|상환\s*방[법식]|대출\s*기간|자동\s*이체일|예금주|관리점|상품명|과세\s*구분/;

  var DETAILS = new RegExp(DETAIL.source + '|계약\\s*금액|세금\\s*우대|최종\\s*거래일|해지\\s*방법|재예치|질권|연체');

  // ---- 한 줄을 조각으로 ----------------------------------------------------------------
  var CUR = { '$': 'USD', 'US$': 'USD', '€': 'EUR', '£': 'GBP', '¥': 'JPY', '￥': 'JPY', 'HK$': 'HKD', '달러': 'USD', '미국달러': 'USD', '유로': 'EUR', '엔': 'JPY', '위안': 'CNY', '파운드': 'GBP' };
  var G = '\\d{1,3}(?:[,.]\\s?\\d{3})+';
  var PIECES = [
    // 외화: '$1,234.56', 'USD 1,234.56', '1,234.56 USD', '12,345엔'
    ['F', /(US\$|HK\$|\$|€|£|USD|EUR|JPY|CNY|GBP|HKD|AUD|CAD|CHF|SGD|VND|THB|TWD)\s*(-?[\d,]+(?:\.\d{1,2})?)(?![\d,])|(-?[\d,]+(?:\.\d{1,2})?)\s*(USD|EUR|JPY|CNY|GBP|HKD|AUD|CAD|CHF|SGD|VND|THB|TWD|미국\s*달러|달러|유로|엔|위안|파운드)(?![가-힣A-Za-z])/],
    // 날짜·기간·D-120
    ['D', /20\d{2}\s*[.\-\/년]\s*\d{1,2}\s*[.\-\/월]\s*\d{1,2}\s*일?|(?:^|\s)\d{2}\.\d{1,2}\.\d{1,2}(?!\d)|D\s*[-+]\s*\d{1,4}(?!\d)|\d{1,2}:\d{2}(?::\d{2})?|\d{1,2}\s*월\s*\d{1,2}\s*일/],
    // 계좌번호: 1002-123-456789 · 110-***-456789 · 1002 123 456789 · (6789) · ****6789
    ['N', /\d{2,6}-[\d*]{2,8}-[\d*]{1,8}(?:-[\d*]{1,4})?(?!\d)|\d{2,6}\*{2,10}\d{1,6}(?!\d)/],
    ['P', /[+-]?\d+(?:\.\d+)?\s*%/],
    // '1억 2,345만 6,789원' · '1,234만원'
    ['K', /(-?)\s*[₩￦]?\s*(?:(\d[\d,]*)\s*억)?\s*(?:(\d[\d,]*)\s*만)\s*(?:(\d[\d,]*)\s*)?[원윈]?|(-?)\s*[₩￦]?\s*(\d[\d,]*)\s*억\s*(?:(\d[\d,]*)\s*)?[원윈]/],
    ['M', new RegExp('([-+])?\\s*([₩￦]|(?:\\\\|W)(?=\\s?\\d{1,3},\\d{3}))?\\s*([-+])?\\s*(' + G + '|\\d{4,9},\\d{3}(?:,\\d{3})*(?!\\d)|\\d+)\\s*([원윈왼웬])?')]
  ];
  function each(re, s, fn) {
    var g = new RegExp(re.source, 'g' + (re.ignoreCase ? 'i' : '')), m;
    while ((m = g.exec(s)) !== null) { if (!m[0].length) { g.lastIndex++; continue; } fn(m); }
  }
  /** 한 줄 → 조각들 [{ k: 'T' 글 | 'N' 번호 | 'M' 금액 | 'F' 외화 | 'D' 날짜 | 'P' 비율, … }] (나온 차례대로). tiny: 천 원이 안 되는 숫자도 금액일 수 있다고 보기 */
  function scan(line, tiny) {
    var s = line, out = [], hid = [];
    function cut(at, len) { hid.push([at, len]); s = s.slice(0, at) + new Array(len + 1).join('\u0001') + s.slice(at + len); }
    PIECES.forEach(function (p) {
      var found = [];
      each(p[1], s, function (m) { found.push(m); });
      found.forEach(function (m) {
        var o = { k: p[0], i: m.index, len: m[0].length }, b = s.charAt(m.index - 1), a = s.charAt(m.index + m[0].length);
        if (p[0] === 'D' && (/[\d*-]/.test(b) && /^\d/.test(m[0]) || /[\d*]|-\d/.test(s.substr(m.index + m[0].length, 2)) && /\d$/.test(m[0]) && !/^\s/.test(a))) return;
        if (p[0] === 'F') {
          o.cur = CUR[flat(m[1] || m[4])] || flat(m[1] || m[4]); o.v = Number((m[2] || m[3]).replace(/,/g, ''));
          if (!/\d/.test(m[2] || m[3]) || !isFinite(o.v)) return;
          o.neg = o.v < 0; o.v = Math.abs(o.v);
        } else if (p[0] === 'N') {
          o.no = m[0];
          if (/^20\d{2}-\d{1,2}-\d{1,2}$/.test(m[0]) || /^0\d{1,2}-\d{3,4}-\d{4}$/.test(m[0])) return; // 날짜·전화번호
          if (/[\d-]/.test(b)) return;
        } else if (p[0] === 'K') {
          if (/[\d,.]/.test(b)) return;
          var eok = m[2] || m[6], man = m[3], rest = m[4] || m[7];
          if (!/[원윈억]/.test(m[0]) && !/^\s*$/.test(a)) return; // '3만 보 걷기'
          o.k = 'M'; o.v = toNum(eok) * 1e8 + toNum(man) * 1e4 + toNum(rest); o.neg = !!(m[1] || m[5]); o.rough = !rest; o.won = true; o.sign = o.neg ? '-' : '';
        } else if (p[0] === 'M') {
          var n = m[4], grouped = /[,.]/.test(n), sg = m[1] || m[3] || '';
          if (sg && /[\d*]/.test(b)) return; // 번호의 한 토막
          if (/[A-Za-z가-힣\d]/.test(b) && !m[1] && !m[2] && !/\s/.test(m[0].charAt(0)) && !/[원윈]/.test(m[5] || '')) return; // 'KODEX200', '제3차'
          if (m[5] && /[가-힣]/.test(a) && /^(?:권|샵|숍|룸|정|룡)/.test(s.slice(m.index + m[0].length))) return; // '1000원샵'
          o.v = toNum(n); o.won = !!m[5] || !!m[2]; o.grouped = grouped; o.sign = sg; o.neg = sg === '-'; o.bare = !o.won && !grouped;
          if (!m[5] && /^\s?(?:P(?![A-Za-z])|포인트|점(?![가-힣]))/.test(s.slice(m.index + m[0].length))) o.point = true;
          if (grouped && !m[5] && /\d/.test(a)) { o.odd = true; m[0] += a; o.len++; }
          else if (grouped && !m[5] && /^\s?[,.]\s?[^\s가-힣A-Za-z\u0001]/.test(s.slice(m.index + m[0].length))) o.odd = true; // '2,223,//324': 뒤가 깨진 숫자
          if (/^\d{4}/.test(n) && grouped) o.odd = 'comma'; // '2106,612원': 쉼표 하나가 안 읽힌 숫자
          if (sg === '-' && /^-\s/.test(m[0].trim())) { o.neg = false; o.sign = ''; o.dash = true; } // 떨어져 있는 줄은 빼기가 아닐 수 있어요
          if (o.bare) {
            var d = digits(n), alone = flat(s.replace(/\u0001/g, '')) === flat(m[0]);
            // 붙임표 없이 적힌 계좌번호
            if (d.length >= 10 && d.length <= 14 && !sg) { o.k = 'N'; o.no = d; }
            else if (!(sg && d.length >= 4) && !(d.length >= 5 && alone) && !/(?:잔액|잔고|금액)\s*:?\s*$/.test(s.slice(0, m.index))) {
              // '499', '생활통장 832'처럼 천 원이 안 되고 '원'도 안 붙은 숫자: 잔액일 수도, 개수나 이름의 한 부분일 수도 있어요
              if (!tiny || sg || d.length > 3 || !(alone || (ENDS_PRODUCT.test(s.slice(0, m.index).trim()) && !s.slice(m.index + m[0].length).trim() && !sectionOf(line)))) return;
              o.tiny = true;
            }
          }
        }
        cut(m.index, m[0].length);
        out.push(o);
      });
    });
    // 번호 끝자리: (6789) · ****6789 · '신한 6789'
    each(/[(\[]\s*\*{0,6}\s*(\d{4})\s*[)\]]|\*{2,}\s*-?\s*(\d{3,4})(?!\d)/, s, function (m) { out.push({ k: 'N', no: m[1] || m[2], tail: true, i: m.index, len: m[0].length }); });
    out.filter(function (o) { return o.tail; }).forEach(function (o) { cut(o.i, o.len); });
    var at = 0;
    s.split(/(\u0001+|\s*[|·•ㆍ∣›»>]\s*(?=\s|$|[가-힣A-Z\u0001])|\s{2,})/).forEach(function (t, n) {
      if (n % 2 === 0) {
        var x = t.replace(/^[\s,:;.\-_~*…★☆♥♡◆●○■□▶▼▲◀<>=+/\\|'"`^@©®°¢§¤←→↑↓‹〈⟨]+|[\s,:;\-_~…★☆♥♡◆●○■□▶▼▲◀<>=+/\\|'"`^@©®°¢§¤←→↑↓›〉⟩]+$/g, '').trim();
        if (/[가-힣A-Za-z]/.test(x) || /^\d+\s*(?:회|주|일|차)/.test(x)) out.push({ k: 'T', t: x, i: at });
      }
      at += t.length;
    });
    return out.sort(function (a, b) { return a.i - b.i; });
  }

  /** 금액 앞의 말이 무엇인지: '' | bal | sum | value | cost | avail | other */
  function roleOf(label) {
    var t = str(label).replace(/\s*:$/, '').trim();
    if (!t) return '';
    if (L_SUM.test(t)) return 'sum';
    if (L_AVAIL.test(t)) return 'avail';
    if (L_VALUE.test(t)) return 'value';
    if (/^\s*월\s*$|^(?:이번|지난|다음|매[월달주일]|월|올해|오늘)\s/.test(t)) return 'other';
    if (/대출\s*(?:원금\s*)?잔|(?:남은|잔여)\s*(?:대출)?/.test(t) && L_BAL.test(t)) return 'bal';
    if (ENDS_PRODUCT.test(t)) return ''; // '직장인우대종합통장'의 '우대…'는 이름의 한 부분
    if (L_COST.test(t)) return 'cost';
    if (L_OTHER.test(t)) return 'other';
    if (L_BAL.test(t)) return 'bal';
    return '';
  }
  // 날짜만 적힌 줄(거래 내역의 날짜 제목): '12.20 일', '2026.12.20 14:33', '12월 20일 (일)'
  var DAY_LINE = /^(?:20\d{2}\s*[.\-\/년]\s*)?\d{1,2}\s*[.\-\/월]\s*\d{1,2}\s*[.일]?(?:\s*[(\[]?\s*[월화수목금토일](?:요일)?\s*[)\]]?)?(?:\s*\d{1,2}:\d{2}(?::\d{2})?)?$/;
  // 이름 뒤에 붙어 나온 말('KB내맘대로적금 잔액')을 떼어 내요
  var ONLY_KIND = /^(?:현재|계좌|통장|예금|적금|예적금|대출|총|전체|원화|외화|거래\s*후|이체\s*후|보유|총\s*대출|입출금|펀드|투자|합계|내\s*(?:계좌|통장|자산|예금))$/;
  var TAIL_LABEL = /^(.+?)\s+((?:현재\s*|대출\s*|총\s*)?잔액|통장잔액|계좌잔액|잔고|평가\s*금액|출금\s*가능\s*(?:금액|잔액|액)|이체\s*가능\s*(?:금액|잔액|액)|납입\s*(?:금액|원금)|대출\s*잔액|투자\s*원금|한도(?:\s*금액)?|대출\s*금액|원금)$/;

  // ---- 이름 고르기 -------------------------------------------------------------------
  // '통장 쪼개기', '적금 가입', '예금자보호'처럼 상품 이름이 아닌 글
  var NOT_NAME = /^(?:연결(?:한|된)?|등록(?:한|된)?|숨긴|숨김|모든|나의|내|보유|전체|다른|다른\s*(?:은행|금융(?:기관)?)|타행|타\s*(?:은행|기관|금융)|오픈\s*뱅킹|최근)\s*(?:계좌|통장|자산|금융)|^(?:통장|계좌|적금|예금|예적금|대출|펀드|청약|연금|카드|보험|투자)\s*(?:쪼개기|사본|가입|해지|추천|개설|만들기|신청|비교|상담|조회|관리|이동|찾기|계산기?|정보|안내|상품|금리|이자|한도|내역|보기|전환|갈아타기|목록|현황|서비스|개설일|번호|별명|설정|편집|순서|비밀번호|상세)|예금자\s*보호|예금\s*보험|보호\s*(?:금융)?\s*(?:상품|한도)|비밀번호|유의\s*사항|상품\s*설명서|약관/;
  function isNoise(t) {
    var f = t.replace(/\s+/g, ' ').trim();
    if (UI.test(f) || NOT_NAME.test(f)) return true;
    // 단추 여러 개가 한 줄에: '이체 조회', '이체 카드 관리'
    var ws = f.split(/\s+/), ui = ws.filter(function (w) { return UI.test(w); }).length;
    if (ws.length > 1 && (ui === ws.length || (ui >= 2 && ui === ws.length - 1 && ACT.test(ws[0])) || (ui >= 4 && ui >= ws.length / 2))) return true; // 넷 넘게 늘어서면 아래쪽 메뉴 줄
    if (/^[^가-힣A-Za-z0-9]*[A-Za-z]{1,2}[^가-힣A-Za-z0-9]*$|^[ㄱ-ㅎㅏ-ㅣ가-힣]$|^\d+\s*(?:회|주|일|차|개월)(?:차|째)?$|^(?:제\s*)?\d+\s*회차?/.test(f)) return true;
    if (/님(?:의?\s*(?:자산|계좌|금융))?$|^[가-힣]{2,4}\s*님/.test(f)) return true;
    return false;
  }
  /** 계좌 이름 같은 정도: 3 상품 이름, 2 은행 이름이나 별명, 1 모르는 글, 0 이하 아님 */
  function nameScore(t) {
    if (isNoise(t) || roleOf(t)) return -1;
    if (PROMO.test(t) && !ENDS_PRODUCT.test(t)) return -1;
    if (INST_ONLY.test(t)) return 2;
    if (PRODUCT.test(t)) return t.length > 34 && !/신탁|펀드/.test(t) ? 0 : 3;
    if (t.length <= 14 && (NICK.test(t) || instIn(t))) return 2;
    return /[가-힣A-Za-z]{2}/.test(t) && t.length <= 24 ? 1 : 0;
  }

  // ---- 종류 정하기 -------------------------------------------------------------------
  function kindOf(name, sec, o) {
    var t = flat(name);
    if (/카드(?!론)/.test(t) && !/통장|예금|적금|계좌|대출/.test(t)) return 'card';
    if (/보험(?!료)/.test(t) && !/통장|대출/.test(t)) return 'insure';
    if (/대출|카드론|론$|모기지|보금자리론|디딤돌|버팀목|학자금|신용한도/.test(t)) return '대출';
    if (/포인트|마일리지|캐시백|스탬프/.test(t) && !/통장|예금/.test(t)) return 'point';
    if (/연금저축|퇴직연금|개인연금|IRP|ISA/i.test(t)) return '투자';
    if (/펀드|투자신탁|자투자|집합투자|ELS|ELB|DLS|DLB|국채|회사채|채권(?!통장)/i.test(t)) return '펀드';
    if (/CMA|발행어음|MMF|MMW|RP(?![A-Z])|신탁|랩어카운트/i.test(t)) return '투자';
    if (/주식|위탁|종합매매|해외투자|가상자산|코인|업비트|빗썸|금현물|증권/.test(t) && !/통장|예금|적금/.test(t)) return 'stock';
    if (o && o.role === 'value') return '펀드';
    if (/저축예금|보통예금|자유예금|(?:보통|자유|자립)예탁금|기업자유|입출금|MMDA|파킹|급여통장|월급통장|생활비?통장|주거래(?!.*(?:적금|예금))|종합통장|머니박스|듬뿍우대/i.test(t) && !/적금|정기예금/.test(t)) return '입출금';
    if (/청년\s*(?:도약|희망|미래)|내일\s*(?:저축|채움)|적금|정기예금|정기예탁|청약|저금통|박스|모으기|적립식|부금|재형|챌린지|26주|공제|저축|예탁금|출자금/.test(t)) return '예적금';
    if (/머니|페이(?!스)|선불/.test(t) && !/통장|계좌|박스/.test(t)) return '페이';
    if (/통장|계좌|금고/.test(t)) return sec === '예적금' || sec === '대출' || sec === '투자' ? sec : '입출금';
    if (/예금/.test(t)) return sec === '입출금' ? '입출금' : '예적금';
    if (sec === '카드') return 'card';
    if (sec === '보험') return 'insure';
    if (sec === '예금') return '입출금';
    return sec || '';
  }

  // ---- 화면 한 장 ---------------------------------------------------------------------
  /**
   * 글 → 조각들(나온 차례대로).
   *  T 글: s 이름 같은 정도, io 은행 이름뿐, h 묶음 제목일 수 있음(그 이름), cnt 개수까지 적힌 제목, btn 단추 옆에 있음
   *  N 번호 · A 잔액일 수 있는 금액 · X 잔액이 아닌 금액(한도·이자·출금가능·합계·원금 …)
   */
  function tokensOf(lines, tiny, one) {
    var out = [], queue = [], dated = false, days = false, detail = 0, seen = {}, btnAt = -9;
    out.lack = 0; // 계좌가 나온 뒤에 '잔액'이라고만 적히고 금액이 안 따라온 곳의 수(금액이 안 읽힌 것)
    function wants(role) { var on = role === 'bal' && out.some(function (x) { return x.k === 'N' || x.k === 'A' || (x.k === 'T' && x.s >= 3); }); if (on) out.lack++; return on; }
    lines.forEach(function (line, li) {
      var ps = scan(line, tiny), money = ps.filter(function (p) { return p.k === 'M' || p.k === 'F'; }), words = ps.filter(function (p) { return p.k === 'T'; });
      if (ps.some(function (p) { return p.tiny; })) out.tiny = true;
      if (DETAIL.test(line)) detail++;
      if (DAY_LINE.test(line)) { days = true; queue = []; return; }
      // 묶음 제목일 수 있는 줄: '입출금 2', '예금 1건 5,000,000원', '적금'
      var sec = money.length <= 1 && ps.every(function (p) { return p.k === 'T' || p.k === 'M'; }) ? sectionOf(bareCount(line, ps)) : null;
      var pad = li - btnAt <= 1; // 바로 앞 줄이 '이체' 같은 단추
      var each1 = words.map(function (p) { return p.t; }).join(' ').split(/\s+/);
      if (words.length && !money.length && (words.every(function (p) { return BTN.test(p.t); }) || each1.every(function (w) { return BTN.test(w) || UI.test(w); }) || (each1.length >= 3 && ACT.test(each1[0]) && each1.filter(function (w) { return BTN.test(w) || UI.test(w); }).length >= each1.length - 1))) { btnAt = li; if (each1.some(function (w) { return ACT.test(w); })) out.push({ k: 'B', line: li }); }
      if (sec) {
        out.push({ k: 'T', t: words.length ? words[0].t : '', s: 1, h: sec.name, cnt: sec.cnt, n: sec.n, btn: pad && MAYBE_BTN.test(flat(sec ? words.map(function (p) { return p.t; }).join('') : '')), line: li });
        queue = []; dated = false;
        if (money.length && !money[0].point) out.push({ k: 'A', v: money[0].v, neg: false, cur: 'KRW', rough: !!money[0].rough, role: '', label: '', line: li, loose: false, g: sec.cnt && words.length > 0 });
        return;
      }
      var prev = null, hasDate = ps.some(function (p) { return p.k === 'D' && !/^\s*D/.test(line.slice(p.i, p.i + p.len)); }), hadLabel = false;
      ps.forEach(function (p, n) {
        if (p.k === 'T') {
          var t = p.t, m = TAIL_LABEL.exec(t);
          if (m && !ONLY_KIND.test(m[1]) && nameScore(m[1]) >= 1) { name(m[1], li); t = m[2]; }
          var next = ps[n + 1], role = roleOf(t);
          if (next && (next.k === 'M' || next.k === 'F')) { prev = t; if (role) { hadLabel = true; return; } }
          else if (role) { if (!ps.some(function (y, k) { return y.k === 'P' || (k > n && y.k === 'T' && !roleOf(y.t)); }) && !PROMO.test(t)) { queue = queue.filter(function (q) { return q.role !== 'sum' && li - q.line <= 8; }); queue.push({ t: t, role: role, line: li, at: out.length, wait: wants(role) }); } hadLabel = true; return; }
          if (/^(?:가입|신규|개설|만기|대출|납입|이체|자동\s*이체|상환)[가-힣\s]{0,6}일$/.test(t)) { hadLabel = true; return; }
          name(t, li);
        } else if (p.k === 'N') { out.push({ k: 'N', no: p.no, tail: !!p.tail, line: li }); queue = []; if (!p.tail) days = false; }
        else if (p.k === 'M' || p.k === 'F') {
          var label = prev, r = roleOf(label), after = ps[n + 1] && ps[n + 1].k === 'T' ? ps[n + 1].t : '';
          prev = null;
          queue = queue.filter(function (q) { return q.role !== 'sum' || li - q.line <= 1 || (q.at === out.length && li - q.line <= 3); });
          if (!r && queue.length && !(label && nameScore(label) >= 2)) { var q = queue.shift(); r = q.role; label = q.t; if (q.wait) out.lack--; }
          if (/^(?:씩|이상|이하|까지|받|혜택|쿠폰|적립|캐시백|할인|지급|드려|주는|남았|부족|더\s|이자|한도|모으|이용|결제|사용\s*가능|납입|입금\s*예정|출금\s*예정)/.test(after)) r = 'other';
          if (!r && label && PROMO.test(label) && nameScore(label) < 1) r = 'other';
          if (p.point) r = 'other';
          if (p.sign === '+') r = r === 'bal' || r === 'value' ? r : 'other';
          if ((!r && ((hasDate && !hadLabel) || dated)) || (days && r !== 'sum')) r = 'tx'; // 날짜 옆의 금액은 거래(납입 내역)예요
          out.push({ k: !r || r === 'bal' || r === 'value' ? 'A' : 'X', v: p.v, neg: !!p.neg, cur: p.k === 'F' ? p.cur : 'KRW', rough: !!p.rough, odd: p.odd === 'comma' ? 'comma' : p.odd ? 'odd' : p.dash ? 'dash' : '', role: r, label: label || '', line: li, won: !!p.won || p.k === 'F', loose: !p.won && !p.grouped && p.k === 'M', tiny: !!p.tiny });
        }
      });
      var when = hasDate && /\d\s*[.\-\/년월]\s*\d/.test(line) && !money.length && !words.some(function (w) { return nameScore(w.t) >= 2; });
      dated = when && !hadLabel;
      // 계좌 이름 아래의 '12월 15일 · 09:12:30  7회차': 여기부터는 거래 목록이라 '잔액 …'도 그 거래 뒤의 잔액이에요
      if (when && /\d{1,2}:\d{2}/.test(line) && !/최근|기준|조회|갱신|업데이트|새로/.test(line) && out.some(function (x) { return (x.k === 'N' && !x.tail) || (x.k === 'T' && x.s >= 3); })) { days = true; queue = []; }
    });
    function name(t, li) {
      if (/뱅킹$|^(?:하나\s*원큐|올원\s*뱅크|i-?ONE\s*(?:Bank|뱅크))$/i.test(t) && instIn(t)) { out.push({ k: 'T', t: t, s: 1, io: true, app: true, line: li }); return; }
      var many = /^(.{2,12}?)\s*[(\[]?\s*\d{1,2}\s*(?:개|건|계좌)?\s*[)\]]?$/.exec(t);
      if (many && INST_ONLY.test(many[1])) { out.push({ k: 'T', t: many[1], s: 2, io: true, app: true, line: li }); return; }
      t = t.replace(/^(\S{2,})\s+\1(?=\s)/, '$1');
      var tail = /^(.{3,}?)\s+(?:관리|복사|편집|설정|상세|더\s*보기|이체|조회|충전|송금|보내기)$/.exec(t); // 이름 옆에 붙어 읽힌 단추
      if (tail && ENDS_PRODUCT.test(tail[1])) t = tail[1];
      var bank = BANK_HEAD.exec(t);
      if (bank && ENDS_PRODUCT.test(bank[2]) && flat(bank[2]).length >= 3) { out.push({ k: 'T', t: bank[1], s: 2, io: true, line: li }); t = bank[2]; }
      var sc = nameScore(t);
      if (sc < 1) return;
      if (sc >= 3) { queue = queue.filter(function (q) { return q.line === li; }); days = false; }
      // 상세 화면은 이름이 제목과 상품명에 두 번 나와요
      if (sc >= 3 && seen[flat(t)] && (detail || one)) sc = 1;
      seen[flat(t)] = 1;
      out.push({ k: 'T', t: t, s: sc, io: INST_ONLY.test(t), line: li });
    }
    out.detail = detail;
    out.forEach(function (x) {
      if (x.k !== 'X' || x.role !== 'sum' || !(x.v > 0) || !/자산\s*:?$/.test(x.label)) return;
      var as = out.filter(function (y) { return y.k === 'A' && y.cur === 'KRW'; }), run = as.some(function (y, n) { for (var s = 0, m = n; m < as.length && s < x.v; m++) if ((s += as[m].v) === x.v) return true; return false; });
      var end = out.indexOf(as[as.length - 1]), tail = as.length > 0 && out.slice(end + 1).some(function (y) { return y.k === 'T' && !y.cnt && (y.s >= 3 || (y.h && !PURE_HEAD.test(flat(y.t)))); });
      if (!run && tail && as.some(function (y) { return y.v > x.v; })) { x.k = 'A'; x.role = ''; }
    });
    headSums(out);
    // 다른 계좌는 모두 '원'이 적혀 있는데 하나만 없으면, 끝 글자가 숫자에 섞였을 수 있어요
    var own = out.filter(function (x) { return x.k === 'A' && !x.g && x.cur === 'KRW'; }), won = own.filter(function (x) { return x.won; }).length;
    if ((won > 1 && won > own.length - won) || own.some(function (x) { return x.odd === 'odd'; })) own.forEach(function (x) { if (!x.won && !x.odd && !x.tiny) x.odd = 'won'; });
    return out;
  }
  /** 제목 바로 뒤의 금액이 뒤에 나오는 잔액 몇 개를 잇달아 더한 값이면 그 묶음의 합계예요(g: 합계) */
  function headSums(tk) {
    function isHead(x, p) { return !!p && p.k === 'T' && x.line - p.line <= 1 && !!(p.cnt || p.h !== undefined || p.io); }
    var plain = tk.filter(function (x, i) { return x.k === 'A' && x.cur === 'KRW' && !isHead(x, tk[i - 1]); });
    /** 대출 금액(제목이나 바로 옆 이름이 대출) */
    function loan(i) { return [tk[i - 1], tk[i + 1]].some(function (t) { return t && t.k === 'T' && (t.h === '대출' || /대출|론$/.test(t.t)); }); }
    /** tk[i] 뒤에 돈이 든(대출이 아닌) 계좌가 더 있는지 */
    function more(i) {
      for (var j = i + 1; j < tk.length; j++) {
        if (tk[j].k === 'T' && tk[j].h === '대출') return false;
        if (tk[j].k === 'A' && tk[j].v > 0 && !tk[j].neg && !loan(j)) return true;
      }
      return false;
    }
    tk.forEach(function (x, i) {
      var p = tk[i - 1], s = 0, j, k;
      if (x.k !== 'A' || !(x.v > 0) || !isHead(x, p)) return;
      // 화면의 전체 합계와 같은 금액인데 뒤에 돈이 든 계좌가 더 있거나, 계좌마다 '잔액'이라고 적힌 화면에서 그 말이 없는 금액
      if ((tk.some(function (y) { return y !== x && y.k === 'X' && y.role === 'sum' && y.v === x.v; }) && more(i)) || (!x.role && !p.io && !loan(i) && tk.filter(function (y) { return y.k === 'A' && y.role === 'bal'; }).length > 1)) { x.g = true; return; }
      for (j = i + 1; j < tk.length && s < x.v; j++) if (tk[j].k === 'A' && tk[j].cur === 'KRW') { s += tk[j].v; if (s === x.v) { x.g = true; return; } }
      // 칸마다 따로 읽혀 제목이 앞에 몰린 글: 뒤쪽 어디서든 잇달아 더해 보기
      for (j = 0; j < plain.length; j++) { if (plain[j].line < x.line) continue; for (k = j, s = 0; k < plain.length && s < x.v; k++) { s += plain[k].v; if (s === x.v) { x.g = true; return; } } }
    });
  }
  /** 제목 줄에서 금액을 뺀 글(개수는 남겨요): '입출금 2 1,534,567원' → '입출금 2' */
  function bareCount(line, ps) {
    var s = line;
    ps.filter(function (p) { return p.k === 'M'; }).forEach(function (p) { s = s.slice(0, p.i) + new Array(p.len + 1).join(' ') + s.slice(p.i + p.len); });
    return s.replace(/[>›»∨∧˅˄⌄⌃▼▲▽△]|\s+[vV^]$/g, ' ').replace(/\s+/g, ' ').trim();
  }

  // 계좌 하나에서 이름(T)·번호(N)·금액(A)이 놓이는 순서. 화면 하나는 한 가지 순서를 써요(앞에 있을수록 흔한 순서)
  var ORDERS = ['TNA', 'TAN', 'NTA', 'ATN', 'NAT', 'ANT'], NO = 1e9, MAX_CARD = 16;
  /** tk[i..j] 를 계좌 하나로 볼 때 어긋나는 정도(작을수록 좋음). 못 묶으면 NO. 묶이면 how 에 무엇이 무엇인지 */
  function cardCost(tk, i, j, order, hn, how) {
    var names = [], insts = [], weak = [], nums = [], amts = [], fall = null, c = 0, n, x, at = {};
    if ((tk[i].k === 'X' && tk[i].role !== 'sum') || tk[i].k === 'B' || tk[j].k === 'B') return NO;
    for (n = i; n <= j; n++) {
      x = tk[n];
      if (x.k === 'T') { if (x.cnt || x.app) return NO; if (x.io) insts.push(n); else if (x.s >= 2 || x.h !== undefined) names.push(n); else weak.push(n); }
      else if (x.k === 'N') nums.push(n);
      else if (x.k === 'B') c += 0.15;
      else if (x.k === 'A') { if (x.g) return NO; amts.push(n); if (amts.length > 2) return NO; }
      else if ((x.role === 'avail' || x.role === 'sum') && (fall === null || (tk[fall].role === 'sum' && x.role === 'avail'))) fall = n;
    }
    var A = amts[0], other = -1;
    if (!amts.length) { if (fall === null || (tk.many && tk[fall].role === 'sum')) return NO; A = fall; c += 0.5; }
    else if (amts.length === 2) {
      var a = tk[amts[0]], b = tk[amts[1]];
      if (a.cur !== b.cur) { c += 0.1; A = a.cur !== 'KRW' ? amts[0] : amts[1]; } // 외화와 원화 환산 금액
      else if (a.v === b.v) c += 0.1;
      else if (!!a.role !== !!b.role) { c += 0.3; A = a.role ? amts[0] : amts[1]; } // 이름표가 붙은 쪽이 잔액
      else return NO;
      other = A === amts[0] ? amts[1] : amts[0];
    }
    if (nums.length > 1) { if (nums.length > 2 || digits(tk[nums[0]].no) !== digits(tk[nums[1]].no)) return NO; c += 0.1; }
    var strong = names.filter(function (k) { return tk[k].s >= 3; }), main = -1;
    if (strong.length) {
      main = pickName(tk, strong);
      for (n = 1; n < strong.length; n++) {
        if (tk[strong[n]].line === tk[strong[n - 1]].line) { c += 0.1; continue; }
        c += apart(tk, strong[n - 1], strong[n]) ? 1.65 : 0.65;
        if (how) { how.two = true; how.flip = how.flip || apart(tk, strong[n - 1], strong[n]); }
      }
      names.forEach(function (k) { if (strong.indexOf(k) < 0) { c += tk[k].h !== undefined ? 0.4 : 0.15; if (how && apart(tk, Math.min(k, main), Math.max(k, main))) how.flip = true; } });
    } else if (names.length) { main = names[0]; c += tk[main].h !== undefined ? (tk[main].btn || !tk[main].h ? 0.9 : (insts.indexOf(main - 1) >= 0 ? hn - 0.18 : hn) + (PURE_HEAD.test(flat(tk[main].t)) ? 0.35 : ENDS_PRODUCT.test(tk[main].t) ? 0 : 0.3)) : 0.1; c += (names.length - 1) * 0.3; }
    else if (insts.length) { c += nums.length ? 0.1 : 0.4; }
    else if (nums.length) { c += weak.length ? 0.25 : 0.35; if (weak.length) main = weak[weak.length - 1]; }
    else if (weak.length) { c += 0.75; main = weak[weak.length - 1]; }
    else return NO;
    if (insts.length > 1) c += (insts.length - 1) * 0.5;
    insts.forEach(function (k) {
      var lo = Math.min(k, main >= 0 ? main : k), hi = Math.max(k, main >= 0 ? main : k), split = false;
      var own = main >= 0 ? instIn(tk[main].t) : '';
      if (own && own !== instOf(tk[k].t)) c += 0.5;
      if (nums.length && (nums[0] === k + 1 || (nums[0] === k - 1 && tk[nums[0]].line === tk[k].line))) return;
      for (var q1 = lo; q1 <= hi; q1++) if (tk[q1].k === 'A') split = true;
      var first = order.charAt(0) === 'A'; // 금액이 먼저인 화면: 은행 이름은 맨 앞이나 맨 뒤
      if (split) c += k === i && first ? 0.05 : 0.4;
      else if (first && k === j && k > main) c += 0.05;
      else if (nums.length && nums[0] < k && main < nums[0]) c += 0.3;
    });
    c += weak.length * 0.05;
    at.T = main >= 0 ? main : insts.length ? insts[0] : undefined; at.N = nums.length ? nums[0] : undefined; at.A = A;
    for (n = 0; n < 3; n++) for (var m = n + 1; m < 3; m++) { var p = at[order.charAt(n)], q = at[order.charAt(m)]; if (p !== undefined && q !== undefined && p > q) { c += 1; if (how) how.flip = true; } }
    c += (tk[j].line - tk[i].line) * 0.02;
    if (how) { how.main = main; how.names = strong.length ? strong : names; how.insts = insts; how.weak = weak; how.N = at.N; how.A = A; how.other = other; how.fall = !amts.length; }
    return c;
  }
  /** 두 이름 사이에 번호·은행 이름·단추·다른 금액이 있으면 한 계좌의 이름이 아니에요 */
  function apart(tk, a, b) {
    for (var i = a + 1; i < b; i++) if (tk[i].k !== 'T' || tk[i].io) return true;
    return false;
  }
  /** 이름이 여럿이면: 아주 흔한 말('입출금통장')보다 고유한 이름 */
  function pickName(tk, list) {
    var own = list.filter(function (k) { return !GENERIC.test(flat(tk[k].t)); });
    return own.length ? own[0] : list[0];
  }
  /** 계좌에 넣지 않고 남겨 둘 때의 값 */
  function strayCost(tk, i) {
    var x = tk[i], p = tk[i - 1];
    if (x.k === 'T') return x.cnt ? 0 : x.h !== undefined ? 0.1 : x.io ? 0.2 : x.s >= 3 ? (unused(tk, i) ? 0.1 : 0.6) : x.s === 2 ? 0.4 : 0.04;
    if (x.k === 'N') return 0.9;
    if (x.k === 'B') return 0;
    if (x.k === 'A') return x.g ? 0 : p && p.k === 'T' && (x.line - p.line) <= 1 && (p.cnt || p.h) ? 0.25 : p && p.h === '' && x.line - p.line <= 1 ? 0.6 : p && p.io && x.line - p.line <= 1 ? 0.45 : 1.2;
    return x.role === 'cost' ? 0.2 : 0.02;
  }
  /** 이름 뒤에 한도만 적힌 대출: 아직 안 쓴 것이라 잔액이 없어요 */
  function unused(tk, i) { var y = tk[i + 1]; return !!y && y.k === 'X' && /한도/.test(y.label) && /대출|론/.test(tk[i].t); }
  /** 한 가지 순서로 화면 전체를 묶어요 */
  function layout(tk, order, hn) {
    var n = tk.length, best = [0], from = [], i, j, c;
    if (tk.many === undefined) tk.many = tk.some(function (x) { return x.k === 'A' && !x.g; });
    for (i = 1; i <= n; i++) best[i] = NO;
    for (i = 0; i < n; i++) {
      if (best[i] >= NO) continue;
      c = best[i] + strayCost(tk, i);
      if (c < best[i + 1]) { best[i + 1] = c; from[i + 1] = { i: i, card: false }; }
      for (j = i; j < n && j < i + MAX_CARD; j++) {
        if (tk[j].cnt) break;
        c = cardCost(tk, i, j, order, hn);
        if (c < NO && best[i] + c < best[j + 1]) { best[j + 1] = best[i] + c; from[j + 1] = { i: i, card: true }; }
      }
    }
    var parts = [], k = n;
    while (k > 0) { parts.unshift({ i: from[k].i, j: k - 1, card: from[k].card }); k = from[k].i; }
    return { tk: tk, order: order, hn: hn, cost: best[n], parts: parts };
  }
  /** 이름이 먼저 죽 나오고 금액이 뒤에 몰린 글(칸마다 따로 읽힌 것)은 차례대로 짝지어 다시 늘어놓아요 */
  var PURE_HEAD = /^(?:입출금|예[\/·,&]?적금|예금[\/·,&]적금|적금|예금|대출|펀드|외화|투자|카드|보험|페이|연금|신탁)(?:계좌|자산|상품)?$/;
  function zipped(tk) {
    var list = [], amts = [], heads = [], maybe = [], cur = null, wait = null, i, x, y;
    for (i = 0; i < tk.length; i++) {
      x = tk[i]; y = tk[i - 1];
      if (x.k === 'A' && y && y.k === 'T' && (x.g || y.cnt || (y.h !== undefined && y.line === x.line)) && x.line - y.line <= 1) { heads.push(x); if (maybe[maybe.length - 1] === y) maybe.pop(); continue; }
      if (x.k === 'A') { amts.push(x); continue; }
      if (x.k === 'T' && x.cnt) { wait = null; cur = null; heads.push(x); continue; }
      if (x.k === 'X' && x.role === 'sum') { heads.push(x); continue; }
      if (x.k === 'T' && x.h && !amts.length) {
        y = tk[i + 1];
        if (y && (y.k === 'N' || (y.io && tk[i + 2] && tk[i + 2].k === 'N'))) { cur = wait ? [wait, x] : [x]; wait = null; list.push(cur); } else { maybe.push(x); cur = null; if (PURE_HEAD.test(flat(x.t))) wait = null; }
        continue;
      }
      y = tk[i + 1];
      if (x.k === 'T' && x.s >= 3 && x.h === undefined) {
        if (amts.length) return null;
        cur = wait ? [wait, x] : [x]; wait = null; list.push(cur);
      } else if (x.k === 'N') { if (amts.length) return null; if (cur && !cur.some(function (t) { return t.k === 'N'; })) cur.push(x); else { cur = wait ? [wait, x] : [x]; list.push(cur); } wait = null; }
      else if (x.k === 'T' && x.io) { if (amts.length) continue; var u = tk[i - 1]; if (y && y.k === 'N' && cur && !cur.some(function (t) { return t.k === 'N'; })) cur.push(x); else wait = x.app || (u && u.k === 'T' && u.io) ? null : x; }
    }
    function lineAt(l) { return l[l.length > 1 && l[0].io ? 1 : 0].line; }
    var lack = amts.length - list.length, first = list.length ? lineAt(list[0]) : -1;
    [maybe, maybe.filter(function (t) { return !PURE_HEAD.test(flat(t.t)); }), maybe.filter(function (t) { return ENDS_PRODUCT.test(t.t); }), maybe.filter(function (t) { return t.line > first; }),
      maybe.filter(function (t, n) { return !PURE_HEAD.test(flat(t.t)) && !maybe.slice(n + 1).some(function (u) { return flat(u.t) === flat(t.t); }) && maybe.slice(0, n).some(function (u) { return flat(u.t) === flat(t.t); }); })].forEach(function (m) {
      if (lack > 0 && m.length === lack) { list = list.concat(m.map(function (t) { return [t]; })).sort(function (p, q) { return lineAt(p) - lineAt(q); }); lack = 0; }
    });
    if (list.length < 2 || list.length !== amts.length) return null;
    var out = heads.slice();
    list.forEach(function (l, n) { l.forEach(function (t) { out.push(t); }); out.push(amts[n]); });
    out = out.map(function (x, n) { var o = {}, k; for (k in x) o[k] = x[k]; o.line = n; return o; });
    out.detail = tk.detail; out.lack = tk.lack; out.zip = true;
    return out;
  }

  /** 묶은 결과를 계좌·합계로 풀어요 */
  function unfold(lay, pageInst) {
    var tk = lay.tk, r = { items: [], skipped: [], sums: [], hidden: 0, more: false, inst: pageInst, loneT: 0 }, sec = '', head = '', at = 0;
    var zip = !!tk.zip; // 제목이 앞에 몰린 글에서는 어느 제목 아래인지 몰라요
    var carded = {}, first = lay.order.charAt(0) === 'A';
    lay.parts.forEach(function (p) { if (p.card) for (var i = p.i; i <= p.j; i++) carded[i] = true; });
    /** 바로 옆에 금액을 못 찾은 계좌(번호나 상품 이름)가 있는지: 금액이 뒤에 오는 화면은 앞쪽, 앞에 오는 화면은 뒤쪽을 봐요 */
    function lonely(i, step) {
      if ((step < 0) === first) return false;
      while (tk[i] && !carded[i] && tk[i].k === 'X' && tk[i].role !== 'sum') i += step;
      return !!tk[i] && !carded[i] && (tk[i].k === 'N' || (tk[i].k === 'T' && tk[i].s >= 3 && !tk[i].io && !tk[i].cnt && tk[i].h === undefined && !unused(tk, i)));
    }
    lay.parts.forEach(function (p) {
      var x = tk[p.i], b = tk[p.i - 1];
      if (!p.card) {
        if (x.k === 'N' || (x.k === 'T' && x.s >= 3 && !x.io && !unused(tk, p.i))) r.loneT++;
        if (x.k === 'T') {
          if (x.h !== undefined && !(x.btn && !x.cnt)) { sec = x.h; r.sums.push({ v: null, sec: sec, at: at }); }
          if (x.io) { head = b && b.k === 'T' && b.io ? '' : instOf(x.t); } // 은행 이름이 잇달아 나오면(칸마다 따로 읽힌 글) 어느 계좌의 것인지 몰라요
          if (x.s >= 3 && tk[p.i + 1] && tk[p.i + 1].k === 'N') r.hidden++;
        } else if (x.k === 'A' && x.cur === 'KRW') r.sums.push({ v: x.v, sec: sec, n: b && b.cnt ? b.n : 0, at: at, total: !(b && b.h !== undefined), bare: !(b && b.k === 'T' && (b.h !== undefined || b.io)) });
        else if (x.k === 'X' && x.role === 'sum') r.sums.push({ v: x.v, sec: sec, at: at, total: true });
        return;
      }
      var how = {}, i;
      cardCost(tk, p.i, p.j, lay.order, lay.hn, how);
      for (i = p.i; i <= p.j; i++) if (tk[i].k === 'X' && tk[i].role === 'sum' && i !== how.A) r.sums.push({ v: tk[i].v, sec: sec, at: i > how.A ? 0 : at, total: true });
      var it = itemOf(tk, p, how, zip ? '' : sec, head, pageInst);
      if (!it) return;
      it.at = at++; it.sec = zip ? '' : sec;
      // 화면의 다른 계좌와 놓인 순서가 다르거나, 금액이 없는 계좌와 맞붙어 있으면 짝이 바뀌었을 수 있어요
      if (how.flip || lonely(p.i - 1, -1) || lonely(p.j + 1, 1)) it.near = true;
      it.two = !!how.two;
      if (how.main >= 0 && tk[how.main].h !== undefined) it.headed = true; // '입출금통장 25,067,348원'은 묶음의 합계일 수도 있어요
      if (it.why) r.skipped.push(it); else r.items.push(it);
    });
    // 다른 계좌는 이름이 하나인데 한 계좌만 이름이 둘이면, 앞 이름의 금액이 안 읽힌 것일 수 있어요
    if (r.items.some(function (x) { return !x.two; })) r.items.forEach(function (x) { if (x.two) x.near = true; });
    minusTwice(r);
    r.hits = checkSums(r);
    r.lack = tk.lack || 0; r.zip = zip;
    r.cost = lay.cost - r.hits + r.lack * 0.3;
    return r;
  }

  // ---- 통장 하나의 화면: 이름·번호·잔액 아래에 거래 목록 --------------------------------------
  // 거래의 날짜나 시각: '12.20', '2026-12-20 14:33:22', '12월 20일', '14:33'. 만기일·기준 시각·조회 기간은 아니에요
  var WHEN = /^\s*(?:오늘|어제|그제)(?=$|[\s|·])|(?:^|[^\d.\-\/])(?:(?:20)?\d{2}\s*[.\-\/년]\s*)?(?:0?[1-9]|1[0-2])\s*(?:[.\-\/]\s*(?:0[1-9]|[12]\d|3[01])(?!\d|\s*%|\s*[.,\-\/]\s*\d|\s*[원주개](?![가-힣]))|월\s*(?:\d{1,2}\s*일|[0-3]?\d[27]?[\])}!|]))|(?:^|[\s·ㆍ|])(?:[01]?\d|2[0-3]):[0-5]\d(?::[0-5]\d)?(?!\d)/; // '12월 212)'는 '21일'이 뭉개진 것
  var NOT_WHEN = /만기|가입(?!금)|신규|개설|기준|조회|최근|까지|부터|예정|(?:납입|이체|결제|상환|출금|지급|갱신)\s*일|기간|갱신|업데이트|~|D\s*-\s*\d/;
  var WON_AMT = '[₩￦]?\\s*\\d{1,3}(?:[,.]\\s?\\d{3})+|[₩￦]?\\s*\\d+\\s*원';
  var MOVED = new RegExp('(?:^|[^\\d*])[-+]\\s*(?:' + WON_AMT + ')|(?:입금|출금|지급|찾으신\\s*금액|맡기신\\s*금액)\\s*:?\\s*[-+]?\\s*(?:' + WON_AMT + ')', 'g'), RUNNING = /잔\s*액\s*:?\s*(-?\s*[₩￦]?\s*(?:\d{1,3}(?:[,.]\s?\d{3})+(?![\d,.]*\d)|\d[\d,.]*))\s*원?/g;
  /** 계좌 이름 아래에서 거래 목록이 시작되는 줄. 없으면 null. 돌려줌: { at 줄 번호, left 맨 위 거래 뒤의 잔액(모르면 null), maybe '잔액'이라는 말 없이 적힌, 잔액일 만한 금액 } */
  function txList(lines) {
    var head = -1, at = -1, i, dates = 0, times = 0, moved = 0, runs = [], amts = 0, names = 0, maybe = null;
    function when(k) { return WHEN.test(lines[k]) && !NOT_WHEN.test(lines[k]) && !/(?:가입|만기|신규|개설|납입|이체|결제|상환|지급|기준|조회|거래)\s*(?:일|일자|일시|기간)\s*:?$/.test(lines[k - 1] || ''); }
    function dated(k) { return when(k) && (k || !/^\D{0,8}\d{1,2}:\d{2}/.test(lines[0])); } // 맨 윗줄의 '9:41'은 휴대폰 시계예요
    // 계좌 이름이나 번호가 처음 나오는 줄. 들어오고 나간 금액이나 거래한 날짜가 같이 적힌 줄은 거래예요
    for (i = 0; i < lines.length && head < 0; i++) {
      var ps = scan(lines[i]), no = ps.some(function (p) { return p.k === 'N' && !p.tail; });
      if (no || (!new RegExp(MOVED.source).test(lines[i]) && !dated(i) && ps.some(function (p) { return p.k === 'T' && nameScore(p.t) >= 3 && kindOf(p.t) !== 'card'; }))) head = i;
    }
    // 그보다 먼저 날짜와 금액이 나오면, 목록을 내려서 찍은 사진이에요(계좌는 없어요)
    var early = false, seen = -1, paid = false;
    for (i = 0; i < head; i++) { if (seen < 0 && dated(i)) seen = i; if (new RegExp(WON_AMT).test(lines[i])) paid = true; }
    if (seen >= 0 && (paid || (head - seen <= 1 && new RegExp(WON_AMT).test(lines[head + 1] || '')))) { at = seen; early = true; }
    for (i = head + 1; head >= 0 && i < lines.length && at < 0; i++) if (when(i)) at = i;
    if (at < 0) return null;
    // 금액이 날짜보다 먼저 나오는 모양: '스타벅스  출금 5,500원' 다음 줄에 '12.20 14:33  잔액 …'
    if (!early && at - 1 > head && new RegExp(MOVED.source).test(lines[at - 1]) && !new RegExp(RUNNING.source).test(lines[at - 1])) at--;
    for (i = at; i < lines.length; i++) {
      if (/(?:^|[^\d*-])\d{2,6}-[\d*]{2,8}-[\d*]{3,8}(?!\d)/.test(lines[i]) && !WHEN.test(lines[i])) return null; // 계좌번호가 또 나오면 계좌가 여럿인 화면
      if (when(i)) { dates++; if (/(?:^|\s)\d{1,2}:\d{2}/.test(lines[i])) times++; }
      if (nameScore(lines[i]) >= 3 && ENDS_PRODUCT.test(lines[i])) names++;
      each(RUNNING, lines[i], function (m) { var v = m[1].replace(/[^\d,.]/g, ''); runs.push(/^\d{1,3}(?:[,.]\d{3})*$/.test(v) ? (/^-/.test(m[1]) ? -1 : 1) * toNum(v) : null); }); // 쉼표 자리가 깨진 숫자는 안 믿어요
      var rest = lines[i].replace(RUNNING, ' '), mv = (rest.match(MOVED) || []).length;
      moved += mv;
      each(new RegExp(WON_AMT), rest, function (m) { amts++; if (!mv && amts > 1 && maybe === null) maybe = toNum(m[0]); });
    }
    // 들어오고 나간 금액이 날짜만큼 있거나, 거래마다 금액과 잔액이 짝지어 있거나, 거래한 시각이 적혀 있어야 거래 목록이에요
    if (!(times && amts && names <= dates * 0.5) && !(moved && (moved >= dates * 0.4 || (amts >= dates && names <= dates * 0.4))) && !(runs.length && amts >= runs.length * 0.5)) return null;
    return { at: at, early: early, left: runs.length ? runs[0] : null, maybe: maybe };
  }

  /**
   * 화면 한 장 읽기.
   * 돌려줌: { items: [{ name, inst, instBy, kind, number, tail, amount, cur, cost, sure, ok, note }], skipped: [{ name, amount, why }], sums, hidden: 잔액이 가려진 계좌 수, more: 화면의 합계보다 적게 읽음 }
   */
  function read(text) {
    var lines = linesOf(text), list = txList(lines);
    if (list) lines = lines.slice(0, list.at);
    var tk = tokensOf(lines, false, !!list), none = { items: [], skipped: [], sums: [], hidden: 0, more: false, inst: '' };
    if (!tk.length) return none;
    // 이 화면의 은행: 은행 이름만 적힌 글이 한 가지뿐일 때만
    var banks = {};
    tk.forEach(function (x) { if (x.k === 'T' && x.io) { var b = instOf(x.t); if (b) banks[b] = 1; } });
    lines.slice(0, 6).forEach(function (l) { var m = /^(.{2,12}?)\s*(?:스타|스마트|모바일|인터넷|기업)?\s*뱅킹$/.exec(l), b = m && instIn(l.replace(/\s*(?:스타|스마트|모바일|인터넷)?\s*뱅킹$/, '') + '은행'); if (b) banks[b] = 1; });
    var inst = Object.keys(banks).length === 1 ? Object.keys(banks)[0] : '', best = null, all = [], more = tokensOf(lines, true, !!list);
    (more.tiny ? [tk, more] : [tk]).forEach(function (one, ti) {
      var z = zipped(one);
      [one].concat(z ? [z] : []).forEach(function (list, zi) {
        (zi ? ['TNA'] : ORDERS).forEach(function (o, oi) {
          [0.3, 0.9].forEach(function (hn) {
            var lay = layout(list, o, hn), r = unfold(lay, inst);
            r.cost += zi * 0.4 + oi * 0.02 + ti * 0.1;
            if (MT.Balances.trace) MT.Balances.trace(o, hn, zi, r, lay);
            all.push(r);
            if (!best || r.cost < best.cost - 1e-9) best = r;
          });
        });
      });
    });
    onlyOne(best, lines);
    unsure(best, all);
    if (list) twice(best, list);
    pageBank(best);
    // 상품 이름도 번호도 은행도 없는 목록은 은행 화면이 아니에요
    if (!best.items.some(function (it) { return it.strong; })) { best.items = []; if (!best.skipped.length) { none.hidden = best.hidden; return none; } }
    return best;
  }

  /** 통장 하나의 화면에서 거래 목록이 시작되는 줄(이용내역 해석기가 위쪽의 계좌 이름·잔액을 거래로 보지 않게). 그런 화면이 아니면 0 */
  function listAt(lines) {
    var l = txList((lines || []).map(function (x) { return linesOf(x)[0] || ''; }));
    if (!l || l.early) return 0;
    // 위쪽에 계좌번호나, 상품 이름과 금액이 함께 있어야 계좌 머리예요(목록만 찍힌 사진에서 '추가입금' 같은 거래 이름을 계좌로 보지 않게)
    var top = lines.slice(0, l.at).map(function (x) { return linesOf(x)[0] || ''; });
    return top.some(function (x) { return scan(x).some(function (p) { return p.k === 'N' && !p.tail; }); }) || (top.length > 1 && top.some(function (x) { return new RegExp(WON_AMT).test(x); })) ? l.at : 0;
  }

  /** 거래 목록이 붙은 통장 하나의 화면: 위의 잔액이 맨 위 거래 뒤의 잔액과 같으면 두 번 읽어 맞춰 본 셈이에요. 다르면 물어봐요 */
  function twice(r, list) {
    var it = r.items.length === 1 && !r.skipped.length ? r.items[0] : null, left = list.left;
    if (!it || it.cur !== 'KRW') return;
    if (it.amount === left || (left === null && it.amount === list.maybe)) { if (it.kind && (it.name || it.number)) { it.ok = it.sure = it.twice = true; it.note = ''; } } else if (it.ok && left !== null) {
      it.ok = it.sure = false;
      it.note = '맨 위 거래에 적힌 잔액(' + left.toLocaleString('en-US') + '원)과 달라요. 맞는 금액인지 봐 주세요.';
    }
  }

  /** 계좌 하나의 상세 화면(가입일·만기일·금리 … 가 세 가지 넘게 적힘): 이름도 번호도 없는 나머지 금액은 그 계좌의 설명이에요('0회 적립금액 0원') */
  function onlyOne(r, lines) {
    var seen = {};
    each(DETAILS, lines.join('\n'), function (m) { seen[flat(m[0])] = 1; });
    if (Object.keys(seen).length < 3 || r.items.filter(function (x) { return x.strong || x.number; }).length !== 1) return;
    r.items = r.items.filter(function (x) { return x.strong || x.number; });
  }

  /**
   * 금액 하나가 안 읽히면 뒤 계좌들의 금액이 한 칸씩 밀려도 그럴듯해 보여요. 그럴 수 있는 화면은 물어봐요:
   *  비슷하게 그럴듯한 다른 묶음에서 금액이 다르거나, 짝을 못 찾은 이름과 금액이 함께 남은 화면
   */
  function unsure(best, all) {
    function same(x, z) { return x.number || z.number ? x.number === z.number : flat(x.name) === flat(z.name); }
    // 이름과 금액이 따로 몰린 글에서 금액이 하나라도 안 읽혔으면 그 뒤가 모두 밀려요
    var gap = best.zip && best.lack > 0, odd = gap || (best.loneT > 0 && best.sums.some(function (s) { return s.bare && !s.ok && s.v > 0; }));
    function left(r) { return r.loneT + r.sums.filter(function (s) { return s.v > 0 && !s.ok; }).length; } // 설명이 안 되는 이름·금액
    if (!odd) odd = all.some(function (r) {
      return r !== best && r.cost - best.cost <= MT.Balances.GAP && (left(best) > 0 || !left(r)) && best.items.some(function (x) {
        var y = r.items.filter(function (z) { return z.cur === x.cur && same(x, z); }), w = r.items.filter(function (z) { return z.cur === x.cur && z.amount === x.amount; });
        return (y.length === 1 && y[0].amount !== x.amount) || (!y.length && w.length === 1 && !same(x, w[0]) && (x.headed || !w[0].headed)); // 제목 말로만 바뀐 것은 같은 계좌
      });
    });
    best.items.forEach(function (x) {
      // 합계가 맞으면 금액은 다 읽은 것이지만, 금액 없는 이름이 남아 있으면 짝은 바뀌었을 수 있어요
      if ((!odd && !x.near && !(x.headed && best.loneT > 0)) || (x.twoSum && !(odd && best.loneT > 0)) || !x.ok) return;
      x.ok = x.sure = false;
      x.note = '이름과 금액의 짝이 확실하지 않아요. 이 계좌의 잔액이 맞는지 봐 주세요.';
    });
  }

  /** 은행이 안 적힌 계좌: 같은 화면의 다른 계좌들이 모두 한 은행이면 그 은행(하나뿐이면 짐작 — 물어봐요) */
  function pageBank(r) {
    var seen = {}, ks;
    r.items.forEach(function (x) { if (x.inst && x.instBy !== 'page' && x.kind !== '페이') seen[x.inst] = (seen[x.inst] || 0) + 1; });
    ks = Object.keys(seen);
    var lost = r.items.filter(function (x) { return !x.inst && x.kind !== '페이'; }).length;
    r.items.forEach(function (x) {
      if (x.kind === '페이') return;
      if (x.instBy === 'page' && ks.some(function (k) { return k !== x.inst; })) { x.inst = ''; x.instBy = ''; }
      if (!x.inst && ks.length === 1) { x.inst = ks[0]; x.instBy = seen[ks[0]] > 1 && seen[ks[0]] >= lost ? 'page' : 'guess'; }
    });
  }

  /** 묶인 조각들 → 계좌 하나 */
  function itemOf(tk, p, how, sec, head, page) {
    var name = how.main >= 0 ? tidy(tk[how.main].t) : '', A = tk[how.A], no = how.N !== undefined ? tk[how.N].no : '', texts = [], cost = 0, i;
    for (i = p.i; i <= p.j; i++) { if (tk[i].k === 'T') texts.push(tk[i].t); if (tk[i].k === 'X' && tk[i].role === 'cost' && !cost) cost = tk[i].v; }
    var all = texts.join(' '), inst = '', by = '', own = how.insts.length ? instOf(tk[how.insts[how.insts.length - 1]].t) : '';
    if (own) { inst = own; by = 'name'; }
    if (!inst && (inst = instIn(name) || instIn(all))) by = 'name';
    if (!inst && head) { inst = head; by = 'head'; }
    if (!inst && no && (inst = instByNumber(no))) by = 'number';
    if (!inst && page) { inst = page; by = 'page'; }
    var kind = A.cur !== 'KRW' ? '외화' : kindOf(name, sec, A) || kindOf(all, sec, A);
    if (!kind && (no || own)) kind = '입출금';
    var stick = /^(.+\D)\s(\d{1,3})$/.exec(name);
    if (stick && +stick[2] === A.v) name = stick[1].trim();
    var it = {
      name: name, inst: inst, instBy: by, kind: kind, number: no, tail: digits(no.replace(/^.*\*/, '')).slice(-4), amount: A.neg && kind !== '대출' ? -A.v : A.v, cur: A.cur, cost: kind === '펀드' ? cost : 0,
      sure: false, ok: !A.rough && !A.loose && !A.odd && !how.fall && !!kind && (!!name || !!no), strong: how.names.some(function (k) { return tk[k].s >= 3 || ENDS_PRODUCT.test(tk[k].t); }) || !!own || no.length >= 8, note: ''
    };
    if (it.tail.length < 3) it.tail = '';
    it.weak = (!!A.tiny || A.odd === 'won' || A.odd === 'comma') && !how.fall && !!kind && !!(name || no); // 합계까지 맞으면 믿어도 되는 금액
    if (kind === 'card' || kind === 'stock' || kind === 'point' || kind === 'insure') return { name: name || all, inst: inst, amount: A.v, why: kind };
    if (!it.name && !it.number && !inst) return null;
    if (A.rough) it.note = '만 원 단위로 줄여 적힌 금액이에요. 정확한 금액을 넣어 주세요.';
    else if (how.fall) it.note = A.role === 'avail' ? '출금할 수 있는 금액만 보여요. 잔액이 맞는지 봐 주세요.' : '합계로 적힌 금액이에요. 이 계좌의 잔액이 맞는지 봐 주세요.';
    else if (A.odd) it.note = A.odd === 'dash' ? '금액 앞에 ‘-’ 같은 줄이 보여요. 마이너스 통장이면 앞에 -를 붙여 주세요.' : A.odd === 'comma' ? '쉼표 자리가 맞지 않아요. 금액이 맞는지 봐 주세요.' : '금액의 끝 글자가 흐려요. 금액이 맞는지 봐 주세요.';
    else if (A.loose) it.note = '쉼표나 ‘원’이 안 보이는 숫자예요. 금액이 맞는지 봐 주세요.';
    else if (!kind) it.note = '어떤 계좌인지 알 수 없어요. 종류를 골라 주세요.';
    return it;
  }
  var GENERIC = /^(?:자유|수시|저축|보통)?(?:입출금(?:통장|계좌)?|예금|통장|계좌)$|^(?:정기예금|자유적금|정기적금|적금|대출|신용대출|CMA|외화통장|머니|청약)$/;
  function tidy(t) { return t.replace(/\s*[(\[]\s*$/, '').replace(/^\s*[)\]]\s*/, '').replace(/\s+/g, ' ').trim().slice(0, 40); }

  /** 마이너스통장이 통장(-금액)과 대출 양쪽에 나온 것은 한 번만 */
  function minusTwice(res) {
    res.items.slice().forEach(function (x) {
      if (x.kind !== '대출') return;
      var twin = res.items.filter(function (y) { return y !== x && y.kind === '입출금' && y.amount < 0 && -y.amount === x.amount; })[0];
      if (!twin) return;
      res.items.splice(res.items.indexOf(x), 1);
      res.skipped.push({ name: x.name, inst: x.inst, amount: x.amount, why: 'twice', at: x.at });
    });
  }

  /** 화면에 적힌 합계와 견주기: 더해서 딱 맞으면 그 계좌들은 확인된 것(sure). 맞은 만큼 점수를 돌려줘요 */
  function checkSums(res) {
    var its = res.items.filter(function (x) { return x.cur === 'KRW'; }), extra = res.skipped, hits = 0;
    function add(list) { return list.reduce(function (s, x) { return s + x.amount; }, 0); }
    function mark(list) { list.forEach(function (x) { if (x.weak && list.length > 1) { x.ok = true; x.note = ''; } if (x.ok) x.sure = true; if (list.length > 1) x.twoSum = true; }); hits += list.length > 1 ? 1 : 0.4; return true; }
    var heads = res.sums.filter(function (s) { return !s.total; });
    res.sums.forEach(function (s) {
      if (!(s.v > 0)) return;
      // 이 제목부터 다음 제목까지의 계좌
      var next = heads.filter(function (h) { return h !== s && h.at > s.at; }).map(function (h) { return h.at; }), end = next.length ? Math.min.apply(null, next) : 1e9;
      var part = its.filter(function (x) { return x.at >= s.at && x.at < end; }), partX = extra.filter(function (x) { return x.at >= s.at && x.at < end; });
      var assets = its.filter(function (x) { return x.kind !== '대출'; }), loans = its.filter(function (x) { return x.kind === '대출'; }), done = false;
      [part, assets, loans, its.filter(function (x) { return s.sec && x.kind === s.sec; }), its].forEach(function (l) { if (!done && l.length && add(l) === s.v) done = mark(l); });
      // 제목에 적힌 개수만큼 잇달아 더한 것이 합계와 같으면(칸마다 따로 읽혀 제목이 앞에 몰린 글)
      for (var k = 0; s.n > 1 && !done && k + s.n <= its.length; k++) if (add(its.slice(k, k + s.n)) === s.v) done = mark(its.slice(k, k + s.n));
      if (!done && part.length && partX.length && add(part) + add(partX) === s.v) done = mark(part);
      if (!done && assets.length && loans.length && add(assets) - add(loans) === s.v) done = mark(its);
      if (!done && assets.length && extra.length && add(assets) + add(extra.filter(function (x) { return x.why !== 'card'; })) === s.v) done = mark(assets);
      s.ok = done;
      if (!done && !s.bare && (s.total ? assets.length && !extra.length && add(assets) < s.v : part.length && /^(?:입출금|예적금|예금|대출)$/.test(s.sec) && add(part) < s.v)) res.more = true;
    });
    return hits;
  }

  // ---- 여러 장 ------------------------------------------------------------------------
  function sameAcc(a, b) {
    if (a.kind !== b.kind || a.cur !== b.cur) return false;
    if (a.inst && b.inst && a.inst !== b.inst) return false;
    if (a.tail && b.tail) return tailHit(a.tail, b.tail) && (a.number.length < 8 || b.number.length < 8 || digits(a.number) === digits(b.number) || /\*/.test(a.number + b.number));
    return !a.tail && !b.tail && flat(a.name) === flat(b.name);
  }
  function tailHit(a, b) { a = digits(a); b = digits(b); var n = Math.min(a.length, b.length); return n >= 3 && a.slice(-n) === b.slice(-n); }

  /**
   * 캡처에서 읽은 글(여러 장은 배열이나 '--- 다음 캡처 ---' 줄로 나눈 글) → 계좌들.
   * 겹치게 찍은 사진의 같은 계좌는 한 번만. 잔액이 서로 다르면 물어봐요.
   */
  function parse(input) {
    var texts = Object.prototype.toString.call(input) === '[object Array]' ? input : str(input).split(PART);
    var out = { items: [], skipped: [], pages: 0, hidden: 0, more: false, sums: [] };
    texts.forEach(function (text) {
      if (!str(text).trim()) return;
      var r = read(text), taken = [];
      out.pages++;
      out.hidden += r.hidden;
      out.more = out.more || r.more;
      r.items.forEach(function (it) {
        var old = out.items.filter(function (x) { return x.page !== out.pages && taken.indexOf(x) < 0 && sameAcc(x, it); })[0];
        if (!old) { it.page = out.pages; out.items.push(it); return; }
        taken.push(old);
        if (old.amount === it.amount) { if (it.sure && !old.sure) { old.sure = old.ok = true; old.note = ''; old.twice = it.twice; } if (!old.number && it.number) { old.number = it.number; old.tail = it.tail; } return; }
        if (it.sure && !old.sure) { it.page = out.pages; out.items[out.items.indexOf(old)] = it; return; }
        if (old.sure && !it.sure) return;
        old.sure = old.ok = false;
        old.note = '사진마다 잔액이 달라요(' + old.amount.toLocaleString('en-US') + ' · ' + it.amount.toLocaleString('en-US') + '). 맞는 금액을 넣어 주세요.';
      });
      r.skipped.forEach(function (s) { s.page = out.pages; if (!out.skipped.some(function (x) { return flat(x.name) === flat(s.name) && x.amount === s.amount; })) out.skipped.push(s); });
      out.sums = out.sums.concat(r.sums);
    });
    // 여러 장에 걸친 목록의 합계: 모두 더해 맞는지 한 번 더 봐요
    if (out.pages > 1) {
      var krw = out.items.filter(function (x) { return x.cur === 'KRW'; });
      out.sums.forEach(function (s) {
        if (!(s.v > 0) || s.ok) return;
        [krw.filter(function (x) { return x.kind !== '대출'; }), krw.filter(function (x) { return x.sec === s.sec && s.sec; })].forEach(function (list) {
          if (list.length && list.reduce(function (n, x) { return n + x.amount; }, 0) === s.v) { list.forEach(function (x) { if (x.ok) x.sure = true; }); s.ok = true; }
        });
      });
      out.more = out.sums.some(function (s) { return s.v > 0 && !s.ok && !s.bare; }) && out.more;
    }
    return out;
  }

  // ---- 가계부의 계좌와 맞추기 ------------------------------------------------------------
  var NEAR = /^(?:입출금|예적금|투자|페이)$/;
  function near(a, b) { return a === b || (NEAR.test(a) && NEAR.test(b)); }
  function wonOf(acc) { return Math.round(Number(acc.balance) || 0); }
  function keysOf(acc) { return (acc.keys || []).map(function (k) { var p = str(k).split('|'); return { inst: p[0], no: digits(p[1]) }; }).filter(function (k) { return k.no.length >= 3; }); }
  /** 이 계좌일 만한 정도: { s: 점수, by: 'number' 번호가 같음 | 'name' 이름이 같음 | 'only' 그 은행의 하나뿐인 통장 | 'guess' 비슷함 } (아니면 null) */
  function fit(acc, it, ctx) {
    var ks = keysOf(acc), kindSame = acc.kind === it.kind;
    if (!near(acc.kind, it.kind)) return null;
    var weak = !it.inst || it.instBy === 'number' || it.instBy === 'page' || it.instBy === 'guess', instSame = !!it.inst && acc.institution === it.inst;
    if (it.tail && ks.length) {
      // 알림에서 적어 둔 끝자리는 가린 번호에서 나온 것이라 화면의 진짜 끝자리와 다를 수 있어요(KB): 장부와 같은 방법으로 견줘요
      var no = it.number || it.tail, hits = ks.filter(function (k) { return MT.Ledger.sameNo(k.no, no); });
      if (hits.some(function (k) { return !it.inst || k.inst === it.inst; })) return { s: 200, by: 'number' };
      if (weak && hits.some(function (k) { return k.no.length >= 4; })) return { s: 150, by: 'number' };
      if (instSame || !acc.institution) return null; // 같은 은행의 다른 번호
    }
    if (acc.institution && it.inst && !instSame && !weak) return null;
    var S = MT.Capture.similar, s = 0, by = 'guess', gen = GENERIC.test(flat(it.name));
    var sim = it.name ? Math.max(S(acc.name, it.name), S(acc.name, instLabel(it.inst) + ' ' + it.name)) : 0;
    if (sim >= 0.85 && (instSame || !gen)) { s += 60; if (kindSame && (instSame || !acc.institution || !it.inst)) by = 'name'; } else if (sim >= 0.7 && instSame) s += 30;
    if (instSame) s += 25;
    if (instSame && kindSame && ctx.accN(it) === 1 && ctx.itN(it) === 1) { s += 40; if (by === 'guess') by = 'only'; }
    if (it.amount && Math.abs(it.amount) >= 1000 && wonOf(acc) === it.amount) s += 35;
    if (!kindSame) s -= 25;
    return s >= 60 ? { s: s, by: by } : null;
  }
  /**
   * 읽은 계좌들을 가계부의 계좌(accounts)·보유 자산(holdings: 펀드·외화)과 맞춰 무엇을 고치고 새로 넣을지 정해요.
   * 돌려줌: [{ at, to: 'acc'|'hold', kind: 'update'|'create'|'same'|'zero', id, name, seen 화면의 이름, inst, type, tail, before, after, sure, ok, note, late, sum, near: 같은 은행의 아직 안 이어진 계좌 ID }]
   *  sure: 합계까지 맞고 어느 계좌인지도 분명함(바로 넣어도 됨) · ok: 읽음(한 번 보고 넣기) · 둘 다 아니면 확인 필요
   *  opts.taken: 사진을 찍은 때('YYYY-MM-DD HH:MM', 모르면 ''. 장마다 다르면 배열). 그 뒤에 바뀐 잔액이 있으면 덮어쓰지 않게 물어봐요
   */
  function plan(accounts, holdings, parsed, opts) {
    opts = opts || {};
    var accs = (accounts || []).filter(function (a) { return a.kind !== '신용카드' && a.kind !== '체크카드'; }), holds = holdings || [], items = parsed.items || [], used = {};
    var ctx = {
      accN: function (it) { return accs.filter(function (a) { return a.institution === it.inst && a.kind === it.kind; }).length; },
      itN: function (it) { return items.filter(function (x) { return x.inst === it.inst && x.kind === it.kind; }).length; }
    };
    // 점수가 높은 짝부터 하나씩
    var pairs = [], hit = {};
    items.forEach(function (it, i) {
      if (isHold(it)) return;
      accs.forEach(function (a) { var f = fit(a, it, ctx); if (f) pairs.push({ i: i, a: a, s: f.s, by: f.by }); });
    });
    pairs.sort(function (x, y) { return y.s - x.s; });
    pairs.forEach(function (p) {
      if (hit[p.i] || used[p.a.id]) return;
      // 같은 점수로 겨루는 다른 짝이 있으면 어느 쪽인지 몰라요
      var rival = p.by !== 'number' && pairs.some(function (q) { return q !== p && q.s === p.s && ((q.i === p.i && !used[q.a.id]) || (q.a === p.a && !hit[q.i])); });
      hit[p.i] = { acc: p.a, by: rival ? 'guess' : p.by }; used[p.a.id] = 1;
    });
    return items.map(function (it, i) {
      if (isHold(it)) return holdRow(it, i, holds);
      var taken = Object.prototype.toString.call(opts.taken) === '[object Array]' ? opts.taken[(it.page || 1) - 1] : opts.taken;
      var r = { at: i, it: it, to: 'acc', name: it.name, seen: it.name, inst: it.inst, type: it.kind || '입출금', tail: it.tail, after: it.kind === '대출' ? Math.abs(it.amount) : it.amount, sum: !!it.sure, taken: str(taken) };
      if (hit[i]) return bind(r, hit[i].acc, hit[i].by);
      return fresh(r, nearOf(accs, it, Object.keys(used)), holds);
    });
  }
  /** 같은 은행의 비슷한 계좌 가운데 아직 어느 줄과도 안 이어진 것들. used: 이미 이어진 계좌 ID. 서로 번호를 아는데 다르면 다른 통장이에요 */
  function nearOf(accounts, it, used) {
    return (accounts || []).filter(function (a) { return !/카드$/.test(a.kind) && used.indexOf(a.id) < 0 && it.inst && a.institution === it.inst && near(a.kind, it.kind) && !(it.tail && keysOf(a).length); });
  }
  function isHold(it) { return it.kind === '펀드' || it.kind === '외화'; }
  /** 계좌에 적어 둘 끝자리 '우리|6789'(문자에서 다르게 읽히는 은행은 둘). 은행이나 번호를 모르면 '' */
  function keyFor(inst, it) {
    var ks = inst && it.tail ? MT.Ledger.noKeys(inst, it.number || it.tail) : [];
    return ks.length > 1 ? ks : ks[0] || '';
  }
  /** 이 줄을 가계부의 계좌에 이어요. by: 'number'|'name'|'only'|'guess'|'user'(직접 고름) */
  function bind(r, acc, by) {
    var it = r.it;
    r.id = acc.id; r.name = acc.name || acc.institution || acc.kind; r.type = acc.kind; r.inst = acc.institution || it.inst; r.by = by;
    r.before = wonOf(acc); r.late = ''; r.near = []; r.note = it.note || '';
    // 번호를 아직 모르는 계좌면 번호를 적어 둬요(다음 캡처와 알림이 바로 이어지게)
    r.key = !keysOf(acc).length && (!acc.institution || acc.institution === it.inst) ? keyFor(it.inst, it) : '';
    r.kind = r.before === r.after ? 'same' : 'update';
    if (r.kind === 'same') { r.sure = r.ok = true; return r; }
    r.ok = !!it.ok && by !== 'guess';
    r.sure = !!it.sure && (by === 'number' || by === 'name' || by === 'user');
    if (by === 'guess') r.note = r.note || '‘' + r.name + '’ 계좌로 짐작했어요. 다른 계좌면 바꿔 주세요.';
    // 사진보다 나중에 바뀐 잔액이 있으면(그 뒤에 온 알림) 옛 잔액으로 덮지 않게 물어봐요
    if (r.taken && acc.balanceAt && acc.balanceAt > r.taken) { r.sure = r.ok = false; r.late = acc.balanceAt; r.note = '사진을 찍은 뒤에 잔액이 바뀌었어요. 사진의 금액이 지금 잔액이면 넣어 주세요.'; }
    return r;
  }
  /** 새 계좌로 넣는 줄. same: 같은 은행의 아직 안 이어진 계좌들(이미 있는 통장을 또 만들면 돈이 두 번 세져요) */
  function fresh(r, same, holds) {
    var it = r.it, firm = /증권/.test(it.inst) ? MT.Capture.norm(it.inst) : '';
    r.id = ''; r.by = ''; r.before = undefined; r.late = ''; r.sure = false; r.note = it.note || '';
    r.name = newName(it); r.inst = it.inst; r.type = it.kind || '입출금';
    r.near = (same || []).map(function (a) { return a.id; });
    r.key = keyFor(it.inst, it);
    r.kind = it.amount === 0 ? 'zero' : 'create'; r.ok = !!it.ok && r.kind === 'create';
    if (r.kind === 'zero') return r;
    function ask(note) { r.ok = false; r.note = r.note || note; }
    if (!it.inst && it.kind !== '대출') ask('어느 은행인지 화면에 안 나와요. 은행을 골라 주세요.'); // 은행을 알아야 앞으로 오는 알림이 이 계좌로 이어져요
    else if (r.near.length) ask('이미 있는 ‘' + (same[0].name || same[0].institution) + '’' + (same.length > 1 ? ' 같은' : '') + ' 계좌와 같은 통장인지 봐 주세요. 같으면 그 계좌를 골라 주세요.');
    else if (it.instBy === 'guess') ask('은행은 같은 화면의 다른 계좌를 보고 ‘' + instLabel(it.inst) + '’으로 짐작했어요. 맞는지 봐 주세요.');
    else if (firm && (holds || []).some(function (h) { return MT.Capture.norm(h.group).indexOf(firm) >= 0 || (h.group && firm.indexOf(MT.Capture.norm(h.group)) >= 0); })) ask('이 증권사의 보유 종목이 이미 들어 있어요. 그 종목이나 예수금까지 더한 금액이면 넣지 마세요(두 번 세져요).');
    return r;
  }
  function newName(it) {
    var n = it.name, lab = instLabel(it.inst);
    if (!n) return (lab + (it.tail ? ' ' + it.tail : '')).trim() || it.kind;
    if (lab && GENERIC.test(flat(n))) return lab + ' ' + n;
    return n;
  }
  function holdRow(it, i, holds) {
    var fx = it.kind === '외화', N = MT.Capture.norm, group = instLabel(it.inst) || (fx ? '외화 통장' : '펀드'), best = null, bs = 0;
    holds.forEach(function (h) {
      var s = 0;
      if (fx) s = h.type === '외화' && h.code === it.cur && (N(h.group) === N(group) || (it.inst && N(h.group).indexOf(N(it.inst)) >= 0)) ? 1 : 0;
      else if (h.type === '펀드' || h.type === '기타') { s = MT.Capture.similar(h.name, it.name); if (s < 0.85) s = 0; }
      if (s > bs) { bs = s; best = h; }
    });
    var r = { at: i, it: it, to: 'hold', name: it.name || (fx ? '외화 통장' : '펀드'), seen: it.name, inst: it.inst, group: group, type: it.kind, tail: '', cur: it.cur, after: it.amount, cost: it.cost || 0, sure: false, ok: !!it.ok && it.amount > 0, note: it.note || '', sum: !!it.sure, near: [] };
    if (best) {
      r.id = best.id; r.name = best.name; r.type = best.type; r.before = fx ? Number(best.qty) || 0 : Math.round(best.price > 0 ? best.price : best.cost); r.was = { value: best.price > 0 ? best.price : '', cost: best.cost, qty: best.qty };
      r.kind = r.before === r.after && !(!fx && it.cost > 0 && it.cost !== best.cost) ? 'same' : 'update';
      if (r.kind === 'same') r.sure = r.ok = true;
      return r;
    }
    r.id = '';
    r.kind = it.amount > 0 ? 'create' : 'zero';
    return r;
  }
  /** 저장할 값. 화면에서 고친 칸(after·name·inst·type)까지 담아요 */
  function saveOf(r) {
    if (r.to === 'hold') {
      if (r.cur && r.cur !== 'KRW') return r.id ? { id: r.id, qty: r.after } : { group: r.group, type: '외화', code: r.cur, name: '', qty: r.after, cost: 0 };
      var h = r.id ? { id: r.id, value: r.after } : { group: r.group, type: '펀드', name: r.name, value: r.after, cost: r.cost || 0 };
      if (r.id && r.cost > 0) h.cost = r.cost;
      return h;
    }
    var a = r.id ? { id: r.id, balance: r.after } : { name: str(r.name).trim(), kind: r.type, institution: r.inst || '', balance: r.after };
    if (r.id && r.key) a.key = r.key;
    else if (!r.id && keyFor(r.inst, r.it)) a.key = keyFor(r.inst, r.it); // 은행을 화면에서 고쳤으면 그 은행으로
    if (r.taken) a.at = r.taken;
    return a;
  }

  // ---- 긴 사진 -------------------------------------------------------------------------
  /** 스크롤 캡처처럼 긴 사진을 겹치게 잘라 읽은 조각들을 한 장으로: 앞 조각의 끝과 다음 조각의 처음에 똑같이 나온 줄들을 찾아 거기서 이어요 */
  function join(pieces) {
    var out = [], SEEK = 30;
    (pieces || []).forEach(function (p) {
      var ls = str(p).split('\n').map(function (l) { return l.trim(); }).filter(String), best = 0, cut = null, i, j, n, w;
      for (i = Math.max(0, out.length - SEEK); i < out.length; i++) for (j = 0; j < Math.min(SEEK, ls.length); j++) {
        for (n = 0, w = 0; i + n < out.length && j + n < ls.length && flat(out[i + n]) === flat(ls[j + n]); n++) w += Math.min(12, flat(ls[j + n]).length);
        if (w > best) { best = w; cut = [i, j]; }
      }
      out = best >= 10 ? out.slice(0, cut[0]).concat(ls.slice(cut[1])) : out.concat(ls);
    });
    return out.join('\n');
  }

  MT.Balances = { GAP: 0.5, read: read, listAt: listAt, parse: parse, plan: plan, bind: bind, fresh: fresh, nearOf: nearOf, saveOf: saveOf, join: join, instIn: instIn, instLabel: instLabel, tailHit: tailHit, scan: scan, tokens: function (t) { return tokensOf(linesOf(t)); }, PART_LINE: PART };
})(MT);

;
/*
 * 실시간 가계부 — 캡처 갈라 주기
 * 어느 단추로 넣은 사진이든 한 장씩 보고 무슨 화면인지 정해요: 보유 종목(hold) · 통장 잔액(bal) · 이용내역(tx).
 * 세 해석기(MT.Capture · MT.Balances · MT.Importer)에 모두 읽혀 보고, 화면에 적힌 말까지 보아 가장 맞는 쪽으로 보내요.
 * 통장 한 개의 화면처럼 잔액과 거래가 함께 있으면 둘 다 알려 줘요.
 * 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  function str(v) { return v == null ? '' : String(v); }
  // 보유 종목 화면에 나오는 말
  var HOLD_WORD = /보유\s*(?:수량|종목|주식|잔고|코인|자산)|평가\s*(?:금액|손익)|수익률|매[입수]\s*(?:금액|단가|평균|평단|가(?![가-힣]))|평균\s*단가|평단|잔고\s*수량|체결\s*잔고/;
  var SHARES = /(?:^|[^\d,.])\d[\d,]*(?:\.\d+)?\s*(?:주|shares?)(?![가-힣A-Za-z])/i;
  // 증권 앱에만 나오는 말. 세 가지 넘게 나오면 종목 이름이 하나도 안 읽혔어도 증권 화면이에요(잔액 화면으로 보면 '총 매입'·'평가' 금액이 통장이 돼요)
  var BROKER = /국내\s*잔고|해외\s*잔고|미체결|주문\s*가능|추정\s*(?:자산|예수금)|실현\s*손익|평가\s*손익|총\s*(?:매입|손익|평가)|종목\s*명|현금\s*잔고|신용\s*(?:잔고|구분)|잔고\s*상세|매도\s*가능|관심\s*종목|현재가/g;
  // 코인 시세 목록('SUN/KRW 23.5'): 거래 날짜처럼 생긴 숫자가 많지만 거래가 아니에요
  var PAIR = /[A-Z0-9]{2,10}\s*\/\s*(?:KRW|USDT|BTC)(?![A-Z])/g;
  // 이용내역 화면에 나오는 말
  var TX_WORD = /일시불|할부|승인|이용\s*(?:금액|내역|일자|가맹점)|결제\s*(?:내역|일시)|가맹점|거래\s*일시/;
  // 주식·코인을 사고판 화면에만 나오는 말. 가게 이름이 종목 이름과 똑같은 때가 많아서('쿠팡 12,000원 · 12.20') 이 말이 없으면 이용내역으로 봐요
  var DEALT = /(?:^|[^가-힣])(?:매수|매도|구매|판매|체결|주문|미체결|정정|배당|청약|입고|출고|수량|단가|[시지]정?장?가)(?![가-힣]*(?:카드|페이))|보유|\d\s*주(?![가-힣A-Za-z])|\b(?:buy|sell|bought|sold|orders?|filled|shares?|dividends?|watchlist)\b/i;
  // 이 가계부의 화면을 찍은 사진(순자산·통장 잔고가 다 보여서 은행 화면처럼 읽혀요)
  function ours(t) {
    return (/[실심]시간\s*가계부/.test(t) && /순자산|통장\s*잔고|나갈\s*돈|받은\s*알림|이용내역\s*넣기|내역\s*요약|금액\s*검색|자산\s*구성/.test(t)) ||
      /순자산\s*&\s*통장|현금\s*흐름\s*&\s*나갈|캡처로\s*(?:이용내역|자산)\s*넣기|고정\s*지출\s*[ㆍ·]\s*구독|누적\s*지출\s*페이스|실시간\s*시세\s*새로고침|(?:^|\s)홈\s+내역\s+자산\s+연결(?=\s|$)/.test(t);
  }
  /** 틀림없는 은행 계좌: 상품 이름과 은행을 알아봤고 증권사가 아닌 것 */
  function solid(it) { return !!it.ok && known(it); }
  function known(it) { return !!it.strong && !!it.inst && !/증권/.test(it.inst) && /^(?:입출금|예적금|대출)$/.test(it.kind) && it.instBy !== 'guess'; }

  /**
   * 사진 한 장의 글을 세 가지로 읽어 보기.
   * opts: { names: 종목 이름 목록, now, place: 자리까지 읽은 사진이면 MT.Eye.see 의 답(앱에서만) }
   * 돌려줌: { cap: 보유 종목으로 읽은 것, held 종목 수, good 그중 읽힌 것, cash 예수금이 보임, words 종목 화면의 말이 있음, trades 체결·주문 내역, quotes 시세 목록, broker 증권 앱의 화면,
   *   txs 날짜 있는 거래 수, loose 날짜 모르는 거래 수, card 이용내역 화면의 말이 있음, bal 계좌 수, solid 틀림없는 은행 계좌 수, one 계좌가 하나뿐이고 어느 계좌인지 앎(금액은 흐릴 수 있음), own 우리 화면, empty 글 없음, dealt 사고판 화면의 말이 있음, place }
   */
  function look(text, opts) {
    var o = opts || {}, t = str(text), r = { cap: null, held: 0, good: 0, cash: false, words: false, trades: false, quotes: false, broker: false, dealt: false, txs: 0, loose: 0, card: false, bal: 0, solid: 0, one: false, own: false, empty: !t.trim(), place: o.place || null };
    if (r.empty) return r;
    if (ours(t)) { r.own = true; return r; }
    r.cap = MT.Capture.parse([t], { names: o.names });
    r.trades = r.cap.trades > 0;
    r.cap.accounts.forEach(function (a) {
      r.held += a.items.length;
      r.good += a.items.filter(function (x) { return x.sure || x.ok; }).length;
      if (a.cash !== null && a.cash !== undefined) r.cash = true;
    });
    r.words = HOLD_WORD.test(t) || SHARES.test(t);
    r.quotes = (t.match(PAIR) || []).length > 1;
    var said = {};
    (t.match(BROKER) || []).forEach(function (w) { said[w.replace(/\s+/g, '')] = 1; });
    r.broker = Object.keys(said).length > 2;
    r.card = TX_WORD.test(t);
    r.dealt = DEALT.test(t) || r.broker || r.words;
    try {
      var tb = MT.Importer.parseTable(t, { now: o.now || new Date(), kind: 'bank' }), dropped = tb.dropped || [];
      r.txs = tb.rows.length + dropped.filter(function (d) { return d.date && d.reason !== 'future'; }).length;
      r.loose = dropped.filter(function (d) { return d.reason === 'nodate'; }).length;
    } catch (e) { r.txs = r.loose = 0; }
    var b = MT.Balances.read(t);
    r.bal = b.items.length + b.skipped.length + b.hidden;
    r.solid = b.items.filter(solid).length;
    r.one = b.items.length === 1 && known(b.items[0]);
    return r;
  }

  /** 카드·은행의 이용내역이 분명한지(사고판 화면의 말은 하나도 없이 날짜 있는 거래나 카드 말이 있음) */
  function spent(r) { return !r.dealt && !!(r.txs || r.card); }
  /** 자리까지 읽은 사진(앱 안에서 읽음)에서 정해지는 갈래 */
  function placed(r) {
    var k = r.place.kind;
    return k === 'hold' || /^(?:maybe|other|trades|sold|quotes)$/.test(k) && !spent(r) ? 'hold' : '';
  }

  /**
   * 한 장이 어떤 화면인지. prefer: 어느 단추로 넣었는지('hold' 자산 탭 · 'tx' 이용내역 넣기). 통장 하나의 화면처럼 둘 다 맞을 때만 봐요.
   * 돌려줌: { kind: 'hold'|'bal'|'tx'|'', also: 함께 들어 있는 것, weak: 이 장만 봐서는 애매함 }
   */
  function judge(r, prefer) {
    function is(kind, also, weak) { return { kind: kind, also: also || '', weak: !!weak }; }
    if (r.empty || r.own) return is('');
    if (r.place) { var by = placed(r); if (by) return is(by, by === 'hold' && r.solid ? 'bal' : ''); }
    if (r.trades && !spent(r)) return is('hold');                                                  // 체결·주문 내역: 종목 쪽에서 까닭을 알려 줘요(쓴 돈으로 넣으면 안 돼요)
    if (r.good || r.quotes || (r.held && r.words)) return is('hold', r.solid ? 'bal' : '');
    if (r.txs) {
      if (r.solid === 1 || r.one) return prefer === 'hold' ? is('bal', 'tx') : is('tx', 'bal'); // 통장 하나의 화면: 위에 잔액, 아래에 거래 목록
      return r.solid > r.txs ? is('bal') : is('tx');
    }
    if (r.solid) return is('bal');
    if (r.card && spent(r) && (r.loose || r.bal || r.held || r.place)) return is('tx', '', true); // 결제 한 건의 자세한 화면, 날짜를 못 읽은 청구서 …
    if (r.held || r.cash || r.broker) return is('hold');
    if (r.card && (r.loose || r.bal)) return is('tx', '', true);
    if (r.bal) return is('bal', '', true);
    return r.loose > 1 ? is('tx', '', true) : is('');
  }

  /** 여러 장: 한 장씩 정한 뒤, 애매한 장과 아무것도 못 찾은 장은 같이 넣은 장들을 따라가요(목록을 내려 가며 찍은 다음 장에는 제목이나 날짜가 없기 쉬워요) */
  function sort(looks, prefer) {
    var out = looks.map(function (r) { return judge(r, prefer); }), n = { hold: 0, bal: 0, tx: 0 };
    out.forEach(function (j) { if (j.kind && !j.weak) n[j.kind]++; });
    var kinds = ['hold', 'bal', 'tx'].filter(function (k) { return n[k]; });
    out.forEach(function (j, i) {
      var r = looks[i];
      if (r.empty || r.own || (j.kind && !j.weak)) return;
      if (n.tx && r.loose && !r.held) j.kind = 'tx';
      else if (!j.kind && kinds.length === 1) { j.kind = kinds[0]; j.lost = true; } // lost: 읽힌 것은 없지만 다음 장일 수 있어 같이 넘겨요
    });
    return out;
  }

  MT.Shots = { look: look, judge: judge, sort: sort, solid: solid };
})(MT);

;
/*
 * 실시간 가계부 — 고정지출·구독 모아보기
 * 매달 비슷한 날 비슷한 금액으로 나가는 지출(구독·통신요금·보험·관리비·월세 등)을 거래에서 찾아 묶습니다.
 *  - 구독으로 분류됐거나 이름에 '자동납부·통신요금·보험·관리비' 같은 낱말이 있는 지출은 한 번만 나와도 '매달 나가는 것 같아요'로,
 *  - 두 달 넘게 비슷한 날·금액으로 나간 지출은 '확인됨(sure)'으로 보여요.
 *  - 택시·카페처럼 한 달에 여러 번 쓰는 가게는 빼요.
 *  - 저장해 두는 목록이 아니라 볼 때마다 거래에서 다시 찾아요. 금액은 가장 최근에 나간 금액이고, 새 구독은 기록되면 들어오고 끊긴 것은 빠져요.
 * 카드값·적금 자동이체처럼 내 돈이 자리만 옮기는 것은 '통장과 카드값'(bills.js)이 맡고, 여기는 쓰는 돈만 봐요.
 * 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  var ALWAYS = { '구독': 1 };                                   // 한 번만 나와도 매달 나가는 것으로 보는 분류
  var BILLS = { '주거·통신': 1, '세금·보험': 1, '구독': 1 };   // 요금·구독으로 보는 분류(두 달이면 확인됨, 금액이 달마다 달라도 같은 것으로 묶음)
  var DAILY = { '식비': 1, '카페·간식': 1, '마트·편의점': 1 }; // 밥집·장보기는 석 달 겹쳐도 단골 가게일 뿐이에요(이름에 ‘정기구독’ 같은 낱말이 있으면 찾아요)
  // 이름에 이런 낱말이 있으면 매달 나가는 돈일 가능성이 커요
  var WORDS = /자동\s?납부|자동\s?이체|자동\s?결제|정기\s?결제|정기\s?구독|구독료|통신\s?요금|통신비|보험|관리비|월세|임대료|렌탈|멤버십|회비|도시\s?가스|전기\s?요금|수도\s?요금|인터넷\s?요금|후원|학원|수강료|교육비/;
  var ACTIVE_DAYS = 45;   // 마지막으로 나간 지 이만큼 지나면 끊긴 것으로 보고 목록에서 빼요
  var LATE_DAYS = 5;      // 늘 나가던 날에서 이만큼 지나도 안 나가면 '이번 달은 아직'
  var GONE_DAYS = 90;     // 캡처로만 넣는 카드: 내역을 안 넣어 알 수 없을 때도 이만큼 지나면 목록에서 빼요
  var NOTI_DAYS = 30;     // 최근 이만큼 안에 결제 알림이 온 카드는 알림으로 채워지는 카드로 봐요

  function str(v) { return v == null ? '' : String(v); }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function day10(d) { return str(d).slice(0, 10); }
  function lastDay(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
  function ymd(y, m, d) { return y + '-' + pad(m) + '-' + pad(Math.min(d, lastDay(y, m))); }
  function addMonth(ym, k) { var t = (+ym.slice(0, 4)) * 12 + (+ym.slice(5, 7) - 1) + k; return Math.floor(t / 12) + '-' + pad(t % 12 + 1); }
  function dayDiff(a, b) { return Math.round((Date.UTC(+b.slice(0, 4), +b.slice(5, 7) - 1, +b.slice(8, 10)) - Date.UTC(+a.slice(0, 4), +a.slice(5, 7) - 1, +a.slice(8, 10))) / 86400000); }
  /** 날짜(1~31)들이 달력에서 얼마나 퍼져 있는지(월말 → 월초로 넘어가는 것도 가까운 것으로) */
  function spread(days) {
    if (days.length < 2) return 0;
    var s = days.slice().sort(function (a, b) { return a - b; }), gap = s[0] + 31 - s[s.length - 1], i;
    for (i = 1; i < s.length; i++) gap = Math.max(gap, s[i] - s[i - 1]);
    return 31 - gap;
  }
  function median(list) { var s = list.slice().sort(function (a, b) { return a - b; }); return s[Math.floor((s.length - 1) / 2)]; }
  /** 늘 나가는 날: 날짜들의 가운데. 월말에서 월초로 넘어간 것(30일과 3일)은 이어서 세요 */
  function midDay(days) {
    var s = days.slice().sort(function (a, b) { return a - b; }), cut = 0, gap = s[0] + 31 - s[s.length - 1], i, m;
    for (i = 1; i < s.length; i++) if (s[i] - s[i - 1] > gap) { gap = s[i] - s[i - 1]; cut = i; }
    m = median(s.slice(cut).concat(s.slice(0, cut).map(function (d) { return d + 31; })));
    return m > 31 ? m - 31 : m;
  }

  // 여러 가게에 두루 붙는 낱말은 묶는 열쇠로 쓰지 않아요(서로 다른 보험·멤버십이 하나로 합쳐지지 않게)
  var GENERIC = /^(멤버십|정기결제|인터넷|휴대폰|세탁|이사|(?:손해|생명|화재|해상|해상화재|자동차|실손)?보험|손보|생보|통신비|런드리|브로드밴드)$/;
  // 같은 서비스를 한글·영문으로 달리 적은 사전 낱말은 한 열쇠로(알림에는 '넷플릭스', 캡처에는 'Netflix.com'으로 찍혀도 한 줄)
  var SAME = { netflix: '넷플릭스', youtube: '유튜브', icloud: '아이클라우드', spotify: '스포티파이', disney: '디즈니', tving: '티빙', wavve: '웨이브', watcha: '왓챠', notion: '노션', adobe: '어도비', chatgpt: 'openai', claude: 'anthropic' };
  /**
   * 같은 가게끼리 묶는 열쇠와 이름. 캡처로 넣은 카드 내역은 이름이 달마다 조금씩 다르게 읽혀서,
   * 사전에 있는 낱말(넷플릭스·통신요금 등)이 들어 있으면 그 낱말로 묶고 이름도 그 낱말로 보여 줘요.
   */
  var known = {}, knownN = 0;
  function keyOf(t) {
    var id = (t.source === '붙여넣기' ? 'p|' : 'n|') + str(t.merchant);
    if (known[id]) return known[id];
    if (++knownN > 5000) { known = {}; knownN = 0; }
    return (known[id] = keyNew(t));
  }
  function keyNew(t) {
    var name = (MT.alias ? MT.alias(t.merchant) : str(t.merchant)).trim();
    var rule = MT.dictRule ? MT.dictRule(name) : null, kw = rule ? MT.squash(rule.keyword) : '';
    var okLen = /[가-힣]/.test(kw) ? kw.length >= 2 : kw.length >= 3;
    if (rule && BILLS[rule.category] && okLen && !GENERIC.test(rule.keyword) && (t.source === '붙여넣기' || ALWAYS[rule.category])) {
      // 사전에 더 긴 온전한 이름이 있으면 그것으로('클플러스' → '피클플러스'): 묶는 열쇠도 보여 줄 이름도.
      // 캡처에서 첫 글자가 잘못 읽힌 달('디클플러스')과 제대로 읽힌 달('피클플러스')이 한 줄로 이어져요
      var label = rule.keyword;
      (MT.DEFAULT_RULES || []).forEach(function (r) {
        var k2 = MT.squash(r.keyword);
        if (r.category === rule.category && k2.length > MT.squash(label).length && k2.indexOf(kw) >= 0) label = r.keyword;
      });
      var canon = MT.squash(label);
      return { key: 'k:' + (SAME[canon] || canon), label: t.source === '붙여넣기' ? label : '' };
    }
    // 끝에 붙은 지점 번호('_0', '_3')와 띄어쓰기·기호는 빼고 묶어요
    var sq = MT.squash(name).replace(/[_\-]\d{1,3}$/, '').replace(/[^0-9a-z가-힣&+]/g, '');
    return { key: 'm:' + sq, label: '' };
  }
  /** 목록에 보여 줄 이름: 앞에 붙은 '자동결제_0'·'정기결제' 같은 꼬리표와 '주식회사'는 떼요(줄이 길면 정작 가게 이름이 잘려 보여서) */
  function tidy(name) {
    var s = str(name).replace(/^(?:자동\s?결제|정기\s?결제|자동\s?납부|자동\s?이체)(?:[_\-]\d{1,3})?[\s_\-:·]+/, '').replace(/\(주\)|㈜|주식회사/g, ' ').replace(/\s+/g, ' ').trim();
    return s.length >= 2 ? s : str(name).trim();
  }
  function fixedLike(t) {
    return !!ALWAYS[t.category] || WORDS.test(str(t.merchant)) || WORDS.test(str(t.memo));
  }

  /**
   * 알림이 안 와서 캡처·붙여넣기로만 채우는 카드는 넣은 내역이 닿는 날까지만 알 수 있어요.
   * 돌려줌: { 계좌ID: 넣은 내역 가운데 가장 늦은 사용일 } — 최근 한 달 안에 결제 알림이 온 카드는 빠져요
   */
  function cover(txs, today) {
    var upto = {}, noti = {};
    (txs || []).forEach(function (t) {
      if (!t || !t.accountId) return;
      var d = day10(t.date);
      if (d > today) return;
      if (t.source === '붙여넣기') { if (d > (upto[t.accountId] || '')) upto[t.accountId] = d; }
      else if (t.source === '휴대폰' && t.category !== '카드대금' && dayDiff(d, today) <= NOTI_DAYS) noti[t.accountId] = 1;
    });
    Object.keys(noti).forEach(function (id) { delete upto[id]; });
    return upto;
  }

  /**
   * 구독료가 크게 바뀌면 금액으로 가른 묶음이 둘로 나뉘어요(5,900원 → 7,900원).
   * 같은 달에 함께 나간 적이 없는 묶음끼리는 한 구독의 값이 바뀐 것으로 보고 다시 이어요(금액이 가까운 것부터).
   * 같은 달에 함께 나간 묶음은 요금제가 둘인 것이라 그대로 둬요.
   */
  function rejoin(series) {
    var list = series.map(function (txs) {
      var months = {};
      txs.forEach(function (t) { months[str(t.date).slice(0, 7)] = 1; });
      return { txs: txs, months: months, mid: median(txs.map(function (t) { return Number(t.amount); })) };
    });
    function apart(a, b) { for (var k in a.months) if (b.months[k]) return false; return true; }
    for (;;) {
      var best = null, i, j, r;
      for (i = 0; i < list.length; i++) for (j = i + 1; j < list.length; j++) {
        if (!apart(list[i], list[j])) continue;
        r = Math.max(list[i].mid, list[j].mid) / Math.min(list[i].mid, list[j].mid);
        if (!best || r < best.r) best = { i: i, j: j, r: r };
      }
      if (!best) break;
      var a = list[best.i], b = list[best.j], k;
      a.txs = a.txs.concat(b.txs);
      for (k in b.months) a.months[k] = 1;
      a.mid = median(a.txs.map(function (t) { return Number(t.amount); }));
      list.splice(best.j, 1);
    }
    return list.map(function (x) { return x.txs; });
  }

  /**
   * 거래에서 고정지출·구독을 찾아요. opts.hide: 사용자가 목록에서 뺀 열쇠들
   * 돌려줌: { items, total(매달 합계), left(이번 달에 아직 안 나간 합계), leftCount, hidden(뺀 것 수) }
   *  items: { key, name, category, amount(가장 최근), day(늘 나가는 날), last(마지막 날짜), count(나간 달 수), sure, varies(금액이 달마다 다름),
   *           changed: { from, to }(구독료가 바뀜) | null, paid(이번 달에 나감), next(다음 예정일), days(오늘부터 며칠), late(나갈 날이 지났는데 기록이 없음),
   *           wait(캡처로만 넣는 카드인데 넣은 내역이 나갈 날까지 안 닿아 아직 모름), upto(그 카드에 넣은 마지막 사용일), via(카드·통장 이름), acc(그 계좌 ID), txs: [{ id, date, amount }] }
   */
  function find(state, today, opts) {
    opts = opts || {};
    var hide = {}, groups = {}, order = [], hidden = 0;
    (opts.hide || []).forEach(function (k) { hide[k] = 1; });
    var ym = today.slice(0, 7), cov = cover(state.txs, today), has = {}, backs = {};
    (state.txs || []).forEach(function (t) {
      if (!t) return;
      if (t.accountId) has[t.accountId + '|' + str(t.date).slice(0, 7)] = 1;
      if (t.dir === 'in' && BILLS[t.category] && !MT.Ledger.isOut(t) && str(t.merchant).trim()) { var b = keyOf(t).key; (backs[b] || (backs[b] = [])).push(t); }
    });
    (state.txs || []).forEach(function (t) {
      if (!t || t.dir !== 'out' || t.type === '이체' || MT.Ledger.isOut(t) || !(Number(t.amount) > 0) || !str(t.merchant).trim()) return;
      if (day10(t.date) > today) return;
      var k = keyOf(t);
      if (k.key.length < 4) return;
      var g = groups[k.key];
      if (!g) { g = groups[k.key] = { key: k.key, txs: [] }; order.push(k.key); }
      g.txs.push(t);
    });
    var items = [];
    order.forEach(function (key) {
      var g = groups[key], series;
      // 결제하고 바로 돌려받은 것은 나간 돈이 아니에요
      (backs[key] || []).forEach(function (b) {
        var hit = null;
        g.txs.forEach(function (t) { if (Math.round(t.amount) === Math.round(b.amount) && t.date <= b.date && dayDiff(day10(t.date), day10(b.date)) <= 31 && (!hit || t.date > hit.date)) hit = t; });
        if (hit) g.txs = g.txs.filter(function (t) { return t !== hit; });
      });
      if (!g.txs.length) return;
      series = [g.txs];
      // 같은 곳에서 요금제가 다른 결제가 둘이면(예: 2,900원과 14,900원) 금액으로 갈라요. 관리비·전기요금처럼 달마다 다른 요금은 가르지 않아요
      var variable = g.txs.some(function (t) { return !!BILLS[t.category] && !ALWAYS[t.category]; });
      if (!variable) {
        var sorted = g.txs.slice().sort(function (a, b) { return a.amount - b.amount; }), cur = [];
        series = [];
        sorted.forEach(function (t) {
          if (cur.length && t.amount > cur[0].amount * 1.25) { series.push(cur); cur = []; }
          cur.push(t);
        });
        if (cur.length) series.push(cur);
        if (series.length > 1 && g.txs.some(function (t) { return !!ALWAYS[t.category]; })) series = rejoin(series);
      }
      series.forEach(function (txs, si) {
        var it = judge(txs, today, ym, cov, has);
        if (!it) return;
        it.key = key + (series.length > 1 ? '#' + Math.round(median(txs.map(function (t) { return t.amount; })) / 100) : '');
        if (hide[it.key]) { hidden++; return; }
        // 가장 최근 결제가 캡처로 읽은 것이면 이름이 지저분할 수 있어 사전의 깔끔한 이름으로
        var lastTx = txs[0];
        txs.forEach(function (t) { if (t.date >= lastTx.date) lastTx = t; });
        var label = keyOf(lastTx).label;
        if (label) it.name = label;
        items.push(it);
      });
    });
    items.sort(function (a, b) { return a.day - b.day || b.amount - a.amount; });
    var total = 0, left = 0, leftCount = 0;
    items.forEach(function (x) {
      // 한 번만 나간 보험·요금은 매달 나가는지 아직 몰라요: 목록에만 두고 합계에는 넣지 않아요. 두 달에 한 번 나가는 것은 절반만 세요
      x.counted = x.sure || !!ALWAYS[x.category];
      if (!x.counted) return;
      total += Math.round(x.amount / x.every);
      if (!x.paid && !x.rest && !x.late && !x.wait) { left += Math.max(0, x.amount - x.part); leftCount++; }
    });
    return { items: items, total: total, left: left, leftCount: leftCount, hidden: hidden };
  }

  /** 한 묶음이 매달 나가는 돈인지 보고, 맞으면 정리해서 돌려줘요(아니면 null) */
  function judge(txs, today, ym, cov, has) {
    txs = txs.slice().sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    var byMonth = {}, months = [], maxPer = 0;
    // 30일에 나가는 것이 쉬는 날이나 짧은 2월 때문에 다음 달 3일에 찍히기도 해요: 그것은 앞 달 몫이에요(1일에 나가는 것이 월말에 먼저 찍힌 것은 다음 달 몫)
    var dom = txs.map(function (t) { return +str(t.date).slice(8, 10); }), mid = spread(dom) <= 9 ? midDay(dom) : 0;
    txs.forEach(function (t) {
      var m = str(t.date).slice(0, 7), d = +str(t.date).slice(8, 10);
      if (mid && Math.abs(d - mid) > 15) m = addMonth(m, d < mid ? -1 : 1);
      if (!byMonth[m]) { byMonth[m] = []; months.push(m); }
      byMonth[m].push(t);
      if (byMonth[m].length > maxPer) maxPer = byMonth[m].length;
    });
    var last = txs[txs.length - 1], likely = txs.some(fixedLike), billish = txs.some(function (t) { return !!BILLS[t.category]; });
    // 같은 회사에 매달 두 건 넘게 내는 보험·요금(전화 두 회선, 보험 세 개)은 한 달치를 더해서 한 줄로 봐요
    var each = byMonth[months[0]].length, lastM = months[months.length - 1], nLast = byMonth[lastM].length;
    var bundle = each >= 2 && months.length >= 2 && billish && !txs.some(function (t) { return !!ALWAYS[t.category]; }) && nLast <= each &&
      months.slice(0, -1).every(function (m) { return byMonth[m].length === each; }) && (nLast === each || lastM >= ym);
    if (maxPer > 2 && !bundle) return null;                       // 한 달에 여러 번 쓰는 가게는 고정지출이 아니에요
    // 두 달·석 달에 한 번 나가는 요금(수도요금 등). 건너뛴 달에도 그 카드·통장의 다른 기록이 있어야 해요(안 넣은 달과 안 나간 달을 헷갈리지 않게)
    var step = 1;
    if (billish && months.length >= 2) {
      var at = months.map(function (m) { return +m.slice(0, 4) * 12 + +m.slice(5, 7) - 1; }), g0 = at[1] - at[0], k;
      if (g0 >= 2 && g0 <= 3 && at.every(function (x, i) { return !i || x - at[i - 1] === g0; })) {
        step = g0;
        for (k = 1; k < at[at.length - 1] - at[0]; k++) if (!(has || {})[last.accountId + '|' + addMonth(months[0], k)]) step = 1;
      }
    }
    // 캡처로만 넣는 카드는 넣은 내역이 닿는 날(seen)까지만 알 수 있어요. 그 뒤는 끊긴 것도 안 나간 것도 아니고 '아직 모르는' 것
    var upto = (cov && cov[last.accountId]) || '', seen = upto && upto < today ? upto : today;
    if (dayDiff(day10(last.date), seen) > ACTIVE_DAYS + 31 * (step - 1)) return null; // 끊긴 것
    if (dayDiff(day10(last.date), today) > GONE_DAYS + 31 * (step - 1)) return null;  // 내역을 오래 안 넣어 알 수 없는 것
    var firsts = months.map(function (m) { return byMonth[m][0]; });
    var days = firsts.map(function (t) { return +str(t.date).slice(8, 10); });
    var amts = bundle ? months.map(function (m) { return byMonth[m].reduce(function (s, t) { return s + Math.round(Number(t.amount)); }, 0); }) : firsts.map(function (t) { return Math.round(Number(t.amount)); });
    var part = bundle && nLast < each ? amts.pop() : 0; // 이번 달에 아직 몇 건만 나간 묶음
    var lo = Math.min.apply(null, amts), hi = Math.max.apply(null, amts), sp = spread(days);
    var sure = false;
    if (months.length >= 2) {
      // 구독·요금으로 보이는 것은 두 달이면 충분하고, 그 밖의 가게는 석 달 내리 같은 금액·같은 무렵이어야 해요(우연히 겹친 단골 가게를 거르려고)
      if (likely || billish) sure = sp <= 9 && (billish || hi <= lo * 1.3);
      else sure = months.length >= 3 && sp <= 4 && hi <= lo * 1.05 && maxPer === 1 && !txs.every(function (t) { return !!DAILY[t.category]; });
    }
    if (!sure && !(likely && months.length === 1 && txs.length <= 2)) return null;
    var day = midDay(days), prev = amts.length >= 2 ? amts[amts.length - 2] : null, amount = amts[amts.length - 1];
    var now = lastM > ym ? lastM : ym; // 다음 달 몫이 월말에 먼저 나갔으면 그 달까지 낸 것
    var paid = lastM >= ym && !part, due = step > 1 ? addMonth(lastM, step) : now, rest = !paid && due > ym;
    // 다음 예정일: 이번 달에 나갔으면 다음 달 그날, 아니면 이번 달 그날
    var nm = paid ? addMonth(now, step) : due, next = ymd(+nm.slice(0, 4), +nm.slice(5, 7), day), days2 = dayDiff(today, next);
    // 나갈 날이 닷새 넘게 지났을 때: 기록도 그날을 넘겼는데 없으면 '기록 없음'(late), 넣은 내역이 그날까지 안 닿으면 '넣기 전'(wait)
    var overdue = !paid && !rest && days2 < -LATE_DAYS, late = overdue && dayDiff(next, seen) > LATE_DAYS;
    return {
      key: '', name: tidy(MT.alias ? MT.alias(last.merchant) : last.merchant), category: last.category, amount: amount, day: day, last: day10(last.date),
      count: months.length, sure: sure, varies: sure && hi > lo * 1.05 && !ALWAYS[last.category],
      // 구독료가 지난번과 4% 넘게 달라졌으면 알려요(환율 때문에 몇 원씩 달라지는 해외 구독은 빼고)
      changed: sure && prev !== null && !!ALWAYS[last.category] && Math.abs(amount - prev) >= prev * 0.04 ? { from: prev, to: amount } : null,
      every: step, rest: rest, part: part, // 몇 달에 한 번인지, 이번 달은 나갈 차례가 아닌지, 묶음 가운데 이번 달에 이미 나간 돈
      paid: paid, next: next, days: days2, late: late, wait: overdue && !late, upto: upto, via: str(last.accountName), acc: str(last.accountId),
      txs: txs.slice().reverse().map(function (t) { return { id: t.id, date: day10(t.date), amount: Math.round(Number(t.amount)) }; })
    };
  }

  MT.Fixed = { find: find, keyOf: keyOf, spread: spread, cover: cover };
})(MT);

;
/*
 * 실시간 가계부 — QR 코드 그리기
 * PC 화면에 띄운 QR 을 휴대폰 카메라로 찍으면 '이 가계부에 이어진 앱'이 열리게 하려고 써요.
 * 주소에 보기키가 들어 있어서 바깥 QR 서비스에 맡기지 않고 이 안에서 직접 그립니다.
 * 글자 그대로(바이트 방식) 담고, 오류 정정은 M(15%), 크기는 1~20판(글자 660개쯤)까지.
 * 구글 Apps Script와 브라우저에서 같이 돌아가므로 아주 최신 문법은 쓰지 않습니다.
 */
var MT = (typeof MT !== 'undefined' && MT) || {};
(function (MT) {
  'use strict';

  var MAX_VER = 20;
  // 오류 정정 M: 판(1~20)마다 블록 하나의 정정 글자 수, 블록 수
  var ECC_PER_BLOCK = [-1, 10, 16, 26, 18, 24, 16, 18, 22, 22, 26, 30, 22, 22, 24, 24, 28, 28, 26, 26, 26];
  var NUM_BLOCKS = [-1, 1, 1, 1, 2, 2, 4, 4, 4, 5, 5, 5, 8, 9, 9, 10, 10, 11, 13, 14, 16];

  function rawModules(ver) {
    var n = (16 * ver + 128) * ver + 64;
    if (ver >= 2) {
      var a = Math.floor(ver / 7) + 2;
      n -= (25 * a - 10) * a - 55;
      if (ver >= 7) n -= 36;
    }
    return n;
  }
  function dataCodewords(ver) { return Math.floor(rawModules(ver) / 8) - ECC_PER_BLOCK[ver] * NUM_BLOCKS[ver]; }

  // ---- 리드-솔로몬(GF(256), 0x11D) ----
  function mul(x, y) {
    var z = 0;
    for (var i = 7; i >= 0; i--) {
      z = (z << 1) ^ ((z >>> 7) * 0x11D);
      z ^= ((y >>> i) & 1) * x;
    }
    return z & 0xFF;
  }
  function divisor(degree) {
    var r = [], i, j, root = 1;
    for (i = 0; i < degree - 1; i++) r.push(0);
    r.push(1);
    for (i = 0; i < degree; i++) {
      for (j = 0; j < r.length; j++) {
        r[j] = mul(r[j], root);
        if (j + 1 < r.length) r[j] ^= r[j + 1];
      }
      root = mul(root, 2);
    }
    return r;
  }
  function remainder(data, div) {
    var r = div.map(function () { return 0; });
    data.forEach(function (b) {
      var f = b ^ r.shift();
      r.push(0);
      div.forEach(function (c, i) { r[i] ^= mul(c, f); });
    });
    return r;
  }

  function utf8(text) {
    var s = unescape(encodeURIComponent(String(text))), out = [];
    for (var i = 0; i < s.length; i++) out.push(s.charCodeAt(i));
    return out;
  }

  /** 글자를 데이터 글자열(패딩까지)로: 바이트 방식 */
  function encodeData(bytes, ver) {
    var bits = [], cap = dataCodewords(ver) * 8, i;
    function put(val, len) { for (var k = len - 1; k >= 0; k--) bits.push((val >>> k) & 1); }
    put(4, 4);
    put(bytes.length, ver < 10 ? 8 : 16);
    bytes.forEach(function (b) { put(b, 8); });
    put(0, Math.min(4, cap - bits.length));
    put(0, (8 - bits.length % 8) % 8);
    for (var pad = 0xEC; bits.length < cap; pad ^= 0xEC ^ 0x11) put(pad, 8);
    var out = [];
    for (i = 0; i < bits.length; i += 8) {
      var v = 0;
      for (var k = 0; k < 8; k++) v = (v << 1) | bits[i + k];
      out.push(v);
    }
    return out;
  }
  /** 블록으로 나눠 정정 글자를 붙이고 번갈아 섞기 */
  function addEcc(data, ver) {
    var nb = NUM_BLOCKS[ver], ecLen = ECC_PER_BLOCK[ver], raw = Math.floor(rawModules(ver) / 8);
    var numShort = nb - raw % nb, shortLen = Math.floor(raw / nb), div = divisor(ecLen);
    var blocks = [], k = 0, i, j;
    for (i = 0; i < nb; i++) {
      var dat = data.slice(k, k + shortLen - ecLen + (i < numShort ? 0 : 1));
      k += dat.length;
      var ecc = remainder(dat, div);
      if (i < numShort) dat.push(0);
      blocks.push(dat.concat(ecc));
    }
    var out = [];
    for (i = 0; i < blocks[0].length; i++) {
      for (j = 0; j < blocks.length; j++) {
        if (i !== shortLen - ecLen || j >= numShort) out.push(blocks[j][i]);
      }
    }
    return out;
  }

  function alignPositions(ver) {
    if (ver === 1) return [];
    var n = Math.floor(ver / 7) + 2, size = ver * 4 + 17;
    var step = Math.ceil((ver * 4 + 4) / (n * 2 - 2)) * 2;
    var r = [6];
    for (var pos = size - 7; r.length < n; pos -= step) r.splice(1, 0, pos);
    return r;
  }

  var MASKS = [
    function (x, y) { return (x + y) % 2 === 0; },
    function (x, y) { return y % 2 === 0; },
    function (x, y) { return x % 3 === 0; },
    function (x, y) { return (x + y) % 3 === 0; },
    function (x, y) { return (Math.floor(x / 3) + Math.floor(y / 2)) % 2 === 0; },
    function (x, y) { return x * y % 2 + x * y % 3 === 0; },
    function (x, y) { return (x * y % 2 + x * y % 3) % 2 === 0; },
    function (x, y) { return ((x + y) % 2 + x * y % 3) % 2 === 0; }
  ];

  /** 무늬가 한쪽으로 쏠리지 않게, 가리개 여덟 가지 가운데 벌점이 가장 낮은 것을 골라요 */
  function penalty(m) {
    var size = m.length, score = 0, x, y, run, color, dark = 0;
    var line = function (get) {
      var s = 0, i, j;
      for (i = 0; i < size; i++) {
        run = 0; color = -1;
        var bits = '';
        for (j = 0; j < size; j++) {
          var c = get(i, j) ? 1 : 0;
          bits += c;
          if (c === color) { run++; if (run === 5) s += 3; else if (run > 5) s++; } else { color = c; run = 1; }
        }
        // 위치 찾기 무늬(1011101)와 헷갈리는 줄
        var at = -1;
        while ((at = bits.indexOf('10111010000', at + 1)) >= 0) s += 40;
        at = -1;
        while ((at = bits.indexOf('00001011101', at + 1)) >= 0) s += 40;
      }
      return s;
    };
    score += line(function (i, j) { return m[i][j]; });
    score += line(function (i, j) { return m[j][i]; });
    for (y = 0; y < size - 1; y++) {
      for (x = 0; x < size - 1; x++) {
        var c0 = m[y][x];
        if (c0 === m[y][x + 1] && c0 === m[y + 1][x] && c0 === m[y + 1][x + 1]) score += 3;
      }
    }
    for (y = 0; y < size; y++) for (x = 0; x < size; x++) if (m[y][x]) dark++;
    var total = size * size, k = Math.ceil(Math.abs(dark * 20 - total * 10) / total) - 1;
    return score + Math.max(0, k) * 10;
  }

  /**
   * 글자를 QR 로. 돌려줌: { size, version, mask, modules: [[true=검은 칸, …], …] }
   * 너무 길면(20판을 넘으면) null
   */
  function encode(text) {
    var bytes = utf8(text), ver;
    for (ver = 1; ver <= MAX_VER; ver++) {
      if (4 + (ver < 10 ? 8 : 16) + bytes.length * 8 <= dataCodewords(ver) * 8) break;
    }
    if (ver > MAX_VER) return null;
    var size = ver * 4 + 17, mod = [], fn = [], x, y, i, j;
    for (y = 0; y < size; y++) {
      mod.push([]); fn.push([]);
      for (x = 0; x < size; x++) { mod[y].push(false); fn[y].push(false); }
    }
    function set(px, py, dark) { mod[py][px] = !!dark; fn[py][px] = true; }
    // 시간 맞춤 줄
    for (i = 0; i < size; i++) { set(6, i, i % 2 === 0); set(i, 6, i % 2 === 0); }
    // 위치 찾기 무늬 셋
    function finder(cx, cy) {
      for (var dy = -4; dy <= 4; dy++) {
        for (var dx = -4; dx <= 4; dx++) {
          var d = Math.max(Math.abs(dx), Math.abs(dy)), xx = cx + dx, yy = cy + dy;
          if (xx >= 0 && xx < size && yy >= 0 && yy < size) set(xx, yy, d !== 2 && d !== 4);
        }
      }
    }
    finder(3, 3); finder(size - 4, 3); finder(3, size - 4);
    // 맞춤 무늬
    var ap = alignPositions(ver);
    for (i = 0; i < ap.length; i++) {
      for (j = 0; j < ap.length; j++) {
        if ((i === 0 && j === 0) || (i === 0 && j === ap.length - 1) || (i === ap.length - 1 && j === 0)) continue;
        for (var ay = -2; ay <= 2; ay++) for (var ax = -2; ax <= 2; ax++) set(ap[i] + ax, ap[j] + ay, Math.max(Math.abs(ax), Math.abs(ay)) !== 1);
      }
    }
    // 형식 정보(오류 정정 M + 가리개 번호) 자리와 판 번호
    function drawFormat(mask) {
      var data = (0 << 3) | mask, rem = data, k; // M 의 형식 비트는 0
      for (k = 0; k < 10; k++) rem = (rem << 1) ^ ((rem >>> 9) * 0x537);
      var bits = ((data << 10) | rem) ^ 0x5412;
      var bit = function (n) { return ((bits >>> n) & 1) !== 0; };
      for (k = 0; k <= 5; k++) set(8, k, bit(k));
      set(8, 7, bit(6)); set(8, 8, bit(7)); set(7, 8, bit(8));
      for (k = 9; k < 15; k++) set(14 - k, 8, bit(k));
      for (k = 0; k < 8; k++) set(size - 1 - k, 8, bit(k));
      for (k = 8; k < 15; k++) set(8, size - 15 + k, bit(k));
      set(8, size - 8, true);
    }
    drawFormat(0);
    if (ver >= 7) {
      var vrem = ver;
      for (i = 0; i < 12; i++) vrem = (vrem << 1) ^ ((vrem >>> 11) * 0x1F25);
      var vbits = (ver << 12) | vrem;
      for (i = 0; i < 18; i++) {
        var vb = ((vbits >>> i) & 1) !== 0, a = size - 11 + i % 3, b = Math.floor(i / 3);
        set(a, b, vb); set(b, a, vb);
      }
    }
    // 데이터 놓기(오른쪽 아래에서 지그재그)
    var words = addEcc(encodeData(bytes, ver), ver), n = 0;
    for (var right = size - 1; right >= 1; right -= 2) {
      if (right === 6) right = 5;
      for (var vert = 0; vert < size; vert++) {
        for (j = 0; j < 2; j++) {
          x = right - j;
          y = ((right + 1) & 2) === 0 ? size - 1 - vert : vert;
          if (!fn[y][x] && n < words.length * 8) {
            mod[y][x] = ((words[n >>> 3] >>> (7 - (n & 7))) & 1) !== 0;
            n++;
          }
        }
      }
    }
    // 가리개 고르기
    var best = -1, bestScore = Infinity, m;
    function apply(mask) { for (var yy = 0; yy < size; yy++) for (var xx = 0; xx < size; xx++) if (!fn[yy][xx] && MASKS[mask](xx, yy)) mod[yy][xx] = !mod[yy][xx]; }
    for (m = 0; m < 8; m++) {
      apply(m); drawFormat(m);
      var sc = penalty(mod);
      if (sc < bestScore) { bestScore = sc; best = m; }
      apply(m);
    }
    apply(best); drawFormat(best);
    return { size: size, version: ver, mask: best, modules: mod };
  }

  /** SVG 글로(둘레에 흰 여백 4칸). 어두운 화면에서도 흰 바탕에 검은 칸으로 그려야 카메라가 읽어요 */
  function svg(text, opts) {
    var q = encode(text);
    if (!q) return '';
    var quiet = 4, n = q.size + quiet * 2, d = '', x, y;
    for (y = 0; y < q.size; y++) {
      for (x = 0; x < q.size; x++) {
        if (!q.modules[y][x]) continue;
        var run = 1;
        while (x + run < q.size && q.modules[y][x + run]) run++;
        d += 'M' + (x + quiet) + ' ' + (y + quiet) + 'h' + run + 'v1h-' + run + 'z';
        x += run - 1;
      }
    }
    var label = (opts && opts.label) || 'QR 코드';
    return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + n + ' ' + n + '" shape-rendering="crispEdges" role="img" aria-label="' + label + '">' +
      '<rect width="' + n + '" height="' + n + '" fill="#fff"/><path d="' + d + '" fill="#000"/></svg>';
  }

  MT.QR = { encode: encode, svg: svg, MAX_VER: MAX_VER };
})(MT);

/*
 * 실시간 가계부 — 구글 Apps Script 서버
 * build.mjs 가 이 파일 앞에 파서·분류기·장부 엔진(MT)을, 뒤에 화면(INDEX_HTML)을 붙여 Code.gs 한 파일로 만듭니다.
 * 시트가 데이터베이스이고, 웹 앱 주소 하나로
 *   - POST: 휴대폰(MacroDroid)이 보낸 은행·카드 알림을 받아 기록 (?token=수집토큰)
 *   - GET : 대시보드 화면 (화면은 보기키를 확인한 뒤에만 데이터를 받습니다)
 * 을 처리합니다. 화면은 google.script.run 으로 api() 를 부릅니다.
 * 이름이 _ 로 끝나는 함수는 화면에서 부를 수 없는 내부 함수입니다.
 */

var SHEETS = { TX: '거래내역', ACC: '계좌·자산', HOLD: '보유자산', RULE: '분류규칙', CAT: '분류', HIST: '자산추이', LOG: '수신기록', SET: '설정' };
var T_ = '@', N_ = '#,##0', CHECK_ = 'check';

// [필드, 머리글, 칸 너비, 서식] — 서식 '@'는 글자 그대로(날짜·수식으로 바뀌지 않게), 'check'는 체크박스
var TX_FIELDS = [
  ['date', '일시', 130, T_], ['type', '구분', 60, T_], ['category', '분류', 100, T_], ['merchant', '내용', 180, T_],
  ['amount', '금액', 100, N_], ['dir', '입출', 50, T_], ['accountName', '계좌', 130, T_], ['institution', '기관', 90, T_],
  ['balance', '잔액', 110, N_], ['installment', '할부', 60, T_], ['memo', '메모', 160, T_], ['status', '상태', 70, T_],
  ['source', '출처', 70, T_], ['raw', '원문', 260, T_], ['created', '등록시각', 130, T_], ['locked', '고정', 50, CHECK_],
  ['pair', '짝ID', 90, T_], ['accountId', '계좌ID', 90, T_], ['kind', '종류', 50, T_], ['id', 'ID', 120, T_], ['side', '함께바뀐계좌', 120, T_]
];
var ACC_FIELDS = [
  ['name', '이름', 150, T_], ['kind', '종류', 80, T_], ['balance', '잔액', 120, N_], ['include', '자산포함', 70, CHECK_],
  ['institution', '기관', 100, T_], ['balanceAt', '잔액갱신', 130, T_], ['keys', '매칭키', 180, T_], ['memo', '메모', 200, T_],
  ['id', 'ID', 120, T_], ['payDay', '결제일', 60, ''], ['cycleStart', '사용시작일', 80, ''], ['payFrom', '출금계좌', 140, T_],
  ['monthly', '매달금액', 90, N_], ['setAt', '직접맞춘때', 130, T_]
];
// 주식·코인·금·외화는 수량 × 현재가(30분마다 자동), 펀드·부동산·그 밖의 자산은 지금 가치를 직접, 차량은 산 값에서 해마다 15%씩 줄여 어림해요
var HOLD_FIELDS = [
  ['group', '계좌', 130, T_], ['type', '종류', 70, T_], ['name', '이름', 190, T_], ['code', '코드', 90, T_],
  ['qty', '수량', 100, ''], ['unit', '단위', 50, T_], ['cost', '매입금액', 120, N_], ['price', '현재가', 110, ''],
  ['value', '평가금액', 120, N_], ['priceAt', '시세시각', 130, T_], ['source', '시세출처', 90, T_], ['bought', '산 날', 100, T_],
  ['include', '자산포함', 70, CHECK_], ['memo', '메모', 200, T_], ['id', 'ID', 120, T_]
];
var RULE_FIELDS = [['keyword', '키워드', 160, T_], ['category', '분류', 110, T_], ['dir', '입출', 60, T_], ['memo', '메모', 200, T_]];
var CAT_FIELDS = [['name', '분류', 110, T_], ['type', '구분', 60, T_], ['budget', '월예산', 100, N_], ['order', '순서', 50]];
var HIST_FIELDS = [['date', '날짜', 100, T_], ['assets', '총자산', 130, N_], ['liabilities', '부채', 120, N_], ['net', '순자산', 130, N_], ['hold', '보유자산', 130, N_]];
var LOG_FIELDS = [['at', '수신시각', 130, T_], ['result', '결과', 60, T_], ['source', '출처', 70, T_], ['app', '앱', 120, T_],
  ['raw', '원문', 320, T_], ['txId', '거래ID', 120, T_], ['reason', '사유', 160, T_]];

var DIR_KO = { 'in': '입금', 'out': '출금', 'any': '전체' };
var KIND_KO = { bank: '계좌', card: '카드', pay: '페이', manual: '직접' };
var KIND_EN = { '계좌': 'bank', '카드': 'card', '페이': 'pay', '직접': 'manual' };
var REASON_KO = {
  empty: '빈 알림', otp: '인증번호', declined: '승인 거절', notice: '안내·광고', not_financial: '금융 알림 아님',
  unknown_institution: '은행/카드사를 알 수 없음', no_amount: '금액을 못 찾음', no_rate: '환율을 모르는 해외결제(카드 명세서 금액으로 직접 넣어 주세요)', no_direction: '입금/출금을 못 찾음',
  bill_zero: '카드값 0원 출금 알림 — 낼 카드값이 없었어요', bill_unknown: '카드값 출금 알림인데 어느 카드인지 몰라요(카드 결제일을 정해 주세요)'
};
// 금융 알림이 아니거나 인증번호인 글은 원문을 남기지 않습니다
var KEEP_RAW = { declined: 1, notice: 1, unknown_institution: 1, no_amount: 1, no_rate: 1, no_direction: 1, bill_zero: 1, bill_unknown: 1 };
// 어느 회사 글인지 모르는 글이 문자·메신저에서 왔으면 개인 글일 수 있어서 원문을 남기지 않아요(회사가 보낸 표시가 있으면 남겨요)
function keepRaw_(reason, req) {
  if (!KEEP_RAW[reason]) return false;
  return reason !== 'unknown_institution' || !/메시지|문자|톡|messag|sms|mms/i.test(req.app || '') || /\[\s*Web\s*발신\s*\]|\*{2,}|\d\*\d/i.test(req.text);
}

// ---------------------------------------------------------------------------
// 시트 메뉴
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('실시간 가계부')
    .addItem('처음 설정하기', 'setup')
    .addItem('연결 정보 보기', 'showConnectInfo')
    .addSeparator()
    .addItem('알림 글자 시험하기', 'menuTestParse')
    .addItem('보유자산 시세 지금 받기', 'menuPrices')
    .addToUi();
}

/** 시트·머리글·기본 분류·열쇠를 만듭니다. 여러 번 실행해도 안전합니다(있는 것은 그대로 둠). */
function setup() {
  var ss = ss_();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  if (props.getProperty('ANTHROPIC_API_KEY')) props.deleteProperty('ANTHROPIC_API_KEY'); // 예전 버전의 AI 분류 열쇠: 그 기능을 없앴으니 남겨 두지 않아요
  ensureSheet_(SHEETS.TX, TX_FIELDS);
  ensureSheet_(SHEETS.ACC, ACC_FIELDS);
  ensureSheet_(SHEETS.HOLD, HOLD_FIELDS);
  ensureSheet_(SHEETS.RULE, RULE_FIELDS);
  var cat = ensureSheet_(SHEETS.CAT, CAT_FIELDS);
  if (cat.getLastRow() < 2) {
    var rows = MT.CATEGORIES.map(function (c) { return [c.name, c.type, 0, c.order]; });
    cat.getRange(2, 1, rows.length, 4).setValues(rows);
  }
  ensureSheet_(SHEETS.HIST, HIST_FIELDS);
  ensureSheet_(SHEETS.LOG, LOG_FIELDS);
  var set = ss.getSheetByName(SHEETS.SET);
  if (!set) {
    set = ss.insertSheet(SHEETS.SET);
    set.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']]).setFontWeight('bold').setBackground('#d5dbe0');
    set.setFrozenRows(1);
    set.setColumnWidth(1, 120); set.setColumnWidth(2, 260); set.setColumnWidth(3, 460);
    set.getRange(1, 2, set.getMaxRows(), 1).setNumberFormat(T_);
  }
  var defaults = [
    ['보기키', randomKey_(), '앱이 쓰는 값이에요. 이 줄은 지우지 마세요. (예전 방식에서는 대시보드를 여는 열쇠)'],
    ['수집토큰', randomKey_(), '앱이 쓰는 값이에요. 이 줄은 지우지 마세요. (예전 방식에서는 MacroDroid 가 알림을 보내는 열쇠)'],
    ['내이름', '', '은행 알림에 찍히는 내 이름(예: 홍길동). 내 계좌끼리 옮긴 돈을 알아보는 데 써요.'],
    ['삼성페이카드', '', '삼성 월렛 결제 알림에 카드 이름이 없을 때 붙일 카드 계좌 이름(예: 롯데카드). 앱의 연결 탭 → 가계부 기본 설정에서 골라도 돼요.'],
    ['월시작일', '1', '한 달을 며칠부터 셀지. 월급날 기준이면 25 처럼 적으세요. (1~28)'],
    ['자동계좌추가', 'TRUE', '처음 보는 계좌·카드 알림이 오면 계좌를 자동으로 만들지 (TRUE / FALSE)'],
    ['환율USD', '1400', '해외결제를 원화로 어림할 때 쓰는 환율이에요. 어림값이라 그 거래는 확인필요로 표시돼요.'],
    ['환율JPY', '9.5', '엔화 1엔 = 원'],
    ['환율EUR', '1500', '유로 1유로 = 원']
  ];
  var have = {};
  if (set.getLastRow() >= 2) set.getRange(2, 1, set.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim()] = 1; });
  defaults.forEach(function (d) { if (!have[d[0]]) set.appendRow(d); });
  ss.getSheets().forEach(function (sh) {
    if (/^(시트|Sheet)\d+$/.test(sh.getName()) && sh.getLastRow() === 0 && ss.getSheets().length > 1) {
      try { ss.deleteSheet(sh); } catch (e) { /* 지울 수 없으면 둡니다 */ }
    }
  });
  CACHE_.settings = null;
  var cfg = settings_();
  var fix = oneTimeFix_();
  var trig = ensurePriceTrigger_();
  bump_(); // 새 코드로 바꾼 뒤에는 화면이 저장해 둔 데이터를 버리고 새로 받게 해요
  var msg = '준비됐어요!\n\n보기키: ' + cfg.viewKey + '\n\n다음 단계: 오른쪽 위 [배포] → [새 배포] → 유형 "웹 앱" →\n' +
    '실행: 나 / 액세스 권한: 모든 사용자 → [배포]. 나오는 웹 앱 주소를 휴대폰에서 열고 보기키를 넣으면 돼요.' +
    (fix && fix.removed ? '\n\n' + fixText_(fix) : '') +
    (trig === true ? '\n\n주식·코인·금 시세는 30분마다 자동으로 받아요.' : trig ? '\n\n시세 자동 받기를 켜지 못했어요: ' + trig : '');
  console.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* 편집기·웹 앱에서 실행하면 알림창이 없습니다 */ }
  return 'ok';
}

function showConnectInfo() {
  var ui = SpreadsheetApp.getUi();
  var cfg = settings_(), url = webUrl_();
  var html = '<div style="font:14px/1.6 sans-serif">' +
    (url ? '' : '<p style="color:#c4190f"><b>아직 웹 앱 주소를 몰라요.</b> 배포한 뒤 웹 앱 주소를 한 번 열면 여기에 나타나요. ' +
      '그 전에는 [배포 → 배포 관리]의 웹 앱 URL 뒤에 아래 값을 붙여 쓰세요.</p>') +
    '<p><b>대시보드 주소</b> — 휴대폰에서 열고 홈 화면에 추가<br><input style="width:100%" readonly value="' + esc_((url || '웹앱주소') + '?key=' + cfg.viewKey) + '"></p>' +
    '<p><b>알림 받는 주소</b> — MacroDroid의 HTTP 요청 URL에 넣기<br><input style="width:100%" readonly value="' + esc_((url || '웹앱주소') + '?token=' + cfg.token) + '"></p>' +
    '<p>칸을 누르고 전체 선택(Ctrl+A) 후 복사하세요.</p></div>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(560).setHeight(330), '연결 정보');
}

function menuTestParse() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('알림 글자 시험하기', '은행·카드 알림 문자를 그대로 붙여넣으세요.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var out = previewParse_(r.getResponseText());
  ui.alert(out.ok
    ? ['읽기 성공', '기관: ' + out.institution, '입출: ' + (out.dir === 'in' ? '입금' : '출금'), '금액: ' + won_(out.amount),
      '내용: ' + (out.merchant || '-'), '잔액: ' + (out.balance == null ? '-' : won_(out.balance)), '일시: ' + out.date,
      '분류: ' + out.category].join('\n')
    : '거래로 읽지 않았어요: ' + (REASON_KO[out.reason] || out.reason));
}

// ---------------------------------------------------------------------------
// 웹 앱
// ---------------------------------------------------------------------------
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!ss_().getSheetByName(SHEETS.SET)) setup();
  rememberUrl_();
  // 주소창 시험용: ?token=...&text=... 로 알림 하나를 넣어볼 수 있어요
  if (p.token && p.text) return json_(handleIngest_({ token: p.token, text: p.text, app: p.app || '', source: p.src || '주소창' }));
  var html = typeof indexHtml_ === 'function' ? indexHtml_() : HtmlService.createHtmlOutputFromFile('Index').getContent();
  var t = HtmlService.createTemplate(html);
  t.boot = JSON.stringify({ mode: 'live', key: String(p.key || '') }).replace(/</g, '\\u003c');
  return t.evaluate().setTitle('실시간 가계부').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  var p = (e && e.parameter) || {};
  var pd = (e && e.postData) || {};
  var body = String(pd.contents || ''), type = String(pd.type || '');
  var data = {};
  if (/json/i.test(type) || /^\s*\{/.test(body)) { try { data = JSON.parse(body) || {}; } catch (err) { data = {}; } }
  // 설치형 앱(다른 주소에 있는 화면)이 부르는 입구: {"api":1,"key":"보기키","action":"load","payload":{…}}
  if (data && data.api) { rememberUrl_(); return json_(apiHttp_(data)); }
  var text = String(data.text || data.message || data.body || p.text || '');
  if (!text && body && !/^\s*\{/.test(body) && !/x-www-form-urlencoded/i.test(type)) text = body;
  var app = String(data.app || p.app || '');
  // MacroDroid 본문 첫 줄에 '앱:카카오뱅크' 처럼 앱 이름을 붙여 보낼 수 있어요
  var m = /^\s*(?:앱|app)\s*[:：]\s*([^\n]*)(?:\n|$)/i.exec(text);
  if (m) { if (!app) app = m[1].trim(); text = text.slice(m[0].length); }
  var title = String(data.title || p.title || '');
  if (title && text.indexOf(title) !== 0) text = title + '\n' + text;
  return json_(takeNoti_({ token: String(data.token || p.token || ''), text: text, title: title, app: app, source: String(data.source || p.src || '휴대폰') }));
}

/**
 * 설치형 앱의 요청 한 건. 구글 Apps Script 안의 화면은 google.script.run 으로 api() 를 바로 부르지만,
 * 앱은 다른 주소에 있어서 웹 앱 주소로 POST 를 보내요. 보기키 확인은 api() 가 똑같이 합니다.
 * 돌려줌: { ok: true, v: 결과 } 또는 { ok: false, e: 까닭 }
 */
function apiHttp_(data) {
  try {
    var payload = data.payload && typeof data.payload === 'object' ? data.payload : {};
    var v = api(String(data.key || ''), String(data.action || ''), payload);
    return { ok: true, v: v === undefined ? null : v };
  } catch (err) {
    return { ok: false, e: String((err && err.message) || err) };
  }
}

/** 대시보드 화면이 부르는 단 하나의 입구. 모든 요청은 보기키를 확인합니다. */
function api(key, action, payload) {
  var cfg = settings_();
  if (!cfg.viewKey) throw new Error('먼저 구글 시트 메뉴 [실시간 가계부 → 처음 설정하기]를 실행해 주세요.');
  if (String(key || '') !== cfg.viewKey) throw new Error('보기키가 맞지 않아요. 구글 시트의 설정 탭에서 보기키를 확인해 주세요.');
  payload = payload || {};
  if (action === 'version') return { version: ver_() };
  // 예전 버전이 잘못 넣은 줄 정리(새 버전에서 처음 한 번만). 캡처 읽기는 시트를 건드리지 않으니 빼요.
  if (action !== 'readCapture' && action !== 'findStocks' && action !== 'quoteStocks') oneTimeFix_();
  if (action === 'load') {
    var note = fixNotice_();
    // 화면이 저장해 둔 데이터와 버전이 같으면 시트를 읽지 않고 '그대로'라고만 알려요(빨리 열기)
    if (payload.have && payload.api === API_VER_ && String(payload.have) === ver_()) {
      return note ? { same: true, version: ver_(), notice: note } : { same: true, version: ver_() };
    }
    var data = apiLoad_(payload);
    if (note) data.notice = note;
    return data;
  }
  if (action === 'refreshPrices') return { prices: refreshPrices_({ minGap: 90000 }), state: apiLoad_(payload) };
  if (action === 'parse') return previewParse_(payload.text);
  if (action === 'ingestText') {
    var r = handleIngest_({ token: cfg.token, text: String(payload.text || ''), app: '', source: '알림 붙여넣기' });
    r.state = apiLoad_(payload);
    return r;
  }
  if (action === 'readCapture') return readCapture_(payload); // 시트를 건드리지 않아서 잠그지 않아요
  if (action === 'findStocks') return findStocks_(payload);
  if (action === 'quoteStocks') return quoteStocks_(payload);
  var reuse = null, quote = false;
  var out = withLock_(function () {
    var st = loadState_({}), res, o = {};
    if (action === 'updateTx') {
      res = MT.Ledger.updateTx(st.state, String(payload.id), cleanPatch_(payload.patch || {}, st.state), { learn: !!payload.learn, keyword: payload.keyword });
      if (!res) throw new Error('이미 지워졌거나 다른 기기에서 바뀐 거래예요. 창을 닫으면 곧 새 내용으로 바뀌어요.');
      persistChanges_(st, null, res.changed);
      if (res.rule) saveRule_(res.rule);
      o = { changed: res.changed.txs.length, rule: res.rule ? strip_(res.rule) : null };
    } else if (action === 'deleteTx') {
      res = MT.Ledger.deleteTx(st.state, String(payload.id));
      if (!res) throw new Error('이미 지워졌거나 다른 기기에서 바뀐 거래예요. 창을 닫으면 곧 새 내용으로 바뀌어요.');
      persistChanges_(st, null, res.changed); // 함께 바뀐 줄을 먼저 적어요: 지우고 나면 아래 줄들이 한 칸씩 올라와요
      deleteRowById_(st.tables.tx, res.tx.id);
      CacheService.getScriptCache().put('del:' + res.tx.id, JSON.stringify(strip_(res.tx)), 1800);
      o = { id: res.tx.id };
    } else if (action === 'restoreTx') {
      var saved = CacheService.getScriptCache().get('del:' + String(payload.id));
      if (!saved) throw new Error('되돌릴 수 있는 시간이 지났어요.');
      res = MT.Ledger.restoreTx(st.state, JSON.parse(saved));
      if (!res) throw new Error('이미 되돌렸어요.');
      persistChanges_(st, res.tx, res.changed);
      CacheService.getScriptCache().remove('del:' + String(payload.id));
    } else if (action === 'addTx') {
      var input = payload.tx || {};
      if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(String(input.date || ''))) input.date = MT.time.now(new Date());
      if (input.category && !catTypeOf_(st.state, input.category)) input.category = '';
      res = MT.Ledger.addManual(st.state, input, { now: new Date(), noBalance: !!payload.noBalance });
      if (!res) throw new Error('금액을 확인해 주세요.');
      persistChanges_(st, res.status === 'added' ? res.tx : null, res.changed);
      o = { id: res.tx.id };
    } else if (action === 'importRows') {
      var table = MT.Importer.parseTable(String(payload.text || ''), { now: new Date(), kind: payload.kind });
      // 화면에서 고른 줄만 넣어요 (keys 가 없으면 예전처럼 모두). 취소된 결제는 고른 것만 가계부에서 빼요.
      var pick = keySet_(payload.keys), voidPick = keySet_(payload.voidKeys);
      var rows = pick ? table.rows.filter(function (r) { return pick[r.key]; }) : table.rows;
      var voids = voidPick ? (table.dropped || []).filter(function (d) { return d.reason === 'cancel' && voidPick[d.key]; }) : [];
      res = MT.Importer.importRows(st.state, rows, { accountId: payload.accountId, now: new Date(), kind: payload.kind, voids: voids, flip: keySet_(payload.flips) });
      appendTxs_(st, res.added);
      persistChanges_(st, null, { txs: res.changedTxs, accounts: res.changedAccounts });
      o = { added: res.added.length, duplicates: res.duplicates, skipped: table.skipped, voided: res.voided.length,
        total: res.added.reduce(function (n, t) { return n + (t.dir === 'out' ? t.amount : -t.amount); }, 0) };
    } else if (action === 'saveAccount') {
      o = { account: saveAccount_(st, payload.account || {}) };
    } else if (action === 'deleteAccount') {
      deleteRowById_(st.tables.acc, String(payload.id));
      st.state.accounts = st.state.accounts.filter(function (a) { return a.id !== String(payload.id); });
    } else if (action === 'saveHolding') {
      res = MT.Assets.edit(st.state.holdings, payload.holding || {}, { now: new Date() });
      if (res.error) throw new Error(res.error);
      res.item._row = writeObj_(st.tables.hold, HOLD_FIELDS, toSheetHold_(res.item), res.item._row);
      o = { holding: strip_(res.item), created: res.created };
      quote = !!MT.Assets.quoteKey(res.item) && (res.created || !(res.item.price > 0)); // 새 종목이나 시세가 없는 종목만 바로 받아요
    } else if (action === 'deleteHolding') {
      deleteRowById_(st.tables.hold, String(payload.id));
      st.state.holdings = st.state.holdings.filter(function (h) { return h.id !== String(payload.id); });
    } else if (action === 'saveHoldings') {
      // 캡처로 읽은 종목들을 한 번에: list 의 줄마다 고치거나(id 있음) 새로 넣고, remove 의 ID 는 지워요(되돌리기에도 써요)
      var hl = tryHoldings_(st, payload.list), ph = putHoldings_(st, hl, payload.remove);
      quote = ph.quote;
      o = { saved: ph.saved, removed: ph.removed };
    } else if (action === 'saveBalances') {
      // 은행 화면 캡처로 읽은 통장 잔액들과, 같은 화면에 있던 펀드·외화를 한 번에. undo 가 오면 그때 넣은 것을 되돌려요
      var bh = tryHoldings_(st, payload.holdings), pb;
      if (payload.undo) {
        var ub = MT.Ledger.unsetBalances(st.state, payload.undo.slice(0, 500));
        ub.restored.forEach(function (a) { a._row = writeObj_(st.tables.acc, ACC_FIELDS, toSheetAcc_(a), a._row); });
        ub.removed.forEach(function (a) { deleteRowById_(st.tables.acc, a.id); });
        pb = putHoldings_(st, bh, payload.remove);
        o = { undone: ub.restored.length + ub.removed.length, kept: ub.kept.map(function (a) { return a.name; }), removed: pb.removed };
      } else {
        var sb = MT.Ledger.setBalances(st.state, (payload.accounts || []).slice(0, 500), { now: new Date() });
        if (sb.error) throw new Error(sb.error);
        sb.list.forEach(function (x) { x.acc._row = writeObj_(st.tables.acc, ACC_FIELDS, toSheetAcc_(x.acc), x.acc._row); });
        pb = putHoldings_(st, bh, []);
        o = { accounts: sb.list.map(function (x) { return { id: x.acc.id, name: x.acc.name, created: x.created, late: x.late, now: x.now, at: x.at, was: x.was }; }), holdings: pb.saved };
      }
      quote = pb.quote;
    } else if (action === 'importHoldings') {
      var pp = MT.Assets.parsePaste(String(payload.text || '')), fresh = [], updated = 0;
      if (!pp.rows.length) throw new Error(pp.errors.length ? pp.errors[0].line + '번째 줄: ' + pp.errors[0].reason : '넣을 줄이 없어요.');
      pp.rows.forEach(function (row) {
        var u = MT.Assets.upsert(st.state.holdings, row, { now: new Date() });
        if (u.created) fresh.push(u.item);
        else { updated++; u.item._row = writeObj_(st.tables.hold, HOLD_FIELDS, toSheetHold_(u.item), u.item._row); }
        if (MT.Assets.quoteKey(u.item)) quote = true;
      });
      if (fresh.length) {
        var t0 = st.tables.hold, at0 = appendRows_(t0, HOLD_FIELDS, fresh.map(function (h) { return rowOf_(t0, HOLD_FIELDS, toSheetHold_(h), null); }));
        fresh.forEach(function (h, i) { h._row = at0 + i; });
      }
      o = { added: fresh.length, updated: updated, errors: pp.errors };
    } else if (action === 'setFixedHide') {
      // 고정지출·구독 목록에서 뺀 것들(열쇠 목록을 통째로 바꿔요). 거래는 건드리지 않아요
      var hideKeys = (payload.keys || []).map(function (k) { return String(k || '').replace(/[,\s]/g, '').slice(0, 80); }).filter(String).slice(0, 100);
      saveSetting_('고정지출제외', hideKeys.join(','));
      CACHE_.settings = null;
      o = { hidden: hideKeys.length };
    } else if (action === 'saveSettings') {
      saveSetting_('내이름', String(payload.myName || '').trim());
      var d = parseInt(payload.monthStartDay, 10);
      if (d >= 1 && d <= 28) saveSetting_('월시작일', String(d));
      if (payload.spayCard !== undefined) {
        // 삼성 월렛 결제 카드: 정하면 카드 없이 남아 있던 삼성 월렛 거래도 그 카드로 옮겨요
        st.state.settings.spayCard = String(payload.spayCard || '').trim();
        saveSetting_('삼성페이카드', st.state.settings.spayCard);
        var mv = MT.Ledger.assignSpay(st.state);
        persistChanges_(st, null, mv.changed);
        o.moved = mv.moved;
      }
      CACHE_.settings = null;
    } else {
      throw new Error('알 수 없는 요청이에요: ' + action);
    }
    snapshot_(st.state);
    bump_();
    reuse = st;
    return o;
  });
  // 새로 넣은 종목은 바로 시세를 받아 보여 줘요(잠금 밖에서 받아요)
  if (quote) { try { refreshPrices_({}); reuse = null; } catch (e) { console.warn('시세 받기 실패: ' + e); } }
  out.state = apiLoad_(payload, reuse); // 방금 읽은 시트 내용을 다시 읽지 않고 써요(빠르게)
  return out;
}

// ---------------------------------------------------------------------------
// 알림 받기
// ---------------------------------------------------------------------------
/** 휴대폰이 보낸 알림 한 건 적기. 적다가 잘못되어도 말없이 사라지지 않게, 받은 글자를 까닭과 함께 수신기록에 남겨요(인증번호 같은 글은 빼고) */
function takeNoti_(req) {
  try { return handleIngest_(req); } catch (e) {
    var why = String((e && e.message) || e);
    console.warn('받은 알림을 적지 못했어요: ' + why);
    try {
      withLock_(function () {
        log_(req.at ? new Date(req.at) : new Date(), '오류', req, MT.looksOtp(req.text) ? '(저장 안 함)' : req.text, '', '적다가 문제가 생겼어요 · 내역에 직접 넣어 주세요');
        bump_();
      });
    } catch (e2) { console.warn('수신기록에도 남기지 못했어요: ' + e2); }
    return { ok: false, error: 'failed', message: why };
  }
}
function handleIngest_(req) {
  var cfg = settings_();
  if (!cfg.token || req.token !== cfg.token) return { ok: false, error: 'bad_token', message: '토큰이 맞지 않아요' };
  if (!req.text || !String(req.text).trim()) return { ok: false, error: 'empty' };
  // req.at: 알림을 받은 때(밀리초). 받아 두었다가 나중에 적을 때(전용 앱) 그때 기준으로 날짜를 읽어요. 없으면 지금
  var now = req.at ? new Date(req.at) : new Date(), parsed = MT.parse(req.text, { now: now, live: !!req.at || req.source === '휴대폰', app: req.app, title: req.title, rates: cfg.rates });
  if (!parsed.ok && parsed.bill) {
    var billed = ingestBill_(req, parsed, now);
    if (billed) return billed;
    parsed.reason = 'bill_unknown';
  }
  if (!parsed.ok) {
    withLock_(function () { log_(now, '무시', req, keepRaw_(parsed.reason, req) ? req.text : '(저장 안 함)', '', REASON_KO[parsed.reason] || parsed.reason); bump_(); });
    return { ok: true, status: 'ignored', reason: parsed.reason };
  }
  var result = withLock_(function () {
    var st = loadState_({ recent: RECENT_ });
    var res = MT.Ledger.ingest(st.state, parsed, { now: now, source: req.source, autoAccounts: cfg.autoAccounts });
    persistChanges_(st, res.status === 'added' ? res.tx : null, res.changed);
    snapshot_(st.state);
    bump_();
    log_(now, res.status === 'added' ? '추가' : '중복', req, req.text, res.tx.id, res.status === 'added' ? '' : '이미 받은 거래');
    return { status: res.status, tx: res.tx };
  });
  var tx = result.tx;
  return { ok: true, status: result.status, tx: { id: tx.id, date: tx.date, amount: tx.amount, dir: tx.dir, merchant: tx.merchant, category: tx.category } };
}

/** 카드 이름 없이 온 '결제대금 N원이 출금되었습니다': 그날이 출금일인 카드가 하나뿐이면 그 카드값으로 넣어요 */
function ingestBill_(req, parsed, now) {
  var result = withLock_(function () {
    var st = loadState_({ recent: RECENT_ });
    var card = MT.Bills.cardForPayDate(st.state, parsed.bill.date);
    if (!card) return null;
    var p = {};
    Object.keys(parsed.bill).forEach(function (k) { p[k] = parsed.bill[k]; });
    p.ok = true; p.institution = card.institution;
    var res = MT.Ledger.ingest(st.state, p, { now: now, source: req.source, accountId: card.id });
    persistChanges_(st, res.status === 'added' ? res.tx : null, res.changed);
    snapshot_(st.state);
    bump_();
    log_(now, res.status === 'added' ? '추가' : '중복', req, req.text, res.tx.id, (res.status === 'added' ? '' : '이미 받은 카드값 · ') + '출금일로 ' + card.name + ' 카드값으로 봤어요');
    return { status: res.status, tx: res.tx };
  });
  if (!result) return null;
  var tx = result.tx;
  return { ok: true, status: result.status, tx: { id: tx.id, date: tx.date, amount: tx.amount, dir: tx.dir, merchant: tx.merchant, category: tx.category } };
}

function previewParse_(text) {
  var cfg = settings_();
  var p = MT.parse(String(text || ''), { now: new Date(), rates: cfg.rates });
  if (!p.ok) return p;
  var st = loadState_({ recent: 50 });
  var c = MT.classify(p, { rules: st.state.rules, categories: st.state.categories, myName: cfg.myName });
  p.category = c.category; p.type = c.type; p.merchant = MT.alias(p.merchant);
  return p;
}

// 화면이 보낸 줄 이름표 목록 → { 이름표: true }. 보내지 않았으면 null (예전 화면: 모두 넣기), 목록이 아니면 아무것도 안 고른 것
function keySet_(list) {
  if (list === undefined || list === null) return null;
  if (!Array.isArray(list)) return {};
  var out = {};
  list.slice(0, 20000).forEach(function (k) { if (typeof k === 'string' && k.length <= 300) out[k] = true; });
  return out;
}

function cleanPatch_(patch, state) {
  var out = {};
  ['memo', 'merchant', 'status'].forEach(function (k) { if (patch[k] !== undefined) out[k] = String(patch[k]).slice(0, 200); });
  if (patch.date !== undefined && /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(String(patch.date))) out.date = String(patch.date);
  if (patch.amount !== undefined) out.amount = num_(patch.amount);
  if (patch.dir === 'in' || patch.dir === 'out') out.dir = patch.dir;
  if (patch.accountId !== undefined) out.accountId = String(patch.accountId);
  if (patch.category && catTypeOf_(state, patch.category)) out.category = String(patch.category);
  return out;
}
function catTypeOf_(state, name) {
  for (var i = 0; i < state.categories.length; i++) if (state.categories[i].name === name) return state.categories[i].type;
  return '';
}

// ---------------------------------------------------------------------------
// 화면에 줄 데이터
// ---------------------------------------------------------------------------
var RECENT_ = 400; // 알림 한 건을 적을 때 읽는 거래 수(맨 아래부터). 시트를 통째로 받아 두는 직접 방식은 전부 봐요(glue.js)
var API_VER_ = 3; // 화면이 저장해 둔 데이터 모양. 모양이 바뀌면 올려요(예전 모양은 새로 받게)
/** st: 방금 고친 뒤의 시트 내용(있으면 다시 읽지 않아요) */
function apiLoad_(payload, st) {
  var since = /^\d{4}-\d{2}-\d{2}$/.test(String(payload.since || '')) ? payload.since : monthsAgo_(3);
  if (!st) st = loadState_({ since: since });
  var cfg = settings_(), url = webUrl_();
  return {
    txs: st.state.txs.filter(function (t) { return t.date >= since; }).map(function (t) { var o = strip_(t); if (o.raw && o.raw.length > 400) o.raw = o.raw.slice(0, 400); return o; }),
    accounts: st.state.accounts.map(strip_),
    oldInst: (st.oldInst || st.state.txs.filter(function (t) { return t.date < since && (MT.Bills.instN(t) > 1 || (t.kind === 'card' && t.dir === 'in')); })).map(function (t) { var o = strip_(t); delete o.raw; return o; }),
    holdings: st.state.holdings.map(strip_),
    prices: priceStatus_(),
    categories: st.state.categories,
    rules: st.state.rules.map(strip_),
    history: readObjects_(table_(SHEETS.HIST), HIST_FIELDS, 400).map(function (h) {
      return { date: String(h.date).slice(0, 10), assets: num_(h.assets), liabilities: num_(h.liabilities), net: num_(h.net), hold: h.hold === '' || h.hold == null ? null : num_(h.hold) };
    }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; }),   // 시트에서 최신순으로 정렬해 두었어도 그래프는 날짜순으로
    logs: readLogs_(15),
    settings: { myName: cfg.myName, monthStartDay: cfg.monthStartDay, spayCard: cfg.spayCard, fixedHide: cfg.fixedHide },
    connect: { webhook: url ? url + '?token=' + encodeURIComponent(cfg.token) : '', dashboard: url ? url + '?key=' + encodeURIComponent(cfg.viewKey) : '', token: cfg.token, sheetUrl: ss_().getUrl() },
    since: since,
    version: ver_(),
    api: API_VER_,
    now: MT.time.now(new Date())
  };
}

// ---------------------------------------------------------------------------
// 시트 읽고 쓰기
// ---------------------------------------------------------------------------
var CACHE_ = { settings: null, ss: null, tz: null };

function ss_() {
  if (CACHE_.ss) return CACHE_.ss;
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
  if (!ss) {
    var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    if (id) ss = SpreadsheetApp.openById(id);
  }
  if (!ss) throw new Error('구글 시트를 찾지 못했어요. 시트의 [확장 프로그램 → Apps Script]에서 만든 스크립트인지 확인해 주세요.');
  CACHE_.ss = ss;
  return ss;
}
function tz_() { return CACHE_.tz || (CACHE_.tz = ss_().getSpreadsheetTimeZone() || 'Asia/Seoul'); }

function ensureSheet_(name, fields) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, fields.length).setValues([fields.map(function (f) { return f[1]; })])
      .setFontWeight('bold').setBackground('#d5dbe0');
    sh.setFrozenRows(1);
    fields.forEach(function (f, i) { if (f[2]) sh.setColumnWidth(i + 1, f[2]); });
    formatRows_(table_(name), fields, 2, sh.getMaxRows() - 1);
  }
  return sh;
}

/** 머리글 이름으로 칸을 찾습니다. 사용자가 칸 순서를 바꾸거나 칸을 더해도 괜찮아요. */
function table_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) { setup(); sh = ss_().getSheetByName(name); }
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var header = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
  var idx = {};
  header.forEach(function (h, i) { if (h && idx[h] === undefined) idx[h] = i; });
  return { name: name, sh: sh, header: header, idx: idx, width: lastCol };
}
function ensureColumns_(t, fields) {
  fields.forEach(function (f) {
    if (t.idx[f[1]] === undefined) {
      t.width += 1;
      if (t.sh.getMaxColumns() < t.width) t.sh.insertColumnsAfter(t.sh.getMaxColumns(), t.width - t.sh.getMaxColumns());
      t.sh.getRange(1, t.width).setValue(f[1]).setFontWeight('bold').setBackground('#d5dbe0');
      t.idx[f[1]] = t.width - 1; t.header.push(f[1]);
      if (f[3] && f[3] !== CHECK_ && t.sh.getMaxRows() > 1) t.sh.getRange(2, t.width, t.sh.getMaxRows() - 1, 1).setNumberFormat(f[3]);
    }
  });
}
function formatRows_(t, fields, from, n) {
  if (n <= 0) return;
  fields.forEach(function (f) {
    var i = t.idx[f[1]];
    if (i !== undefined && f[3] && f[3] !== CHECK_) t.sh.getRange(from, i + 1, n, 1).setNumberFormat(f[3]);
  });
}
function checkboxRows_(t, fields, from, n) {
  fields.forEach(function (f) {
    var i = t.idx[f[1]];
    if (i !== undefined && f[3] === CHECK_) t.sh.getRange(from, i + 1, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  });
}
/** 맨 아래에 줄을 붙입니다. 시트 줄이 모자라면 500줄씩 늘리고 서식도 맞춥니다. */
function appendRows_(t, fields, rows) {
  if (!rows.length) return 0;
  var at = t.sh.getLastRow() + 1, need = at + rows.length - 1, max = t.sh.getMaxRows();
  if (need > max) {
    var add = Math.max(need - max, 500);
    t.sh.insertRowsAfter(max, add);
    formatRows_(t, fields, max + 1, add);
  }
  t.sh.getRange(at, 1, rows.length, t.width).setValues(rows);
  checkboxRows_(t, fields, at, rows.length);
  return at;
}

// 시트에 쓸 글자: '=', '+', '-', '@' 로 시작하면 수식으로 읽히지 않게 앞에 ' 를 붙입니다
function cellIn_(v) { return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v; }
function cellOut_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd HH:mm');
  if (typeof v === 'string' && /^'[=+\-@]/.test(v)) return v.slice(1);
  return v;
}
function toObj_(t, fields, row, rowNum) {
  var o = { _row: rowNum };
  fields.forEach(function (f) { var i = t.idx[f[1]]; o[f[0]] = i === undefined ? '' : cellOut_(row[i]); });
  return o;
}
function readObjects_(t, fields, recent) {
  var last = t.sh.getLastRow();
  if (last < 2) return [];
  var start = recent ? Math.max(2, last - recent + 1) : 2;
  var vals = t.sh.getRange(start, 1, last - start + 1, t.width).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    if (vals[i].every(function (v) { return v === '' || v === false || v === null; })) continue;
    out.push(toObj_(t, fields, vals[i], start + i));
  }
  return out;
}
function str_(v) { return v == null ? '' : String(v); }
/** 날짜 읽기. 시트에 손으로 적은 '12/18'(해가 없으면 올해), '26.12.18', '2026. 12. 18 오후 3:05' 도 읽어요 */
function normDate_(v) {
  var s = String(v || '').trim(), P = MT.time.pad;
  var m = /^(?:(\d{4}|\d{2})\s*[.\-\/년]\s*)?(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})(?!\d)\s*[일.]?(?:\s*\(?[월화수목금토일](?:요일)?\)?)?(?:[\sT]*(오전|오후|AM|PM)?\s*(\d{1,2}):(\d{2}))?/i.exec(s);
  if (!m || +m[2] < 1 || +m[2] > 12 || +m[3] < 1 || +m[3] > 31) return s;
  var today = MT.time.now(new Date()).slice(0, 10), y = m[1] ? (m[1].length === 2 ? '20' + m[1] : m[1]) : today.slice(0, 4), h = m[5] ? +m[5] : 12;
  if (m[4]) h = h % 12 + (/오후|PM/i.test(m[4]) ? 12 : 0);
  var day = '-' + P(+m[2]) + '-' + P(+m[3]);
  if (!m[1] && y + day > today) y = String(+y - 1);   // 해를 안 적었는데 앞날이면 지난해예요
  return y + day + ' ' + (m[5] ? P(h) + ':' + m[6] : '12:00');
}
function fromSheetTx_(o, catType) {
  var amt = num_(o.amount);
  o.dir = o.dir === '입금' || o.dir === 'in' ? 'in' : (o.dir === '출금' || o.dir === 'out' ? 'out' : '');
  ['type', 'category', 'merchant', 'accountName', 'institution', 'installment', 'memo', 'status', 'source', 'raw', 'pair', 'accountId', 'id', 'created', 'side']
    .forEach(function (k) { o[k] = str_(o[k]); });
  if (!o.dir) o.dir = amt < 0 ? 'out' : (catType[o.category] === '수입' ? 'in' : 'out');
  o.amount = Math.abs(amt);
  o.balance = o.balance === '' || o.balance == null ? null : num_(o.balance);
  o.kind = KIND_EN[o.kind] || o.kind || 'manual';
  o.locked = o.locked === true || String(o.locked).toUpperCase() === 'TRUE';
  o.date = normDate_(o.date).slice(0, 16);
  if (o.amount && !/^\d{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])/.test(o.date)) {
    // 시트에 직접 적은 줄인데 날짜가 비었거나 읽을 수 없을 때: 말없이 빼지 않고, 적은 날(모르면 오늘)로 보여 주면서 확인을 부탁해요
    o.date = (/^\d{4}-\d{2}-\d{2}/.test(o.created) ? o.created : MT.time.now(new Date())).slice(0, 16);
    if (!o.status) { o.status = '확인필요'; if (!o.memo) o.memo = '시트에 적힌 날짜를 읽지 못했어요. 날짜를 확인해 주세요'; }
  }
  if (!o.category) o.category = o.dir === 'in' ? '기타수입' : '미분류';
  if (catType[o.category]) o.type = catType[o.category];
  if (!o.type) o.type = '지출';
  if (!o.id) { o.id = 'T' + Utilities.getUuid().replace(/-/g, '').slice(0, 14); o._newId = true; }
  return o;
}
function toSheetTx_(t) {
  var o = {};
  TX_FIELDS.forEach(function (f) { o[f[0]] = t[f[0]]; });
  o.dir = DIR_KO[t.dir] || t.dir;
  o.kind = KIND_KO[t.kind] || t.kind;
  o.balance = t.balance == null ? '' : t.balance;
  o.locked = !!t.locked;
  return o;
}
function fromSheetAcc_(o) {
  o.balance = num_(o.balance);
  o.include = !(o.include === false || String(o.include).toUpperCase() === 'FALSE');
  o.keys = str_(o.keys).split(',').map(function (s) { return s.trim(); }).filter(String);
  ['name', 'kind', 'institution', 'balanceAt', 'memo', 'id', 'payFrom', 'setAt'].forEach(function (k) { o[k] = str_(o[k]); });
  o.payDay = dayNum_(o.payDay, 31); o.cycleStart = dayNum_(o.cycleStart, 30); o.monthly = monthly_(o.monthly);
  if (MT.Ledger.KINDS.indexOf(o.kind) < 0) o.kind = '기타자산';
  if (!o.name) o.name = o.institution || o.kind;
  if (!o.id) { o.id = 'A' + Utilities.getUuid().replace(/-/g, '').slice(0, 14); o._newId = true; }
  return o;
}
function toSheetAcc_(a) {
  var o = {};
  ACC_FIELDS.forEach(function (f) { o[f[0]] = a[f[0]]; });
  o.keys = (a.keys || []).join(', ');
  o.include = a.include !== false;
  o.payDay = a.payDay || ''; o.cycleStart = a.cycleStart || ''; o.payFrom = a.payFrom || ''; o.monthly = a.monthly || '';
  return o;
}
/** 1~max 사이 날짜 숫자, 아니면 '' */
function dayNum_(v, max) { var n = Math.round(num_(v)); return n >= 1 && n <= max ? n : ''; }
/** 0보다 큰 원 단위 금액, 아니면 '' */
function monthly_(v) { var n = Math.round(num_(v)); return n > 0 ? n : ''; }
function fromSheetHold_(o) {
  var h = MT.Assets.clean(o);
  h._row = o._row;
  if (!h.id) { h.id = 'H' + Utilities.getUuid().replace(/-/g, '').slice(0, 14); h._newId = true; }
  return h;
}
function toSheetHold_(h) {
  var o = {};
  HOLD_FIELDS.forEach(function (f) { o[f[0]] = h[f[0]]; });
  o.price = h.price > 0 ? h.price : '';
  o.value = MT.Assets.valueOf(h);
  o.include = h.include !== false;
  return o;
}
/** 시트 한 줄 만들기. 내 칸은 새 값으로, 사용자가 더한 칸은 원래 값(수식이면 수식 그대로)으로 둡니다 */
function rowOf_(t, fields, obj, old, oldFormulas) {
  var own = {}, row = [];
  fields.forEach(function (f) { var j = t.idx[f[1]]; if (j !== undefined) own[j] = f; });
  for (var i = 0; i < t.width; i++) {
    var f = own[i];
    if (f && obj[f[0]] !== undefined) row[i] = obj[f[0]] === null ? '' : cellIn_(obj[f[0]]);
    else if (oldFormulas && oldFormulas[i]) row[i] = oldFormulas[i];
    else row[i] = old && old[i] !== undefined && old[i] !== null ? cellIn_(old[i]) : '';
  }
  return row;
}
function writeObj_(t, fields, obj, rowNum) {
  var target = rowNum;
  if (target && obj.id !== undefined && t.idx['ID'] !== undefined) {
    var idAt = target > t.sh.getMaxRows() ? '' : t.sh.getRange(target, t.idx['ID'] + 1).getValue(); // 그사이 줄이 지워져 시트가 짧아졌을 수도 있어요
    if (String(idAt) !== String(obj.id)) target = findRow_(t, obj.id);
  }
  if (target) {
    var rg = t.sh.getRange(target, 1, 1, t.width);
    rg.setValues([rowOf_(t, fields, obj, rg.getValues()[0], rg.getFormulas()[0])]);
    return target;
  }
  return appendRows_(t, fields, [rowOf_(t, fields, obj, null)]);
}
function findRow_(t, id) {
  var ci = t.idx['ID'];
  if (ci === undefined || t.sh.getLastRow() < 2) return 0;
  var ids = t.sh.getRange(2, ci + 1, t.sh.getLastRow() - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}
function deleteRowById_(t, id) { var r = findRow_(t, id); if (r) t.sh.deleteRow(r); return r; }
function fixIds_(t, list) {
  // 시트에서 줄을 복사해 붙이면 숨긴 ID 까지 같아져요: 뒤의 것에 새 ID 를 줘요(안 그러면 누른 것이 아닌 다른 줄이 고쳐지거나 지워져요)
  var seen = {};
  list.forEach(function (o) {
    if (seen[o.id]) { o.id = String(o.id).charAt(0) + Utilities.getUuid().replace(/-/g, '').slice(0, 14); o._newId = true; }
    seen[o.id] = 1;
  });
  list.forEach(function (o) {
    if (o._newId && o._row && t.idx['ID'] !== undefined) { t.sh.getRange(o._row, t.idx['ID'] + 1).setValue(o.id); delete o._newId; }
  });
}

function loadState_(opts) {
  opts = opts || {};
  var tTx = table_(SHEETS.TX), tAcc = table_(SHEETS.ACC), tRule = table_(SHEETS.RULE), tCat = table_(SHEETS.CAT);
  ensureColumns_(tTx, TX_FIELDS); ensureColumns_(tAcc, ACC_FIELDS);
  var cats = readObjects_(tCat, CAT_FIELDS, 0).filter(function (c) { return c.name; }).map(function (c) {
    return { name: str_(c.name).trim(), type: /^(수입|이체)$/.test(str_(c.type).trim()) ? str_(c.type).trim() : '지출', budget: num_(c.budget), order: num_(c.order) };
  });
  if (!cats.length) cats = MT.CATEGORIES.slice();
  var catType = {};
  cats.forEach(function (c) { catType[c.name] = c.type; });
  var txs = readObjects_(tTx, TX_FIELDS, opts.recent || 0).map(function (o) { return fromSheetTx_(o, catType); });
  fixIds_(tTx, txs);
  var oldInst = null;
  if (opts.since) {
    oldInst = txs.filter(function (t) { return t.date < opts.since && (MT.Bills.instN(t) > 1 || (t.kind === 'card' && t.dir === 'in')); }); // 카드값 계산에 쓰는 예전 할부
    txs = txs.filter(function (t) { return t.date >= opts.since; });
  }
  var accounts = readObjects_(tAcc, ACC_FIELDS, 0).map(fromSheetAcc_);
  fixIds_(tAcc, accounts);
  var tHold = table_(SHEETS.HOLD);
  ensureColumns_(tHold, HOLD_FIELDS);
  var holdings = readObjects_(tHold, HOLD_FIELDS, 0).map(fromSheetHold_);
  fixIds_(tHold, holdings);
  var rules = readObjects_(tRule, RULE_FIELDS, 0).filter(function (r) { return r.keyword && r.category; }).map(function (r) {
    return { keyword: str_(r.keyword), category: str_(r.category), dir: r.dir === '입금' ? 'in' : (r.dir === '출금' ? 'out' : 'any'), memo: str_(r.memo), _row: r._row };
  });
  var cfg = settings_();
  return {
    tables: { tx: tTx, acc: tAcc, rule: tRule, hold: tHold }, oldInst: oldInst,
    state: { txs: txs, accounts: accounts, holdings: holdings, rules: rules, categories: cats, settings: { myName: cfg.myName, monthStartDay: cfg.monthStartDay, spayCard: cfg.spayCard } }
  };
}

function persistChanges_(st, newTx, changed) {
  changed = changed || { txs: [], accounts: [] };
  (changed.accounts || []).forEach(function (a) { a._row = writeObj_(st.tables.acc, ACC_FIELDS, toSheetAcc_(a), a._row); });
  (changed.txs || []).forEach(function (t) { if (t !== newTx) t._row = writeObj_(st.tables.tx, TX_FIELDS, toSheetTx_(t), t._row); });
  if (newTx) newTx._row = writeObj_(st.tables.tx, TX_FIELDS, toSheetTx_(newTx), 0);
}
function appendTxs_(st, txs) {
  if (!txs.length) return;
  var t = st.tables.tx;
  var at = appendRows_(t, TX_FIELDS, txs.map(function (x) { return rowOf_(t, TX_FIELDS, toSheetTx_(x), null); }));
  txs.forEach(function (x, i) { x._row = at + i; });
}
function saveRule_(rule) {
  var t = table_(SHEETS.RULE), obj = { keyword: rule.keyword, category: rule.category, dir: DIR_KO[rule.dir] || '전체', memo: rule.memo || '' };
  var last = t.sh.getLastRow();
  if (last >= 2) {
    var rg = t.sh.getRange(2, 1, last - 1, t.width), vals = rg.getValues(), fs = rg.getFormulas();
    for (var i = 0; i < vals.length; i++) {
      var kw = cellOut_(vals[i][t.idx['키워드']]), dr = vals[i][t.idx['입출']];
      if (MT.squash(kw) === MT.squash(obj.keyword) && (str_(dr) || '전체') === obj.dir) {
        t.sh.getRange(i + 2, 1, 1, t.width).setValues([rowOf_(t, RULE_FIELDS, obj, vals[i], fs[i])]);
        return;
      }
    }
  }
  appendRows_(t, RULE_FIELDS, [rowOf_(t, RULE_FIELDS, obj, null)]);
}
/** 캡처로 읽은 보유 자산들을 먼저 연습으로 넣어 봐요: 하나라도 잘못됐으면 시트를 건드리기 전에 알려요 */
function tryHoldings_(st, list) {
  var hl = (list || []).slice(0, 500), trial = st.state.holdings.map(function (h) { return strip_(h); });
  hl.forEach(function (input, n) {
    var t = MT.Assets.edit(trial, input || {}, { now: new Date() });
    if (t.error) throw new Error((n + 1) + '번째 종목(' + String((input || {}).name || '') + '): ' + t.error);
  });
  return hl;
}
/** 보유 자산 여러 줄을 고치거나(id 있음) 새로 넣고, remove 의 ID 는 지워요. 돌려줌: { saved: [{ id, created }], removed: 지운 수, quote: 시세를 받을 것이 있음 } */
function putHoldings_(st, list, remove) {
  var res = { saved: [], removed: 0, quote: false }, t = st.tables.hold, fresh = [], rm = {};
  list.forEach(function (input) {
    var one = MT.Assets.edit(st.state.holdings, input || {}, { now: new Date() });
    if (one.created) fresh.push(one.item);
    else one.item._row = writeObj_(t, HOLD_FIELDS, toSheetHold_(one.item), one.item._row);
    res.saved.push({ id: one.item.id, created: one.created });
    if (MT.Assets.quoteKey(one.item) && (one.created || !(one.item.price > 0))) res.quote = true;
  });
  if (fresh.length) {
    var at = appendRows_(t, HOLD_FIELDS, fresh.map(function (h) { return rowOf_(t, HOLD_FIELDS, toSheetHold_(h), null); }));
    fresh.forEach(function (h, i) { h._row = at + i; });
  }
  (remove || []).slice(0, 500).forEach(function (id) { if (deleteRowById_(t, String(id))) { res.removed++; rm[String(id)] = 1; } });
  if (res.removed) st.state.holdings = st.state.holdings.filter(function (h) { return !rm[h.id]; });
  return res;
}
function saveAccount_(st, a) {
  var acc = null;
  if (a.id) acc = st.state.accounts.filter(function (x) { return x.id === a.id; })[0] || null;
  if (!acc) {
    acc = { id: MT.Ledger.newId('A', new Date()), keys: [], include: true, balance: 0, balanceAt: '', memo: '', institution: '', kind: '기타자산', name: '' };
    st.state.accounts.push(acc);
  }
  var was = acc.name, now = new Date(), rule = acc.kind === '신용카드' ? acc.payDay + '|' + acc.cycleStart : '', lists = !!rule && MT.Ledger.onlyLists(st.state, acc, now), typed = false;
  ['name', 'institution', 'memo'].forEach(function (k) { if (a[k] !== undefined) acc[k] = String(a[k]).slice(0, 100); });
  var kindWas = acc.kind;
  if (a.kind !== undefined) acc.kind = MT.Ledger.KINDS.indexOf(a.kind) >= 0 ? a.kind : '기타자산';
  if (!acc.name) acc.name = acc.institution || acc.kind;
  if (a.balance !== undefined && a.balance !== '' && a.balance !== null) {
    var b = num_(a.balance);
    // 직접 맞춘 때(setAt)를 적어 둬요: 그 전에 적힌 거래를 나중에 고치거나 지워도 맞춰 둔 잔액은 그대로예요
    if (b !== acc.balance || MT.Ledger.unknownBal(acc)) { acc.balance = b; acc.balanceAt = acc.setAt = MT.time.now(now); typed = true; }
  }
  if (a.include !== undefined) acc.include = !!a.include;
  if (a.payDay !== undefined) acc.payDay = dayNum_(a.payDay, 31);
  if (a.cycleStart !== undefined) acc.cycleStart = dayNum_(a.cycleStart, 30);
  if (a.payFrom !== undefined) acc.payFrom = String(a.payFrom || '').slice(0, 60);
  if (a.monthly !== undefined) acc.monthly = monthly_(a.monthly);
  if (!typed && kindWas === '체크카드' && acc.kind === '신용카드') { // 체크카드로 잘못 알고 있던 카드: 적어 둔 사용분이 갚을 돈이에요
    acc.balance = Math.max(0, MT.Ledger.freshOwed(st.state, acc, now)); acc.include = true;
  } else if (!typed && lists && acc.kind === '신용카드' && rule !== acc.payDay + '|' + acc.cycleStart) { // 이용내역만 넣어 둔 카드의 결제일을 정함: 이미 나간 카드값을 빼고 다시 셈해요
    var again = MT.Ledger.recount(st.state, acc, now);
    if (again !== null) acc.balance = again;
  }
  acc._row = writeObj_(st.tables.acc, ACC_FIELDS, toSheetAcc_(acc), acc._row);
  if (was && was !== acc.name) renamed_(st, acc, was);
  return strip_(acc);
}
/** 계좌 이름을 바꾸면, 이름으로 이어 둔 곳(카드값·자동이체가 나가는 통장, 삼성 월렛 결제 카드)도 새 이름으로 바꿔요 */
function renamed_(st, acc, was) {
  if (st.state.accounts.some(function (x) { return x !== acc && x.name === was; })) return; // 같은 이름의 다른 계좌가 있으면 어느 쪽인지 몰라요
  st.state.accounts.forEach(function (x) {
    if (x === acc || x.payFrom !== was) return;
    x.payFrom = acc.name;
    x._row = writeObj_(st.tables.acc, ACC_FIELDS, toSheetAcc_(x), x._row);
  });
  if (st.state.settings.spayCard === was) {
    st.state.settings.spayCard = acc.name;
    saveSetting_('삼성페이카드', acc.name);
    CACHE_.settings = null;
  }
}

function snapshot_(state) {
  var today = MT.time.now(new Date()).slice(0, 10), tot = MT.Ledger.totals(state.accounts, state.holdings || [], today);
  var t = table_(SHEETS.HIST), last = t.sh.getLastRow();
  ensureColumns_(t, HIST_FIELDS);
  var row = { date: today, assets: tot.assets, liabilities: tot.liabilities, net: tot.net, hold: tot.holdings };
  if (last >= 2) {
    var d = cellOut_(t.sh.getRange(last, t.idx['날짜'] + 1).getValue());
    if (String(d).slice(0, 10) === today) {
      var rg = t.sh.getRange(last, 1, 1, t.width);
      rg.setValues([rowOf_(t, HIST_FIELDS, row, rg.getValues()[0], rg.getFormulas()[0])]);
      return;
    }
  }
  appendRows_(t, HIST_FIELDS, [rowOf_(t, HIST_FIELDS, row, null)]);
}

function log_(now, result, req, raw, txId, reason) {
  var t = table_(SHEETS.LOG);
  appendRows_(t, LOG_FIELDS, [rowOf_(t, LOG_FIELDS, {
    at: MT.time.now(now), result: result, source: req.source || '', app: req.app || '', raw: String(raw || '').slice(0, 1000), txId: txId || '', reason: reason || ''
  }, null)]);
  if (t.sh.getLastRow() > 2000) t.sh.deleteRows(2, 500);
}
function readLogs_(n) {
  return readObjects_(table_(SHEETS.LOG), LOG_FIELDS, n).reverse().map(function (l) {
    return { at: str_(l.at), result: str_(l.result), source: str_(l.source), app: str_(l.app), reason: str_(l.reason), raw: str_(l.raw).slice(0, 160) };
  });
}

// ---------------------------------------------------------------------------
// 설정
// ---------------------------------------------------------------------------
function settings_() {
  if (CACHE_.settings) return CACHE_.settings;
  var sh = ss_().getSheetByName(SHEETS.SET), map = {};
  if (sh && sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { map[String(r[0]).trim()] = r[1]; });
  var sd = parseInt(map['월시작일'], 10);
  CACHE_.settings = {
    token: str_(map['수집토큰']).trim(),
    viewKey: str_(map['보기키']).trim(),
    myName: str_(map['내이름']).trim(),
    spayCard: str_(map['삼성페이카드']).trim(),
    monthStartDay: sd >= 1 && sd <= 28 ? sd : 1,
    fixedHide: str_(map['고정지출제외']).split(',').map(function (k) { return k.trim(); }).filter(String),
    autoAccounts: !(map['자동계좌추가'] === false || str_(map['자동계좌추가']).toUpperCase() === 'FALSE'),
    rates: { USD: num_(map['환율USD']) || 1400, JPY: num_(map['환율JPY']) || 9.5, EUR: num_(map['환율EUR']) || 1500 }
  };
  return CACHE_.settings;
}
function saveSetting_(name, value) {
  var sh = ss_().getSheetByName(SHEETS.SET);
  var last = sh.getLastRow();
  if (last >= 2) {
    var names = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < names.length; i++) if (String(names[i][0]).trim() === name) { sh.getRange(i + 2, 2).setValue(cellIn_(value)); return; }
  }
  sh.appendRow([name, cellIn_(value), '']);
}

// ---------------------------------------------------------------------------
// 캡처 사진 읽기 — 구글 드라이브의 글자 읽기(OCR)를 빌려 써요 (무료, 열쇠 필요 없음)
// 사진을 내 드라이브에 구글 문서로 잠깐 올리면 드라이브가 글자를 읽어 줘요. 글만 받고 그 문서는 바로 지워요(휴지통도 안 거침).
// 그래서 이 기능을 쓰려면 '구글 드라이브' 권한이 한 번 더 필요해요 (setup 을 다시 실행해 허락).
// ---------------------------------------------------------------------------
var DRIVE_FILES_ = 'https://www.googleapis.com/drive/v3/files';
var DRIVE_UPLOAD_ = 'https://www.googleapis.com/upload/drive/v3/files';
var CAPTURE_TAG_ = 'mtCapture';

/** payload: { data: 사진 base64(또는 data: 주소), mime } → { text: 사진에서 읽은 글 } */
function readCapture_(payload) {
  var b64 = String(payload.data || '').replace(/^data:[^,]*,/, '').replace(/\s+/g, '');
  var mime = /^image\/(?:jpeg|png|webp|gif)$/.test(String(payload.mime || '')) ? String(payload.mime) : 'image/jpeg';
  if (!b64) throw new Error('사진이 비어 있어요. 다시 골라 주세요.');
  if (b64.length > 7 * 1024 * 1024) throw new Error('사진이 너무 커요. 캡처를 한 장씩 골라 주세요.');
  var bytes = Utilities.base64Decode(b64);
  var token = ScriptApp.getOAuthToken();
  cleanupCaptures_(token);
  var boundary = 'mtcapture' + Date.now();
  var meta = { name: '가계부 캡처 읽는 중 (자동으로 지워져요)', mimeType: 'application/vnd.google-apps.document', appProperties: {} };
  meta.appProperties[CAPTURE_TAG_] = '1';
  // 한글 이름도 글자 깨짐 없이 가도록 메타데이터는 \uXXXX 로 적어 보내요
  var metaJson = JSON.stringify(meta).replace(/[\u0080-\uffff]/g, function (c) { return '\\u' + ('000' + c.charCodeAt(0).toString(16)).slice(-4); });
  var body = Utilities.newBlob('--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + metaJson +
    '\r\n--' + boundary + '\r\nContent-Type: ' + mime + '\r\n\r\n').getBytes()
    .concat(bytes)
    .concat(Utilities.newBlob('\r\n--' + boundary + '--\r\n').getBytes());
  var created = driveFetch_(DRIVE_UPLOAD_ + '?uploadType=multipart&ocrLanguage=ko&fields=id',
    { method: 'post', contentType: 'multipart/related; boundary=' + boundary, payload: body }, token);
  var id = '';
  try { id = String(JSON.parse(created).id || ''); } catch (e) { id = ''; }
  if (!id) throw new Error('캡처를 읽지 못했어요. 잠시 뒤 다시 해 보세요.');
  try {
    var text = driveFetch_(DRIVE_FILES_ + '/' + encodeURIComponent(id) + '/export?mimeType=text%2Fplain', { method: 'get' }, token);
    return { text: cleanOcrText_(text) };
  } finally {
    removeCapture_(id, token);
  }
}

/** 드라이브가 내보낸 글 정리: 맨 앞 표시(BOM), 줄바꿈, 밑줄만 있는 줄 */
function cleanOcrText_(text) {
  return String(text || '').replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n').split('\n')
    .filter(function (l) { return !/^\s*_{3,}\s*$/.test(l); }).join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/** 드라이브 요청. 잠깐 막히면(429, 속도 제한) 두 번까지 쉬었다 다시 해요. 실패하면 알기 쉬운 말로 알려 줘요 */
function driveFetch_(url, opts, token) {
  var last = null;
  for (var attempt = 0; attempt < 3; attempt++) {
    if (attempt) Utilities.sleep(1500 * attempt * attempt);
    var o = { method: opts.method, muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token } };
    if (opts.contentType) o.contentType = opts.contentType;
    if (opts.payload) o.payload = opts.payload;
    var resp = UrlFetchApp.fetch(url, o);
    var code = resp.getResponseCode(), body = String(resp.getContentText('UTF-8') || '');
    if (code >= 200 && code < 300) return body;
    last = { code: code, body: body };
    if (!(code === 429 || code >= 500 || (code === 403 && RATE_LIMIT_.test(body)))) break;
  }
  var err = new Error(driveError_(last.code, last.body));
  err.http = last.code; err.body = last.body;   // 직접 방식(glue.js)이 로그인 문제인지 알아보게
  throw err;
}
var RATE_LIMIT_ = /rateLimitExceeded|rate\s*limit/i;

function driveError_(code, body) {
  if (/accessNotConfigured|SERVICE_DISABLED|has not been used in project/i.test(body)) {
    return '구글 드라이브 글자 읽기가 아직 꺼져 있어요. PC에서 Apps Script 편집기 왼쪽 [서비스] 옆 + 를 눌러 Drive API 를 추가하고 저장한 뒤, 배포 관리에서 새 버전으로 배포해 주세요.';
  }
  if (/storageQuotaExceeded|storage\s*quota/i.test(body)) return '구글 드라이브 저장 공간이 꽉 차서 캡처를 읽지 못했어요. 드라이브 공간을 조금 비운 뒤 다시 해 보세요.';
  if (code === 429 || RATE_LIMIT_.test(body) || /dailyLimitExceeded|quotaExceeded/i.test(body)) return '구글이 잠시 사진 읽기를 쉬게 했어요. 1~2분 뒤에 다시 해 보세요.';
  if (code === 413 || /too\s*large/i.test(body)) return '사진이 너무 커요. 캡처를 한 장씩 골라 주세요.';
  if (code === 401 || /insufficient|ACCESS_TOKEN_SCOPE/i.test(body)) {
    return '구글 드라이브 권한이 아직 없어요. PC에서 Apps Script 편집기를 열고 setup 함수를 한 번 실행해 권한을 허락해 주세요.';
  }
  return '캡처를 읽지 못했어요 (' + code + '). 잠시 뒤 다시 해 보세요.';
}

/** 읽은 문서 지우기: 바로 영구 삭제, 안 되면 휴지통으로 */
function removeCapture_(id, token) {
  try {
    var r = UrlFetchApp.fetch(DRIVE_FILES_ + '/' + encodeURIComponent(id), { method: 'delete', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token } });
    if (r.getResponseCode() < 300 || r.getResponseCode() === 404) return;
  } catch (e) { /* 아래에서 휴지통으로 */ }
  try { DriveApp.getFileById(id).setTrashed(true); } catch (e2) { console.warn('캡처 문서를 지우지 못했어요: ' + id); }
}

/** 실행이 중간에 끊겨 남은 캡처 문서가 있으면 지워요 (한 시간에 한 번만 살펴봐요). 돌려줌: 살펴봤으면 true */
function cleanupCaptures_(token) {
  var cache = CacheService.getScriptCache();
  if (cache.get('capClean')) return;
  cache.put('capClean', '1', 3600);
  try {
    var q = "appProperties has { key='" + CAPTURE_TAG_ + "' and value='1' } and trashed = false";
    var r = UrlFetchApp.fetch(DRIVE_FILES_ + '?q=' + encodeURIComponent(q) + '&fields=files(id,createdTime)&pageSize=20',
      { method: 'get', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token } });
    if (r.getResponseCode() !== 200) return;
    var old = Date.now() - 10 * 60000;
    (JSON.parse(r.getContentText('UTF-8')).files || []).forEach(function (f) {
      if (new Date(f.createdTime).getTime() < old) removeCapture_(f.id, token);
    });
    return true;
  } catch (e) { /* 청소는 못 해도 괜찮아요 */ }
}

// ---------------------------------------------------------------------------
// 종목 이름 → 종목 코드 — 캡처로 새 종목을 넣을 때 써요. 네이버 증권의 검색어 자동완성을 빌려요(이름만 보내요)
// ---------------------------------------------------------------------------
var NAVER_AC_ = ['https://ac.stock.naver.com/ac?target=stock&q=', 'https://m.stock.naver.com/front-api/search/autoComplete?target=stock&query='];
/**
 * payload: { items: [{ key, queries: ['ACE 미국빅테TOP 7 Plu', 'ACE 미국빅테'] }] } — 앞의 검색어부터, 못 찾으면 다음 검색어로
 * 돌려줌: { found: { key: [{ code, name, market }] }, errors }
 */
function findStocks_(payload) {
  var items = (payload.items || []).slice(0, 15).map(function (it) {
    return { key: String(it.key || ''), queries: (it.queries || []).map(function (q) { return String(q || '').replace(/\s+/g, ' ').trim().slice(0, 40); }).filter(String).slice(0, 3) };
  }).filter(function (it) { return it.key && it.queries.length; });
  var found = {}, errors = [];
  for (var qi = 0; qi < 3; qi++) {
    for (var ei = 0; ei < NAVER_AC_.length; ei++) {
      var todo = items.filter(function (it) { return !found[it.key] && it.queries[qi]; });
      if (!todo.length) continue;
      fetchMany_(todo.map(function (it) {
        return { url: NAVER_AC_[ei] + encodeURIComponent(it.queries[qi]), ref: 'https://m.stock.naver.com/', any: true,
          done: function (c, t) { var hits = stockHits_(parseJson_(t)); if (hits.length) found[it.key] = hits; } };
      }), errors);
    }
  }
  return { found: found, errors: errors.slice(0, 4) };
}
/**
 * 캡처에서 읽은 수량을 검산할 때 쓰는 지금 시세(저장하지 않아요). payload.keys: ['stock:005930', 'us:AAPL', 'coin:BTC']
 * noSheet: 시트(GOOGLEFINANCE)는 쓰지 않고 바로 받을 수 있는 것만. 돌려줌: { quotes: { key: { price, src } }, left: 못 받은 수 }
 */
function quoteStocks_(payload, noSheet) {
  var keys = (Array.isArray(payload.keys) ? payload.keys : []).map(String).filter(function (k, i, a) {
    return /^(?:stock:\d[0-9A-Z]{5}|us:[A-Z][A-Z0-9.\-]{0,9}|coin:[A-Z0-9]{1,12})$/.test(k) && a.indexOf(k) === i;
  }).slice(0, 40);
  if (!keys.length) return { quotes: {}, left: 0 };
  var got = fetchQuotes_(keys);
  function left() { return keys.filter(function (k) { return !got.quotes[k]; }).length; }
  if (!noSheet && left()) withLock_(function () { sheetQuotes_(keys, got); });
  return { quotes: got.quotes, left: left() };
}
/** 자동완성 응답에서 국내 종목(6자리 코드와 이름)만 꺼내요. 응답 모양이 바뀌어도 되도록 안쪽까지 훑어요 */
function stockHits_(j) {
  var out = [], seen = {};
  function isArr(x) { return Object.prototype.toString.call(x) === '[object Array]'; }
  function add(code, name, market) {
    code = String(code || ''); name = String(name || '').trim();
    if (!/^[0-9][0-9A-Z]{5}$/.test(code) || !name || seen[code] || out.length >= 8) return;
    seen[code] = 1; out.push({ code: code, name: name.slice(0, 60), market: String(market || '').slice(0, 20) });
  }
  (function walk(x, depth) {
    if (!x || depth > 7 || out.length >= 8) return;
    if (isArr(x)) {
      // 예전 모양: [["005930"], ["삼성전자"], ["KOSPI"], ...]
      if (x.length >= 2 && isArr(x[0]) && isArr(x[1]) && typeof x[0][0] === 'string' && typeof x[1][0] === 'string' && /^[0-9][0-9A-Z]{5}$/.test(x[0][0])) { add(x[0][0], x[1][0], isArr(x[2]) ? x[2][0] : ''); return; }
      x.forEach(function (y) { walk(y, depth + 1); });
      return;
    }
    if (typeof x !== 'object') return;
    var code = x.code || x.itemCode || x.reutersCode || x.symbolCode, name = x.name || x.stockName || x.itemName || x.koreanName;
    if (code && name && typeof name === 'string') {
      if (!x.nationCode || x.nationCode === 'KOR') add(code, name, x.typeName || x.typeCode || x.market);
      return;
    }
    Object.keys(x).forEach(function (k) { walk(x[k], depth + 1); });
  })(j, 0);
  return out;
}

// ---------------------------------------------------------------------------
// 보유 자산 시세 — 30분마다 예약 실행(updatePrices)과 화면의 '시세 새로 받기'
// ---------------------------------------------------------------------------
// 받는 곳: 국내 주식·ETF는 네이버 금융, 코인은 업비트(안 되면 빗썸), 금은 KRX 금시장(네이버 금융의 '국내 금'),
// 외화는 환율 API. 못 받은 국내 주식·미국 주식·환율은 이 시트의 GOOGLEFINANCE 로 한 번 더 찾아요.
// 받는 동안에는 시트를 잠그지 않아요(알림 저장이 막히지 않게). 다 받은 뒤 잠깐 잠그고 씁니다.
var PRICE_STATUS_ = 'PRICE_STATUS', PRICE_RUN_ = 'PRICE_RUN', PRICE_TRIGGER_ = 'updatePrices', GF_SHEET_ = '시세도우미';
var UA_ = 'Mozilla/5.0 (Linux; Android 14; K) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Mobile Safari/537.36';
var NAVER_RT_ = 'https://polling.finance.naver.com/api/realtime/domestic/stock/';
var NAVER_OLD_ = 'https://polling.finance.naver.com/api/realtime?query=SERVICE_ITEM:';
var NAVER_M_ = 'https://m.stock.naver.com/api/stock/';
var UPBIT_ = 'https://api.upbit.com/v1/ticker?markets=';
var BITHUMB_ = 'https://api.bithumb.com/public/ticker/';
var FX_URL_ = 'https://open.er-api.com/v6/latest/USD';
// 금 1g 값(원). 앞에 있는 곳부터 믿어요. 모양을 못 읽거나 값이 엉뚱하면 다음 곳으로
var GOLD_SRC_ = [
  'https://m.stock.naver.com/front-api/marketIndex/productDetail?category=metals&reutersCode=M04020000',
  'https://api.stock.naver.com/marketindex/metals/M04020000',
  'https://api.stock.naver.com/marketindex/metals/M04020000/prices?page=1&pageSize=1' // 날짜별 값의 맨 위
];
var GOLD_MIN_ = 60000, GOLD_MAX_ = 450000; // g당 값으로 그럴듯한 범위(3.75g 인 '돈' 값이나 kg 값을 잘못 읽지 않게)

/** 예약 실행 입구(30분마다). 5분 안에 다시 부르면 쉬어요(누가 자꾸 불러도 받는 곳에 폐가 되지 않게). */
function updatePrices() {
  var r = refreshPrices_({ minGap: 5 * 60000 });
  return r.skipped ? 'skip' : r.ok + '/' + r.total;
}
/** 시트 메뉴: 보유자산 시세 지금 받기 */
function menuPrices() {
  var r = refreshPrices_({});
  var msg = r.total ? '시세 ' + r.total + '개 가운데 ' + r.ok + '개를 받았어요.' + (r.failed.length ? ' 못 받은 것은 예전 값을 그대로 둬요.' : '') : '시세를 받을 주식·코인·금·외화가 아직 없어요.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
}

/** 30분마다 updatePrices 를 돌리는 예약을 한 번만 만들어요. 돌려줌: true 또는 실패 까닭 */
function ensurePriceTrigger_() {
  try {
    var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === PRICE_TRIGGER_; });
    if (!has) ScriptApp.newTrigger(PRICE_TRIGGER_).timeBased().everyMinutes(30).create();
    return true;
  } catch (e) {
    console.warn('시세 예약을 만들지 못했어요: ' + e);
    return String((e && e.message) || e).slice(0, 160);
  }
}

function priceStatus_() {
  var raw = PropertiesService.getScriptProperties().getProperty(PRICE_STATUS_);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}

/** 시세를 받아 보유자산 시트에 쓰고 자산추이를 고쳐요. opts.minGap: 이 시간(ms) 안에 다시 부르면 쉬어요 */
function refreshPrices_(opts) {
  opts = opts || {};
  var props = PropertiesService.getScriptProperties(), last = Number(props.getProperty(PRICE_RUN_) || 0);
  if (opts.minGap && Date.now() - last < opts.minGap) {
    var old = priceStatus_() || { at: '', total: 0, ok: 0, failed: [], errors: [] };
    old.skipped = true;
    return old;
  }
  props.setProperty(PRICE_RUN_, String(Date.now()));
  var tHold = table_(SHEETS.HOLD);
  ensureColumns_(tHold, HOLD_FIELDS);
  var list = readObjects_(tHold, HOLD_FIELDS, 0).map(fromSheetHold_), want = {};
  list.forEach(function (h) { var k = MT.Assets.quoteKey(h); if (k) want[k] = 1; });
  var keys = Object.keys(want), got = keys.length ? fetchQuotes_(keys) : { quotes: {}, errors: [] };
  var now = MT.time.now(new Date());
  return withLock_(function () {
    var st = loadAssets_(); // 받는 동안 화면에서 고쳤을 수 있어 다시 읽어요
    if (keys.length) {
      try { sheetQuotes_(keys, got); } catch (e) { got.errors.push('구글 시세: ' + String((e && e.message) || e).slice(0, 120)); }
    }
    var r = MT.Assets.applyQuotes(st.state.holdings, got.quotes, now);
    writeHoldRows_(st.tables.hold, r.changed);
    var total = st.state.holdings.filter(function (h) { return !!MT.Assets.quoteKey(h); }).length;
    var status = { at: now, total: total, ok: r.ok, failed: r.failed, errors: got.errors.slice(0, 6) };
    props.setProperty(PRICE_STATUS_, JSON.stringify(status));
    snapshot_(st.state);
    if (r.changed.length) bump_();
    return status;
  });
}

/** 계좌·보유 자산만 읽기(거래내역은 읽지 않아 빨라요) */
function loadAssets_() {
  var tAcc = table_(SHEETS.ACC), tHold = table_(SHEETS.HOLD);
  ensureColumns_(tAcc, ACC_FIELDS); ensureColumns_(tHold, HOLD_FIELDS);
  var accounts = readObjects_(tAcc, ACC_FIELDS, 0).map(fromSheetAcc_), holdings = readObjects_(tHold, HOLD_FIELDS, 0).map(fromSheetHold_);
  fixIds_(tAcc, accounts); fixIds_(tHold, holdings);
  return { tables: { acc: tAcc, hold: tHold }, state: { accounts: accounts, holdings: holdings } };
}

/** 바뀐 줄들을 한 번에 써요. 사이에 낀 줄과 사용자가 더한 칸(수식 포함)은 그대로 둡니다 */
function writeHoldRows_(t, list) {
  var rows = list.filter(function (h) { return h._row >= 2; });
  list.filter(function (h) { return !(h._row >= 2); }).forEach(function (h) { h._row = writeObj_(t, HOLD_FIELDS, toSheetHold_(h), 0); });
  if (!rows.length) return;
  var lo = Math.min.apply(null, rows.map(function (h) { return h._row; })), hi = Math.max.apply(null, rows.map(function (h) { return h._row; }));
  var rg = t.sh.getRange(lo, 1, hi - lo + 1, t.width), vals = rg.getValues(), fs = rg.getFormulas();
  var out = vals.map(function (r, i) { return r.map(function (v, j) { return fs[i][j] ? fs[i][j] : (v instanceof Date ? v : cellIn_(v)); }); });
  rows.forEach(function (h) { var i = h._row - lo; out[i] = rowOf_(t, HOLD_FIELDS, toSheetHold_(h), vals[i], fs[i]); });
  rg.setValues(out);
}

// ---- 받기 ----------------------------------------------------------------------
/** keys: ['stock:005930', 'coin:BTC', 'gold:KRX', 'fx:USD', 'us:AAPL'] → { quotes: { key: { price, src } }, errors } */
function fetchQuotes_(keys) {
  var quotes = {}, errors = [], g = { stock: [], coin: [], gold: [], fx: [], us: [] }, gold = [], upbitBad = false;
  keys.forEach(function (k) { var i = k.indexOf(':'), kind = k.slice(0, i); if (g[kind]) g[kind].push(k.slice(i + 1)); });
  if (g.us.length && g.fx.indexOf('USD') < 0) g.fx.push('USD'); // 미국 주식은 달러 → 원
  function miss(kind) { return g[kind].filter(function (c) { return !quotes[kind + ':' + c]; }); }
  // 1차: 모든 곳에 한꺼번에
  var r1 = [];
  if (g.stock.length) r1.push({ url: NAVER_RT_ + g.stock.join(','), ref: 'https://finance.naver.com/', done: function (c, t) { stockPrices_(parseJson_(t), g.stock, quotes, '네이버'); } });
  if (g.coin.length) r1.push({ url: UPBIT_ + g.coin.map(function (s) { return 'KRW-' + s; }).join(','), done: function (c, t) { if (c === 200) upbitPrices_(parseJson_(t), quotes); else upbitBad = true; }, any: true });
  if (g.gold.length) GOLD_SRC_.forEach(function (url, i) { r1.push({ url: url, ref: 'https://m.stock.naver.com/', done: function (c, t) { gold[i] = goldFrom_(t); } }); });
  if (g.fx.length) r1.push({ url: FX_URL_, done: function (c, t) { fxPrices_(parseJson_(t), g.fx, quotes); } });
  fetchMany_(r1, errors);
  // 2차: 못 받은 것만 다른 곳에서
  var r2 = [];
  miss('stock').forEach(function (code) {
    r2.push({ url: NAVER_M_ + code + '/basic', ref: 'https://m.stock.naver.com/', done: function (c, t) { stockPrices_(parseJson_(t), [code], quotes, '네이버', code); } });
  });
  miss('coin').forEach(function (s) {
    if (upbitBad && g.coin.length > 1) r2.push({ url: UPBIT_ + 'KRW-' + s, done: function (c, t) { upbitPrices_(parseJson_(t), quotes); } });
    r2.push({ url: BITHUMB_ + s + '_KRW', done: function (c, t) { if (!quotes['coin:' + s]) bithumbPrice_(parseJson_(t), s, quotes); } });
  });
  fetchMany_(r2, errors);
  // 3차: 네이버 예전 주소
  var left = miss('stock');
  if (left.length) fetchMany_([{ url: NAVER_OLD_ + left.join(','), ref: 'https://finance.naver.com/', done: function (c, t) { stockPrices_(parseJson_(t), left, quotes, '네이버'); } }], errors);
  if (g.gold.length) {
    var gp = pickGold_(gold);
    if (gp) quotes['gold:KRX'] = { price: gp, src: 'KRX 금시장' };
  }
  return { quotes: quotes, errors: errors };
}

/** 여러 주소를 한꺼번에(병렬로) 받아 차례대로 done(코드, 글) 을 불러요. 200 이 아니면 x.any 일 때만 불러요 */
function fetchMany_(list, errors) {
  if (!list.length) return;
  var reqs = list.map(function (x) {
    var h = { 'User-Agent': UA_, 'Accept': 'application/json, text/plain, text/html, */*', 'Accept-Language': 'ko-KR,ko;q=0.9' };
    if (x.ref) h.Referer = x.ref;
    return { url: x.url, method: 'get', muteHttpExceptions: true, followRedirects: true, headers: h };
  });
  var res;
  try { res = UrlFetchApp.fetchAll(reqs); } catch (e) {
    // 한 곳이 아예 닿지 않으면 fetchAll 전체가 실패해요. 그때는 하나씩 받아요
    res = reqs.map(function (r) {
      try { return UrlFetchApp.fetch(r.url, { method: 'get', muteHttpExceptions: true, followRedirects: true, headers: r.headers }); }
      catch (e2) { errors.push(hostOf_(r.url) + ': ' + String((e2 && e2.message) || e2).slice(0, 100)); return null; }
    });
  }
  list.forEach(function (x, i) {
    var r = res && res[i], code = r ? r.getResponseCode() : 0, text = '';
    if (!r) return;
    if (code !== 200) { if (code !== 404 || !x.any) errors.push(hostOf_(x.url) + ' 응답 ' + code); if (!x.any) return; }
    try { text = r.getContentText(); } catch (e) { text = ''; }
    try { x.done(code, text); } catch (e) { errors.push(hostOf_(x.url) + ': 모양이 달라요'); }
  });
}
function hostOf_(url) { var m = /^https?:\/\/([^\/?]+)/.exec(url); return m ? m[1] : url; }
function parseJson_(t) { try { return JSON.parse(t); } catch (e) { return null; } }
function toNum_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  var n = Number(String(v == null ? '' : v).replace(/[,\s원]/g, ''));
  return isFinite(n) ? n : 0;
}
var PRICE_KEYS_ = ['closePrice', 'nv', 'now', 'currentPrice', 'tradePrice', 'nowPrice', 'price'];
/** 응답 안에서 종목 코드가 맞는 곳의 현재가를 찾아요(네이버 응답 모양이 조금 달라도 되게). only: 한 종목만 물었을 때 그 코드 */
function stockPrices_(j, codes, quotes, src, only) {
  if (!j) return;
  var want = {}, seen = 0;
  codes.forEach(function (c) { want[c] = 1; });
  function priceIn(o) { for (var i = 0; i < PRICE_KEYS_.length; i++) { var v = toNum_(o[PRICE_KEYS_[i]]); if (v > 0) return v; } return 0; }
  function walk(o, depth) {
    if (!o || typeof o !== 'object' || depth > 6 || seen > 2000) return;
    seen++;
    if (Array.isArray(o)) { o.forEach(function (x) { walk(x, depth + 1); }); return; }
    var code = String(o.itemCode || o.cd || o.code || o.symbolCode || o.stockCode || o.reutersCode || '').toUpperCase().replace(/^A(?=\d{6}$)/, '');
    if (code && want[code]) { var p = priceIn(o); if (p > 0 && !quotes['stock:' + code]) quotes['stock:' + code] = { price: p, src: src }; }
    Object.keys(o).forEach(function (k) { if (o[k] && typeof o[k] === 'object') walk(o[k], depth + 1); });
  }
  walk(j, 0);
  if (only && !quotes['stock:' + only] && !Array.isArray(j)) { var p0 = priceIn(j); if (p0 > 0) quotes['stock:' + only] = { price: p0, src: src }; }
}
function upbitPrices_(j, quotes) {
  (Array.isArray(j) ? j : []).forEach(function (x) {
    var m = /^KRW-(.+)$/.exec(String((x && x.market) || '')), p = toNum_(x && x.trade_price);
    if (m && p > 0) quotes['coin:' + m[1]] = { price: p, src: '업비트' };
  });
}
function bithumbPrice_(j, s, quotes) {
  var p = j && j.data ? toNum_(j.data.closing_price) : 0;
  if (p > 0) quotes['coin:' + s] = { price: p, src: '빗썸' };
}
function fxPrices_(j, list, quotes) {
  var r = j && j.rates, krw = r ? toNum_(r.KRW) : 0;
  if (!(krw > 0)) return;
  list.forEach(function (c) { var x = toNum_(r[c]); if (x > 0) quotes['fx:' + c] = { price: krw / x, src: '환율' }; });
}
/** 금 응답에서 값 후보들(앞에서부터) */
function goldFrom_(text) {
  if (!text) return [];
  var out = [], q = [parseJson_(text)], n = 0;
  while (q.length && n++ < 500) {
    var o = q.shift();
    if (!o || typeof o !== 'object') continue;
    if (!Array.isArray(o)) PRICE_KEYS_.concat(['closePriceRaw', 'tradePriceRaw']).forEach(function (k) { var v = toNum_(o[k]); if (v > 0) out.push(v); });
    Object.keys(o).forEach(function (k) { if (o[k] && typeof o[k] === 'object') q.push(o[k]); });
  }
  return out;
}
/** g당 값으로 그럴듯한 값 가운데, 다른 곳과 2% 안으로 맞는 값을 먼저(앞 순서의 곳부터). 맞는 곳이 없으면 앞 순서의 첫 값 */
function pickGold_(cands) {
  var ok = [];
  for (var i = 0; i < cands.length; i++) {
    var list = cands[i] || [];
    for (var j = 0; j < list.length; j++) if (list[j] >= GOLD_MIN_ && list[j] <= GOLD_MAX_) { ok.push({ src: i, v: list[j] }); break; }
  }
  for (var a = 0; a < ok.length; a++) {
    for (var b = 0; b < ok.length; b++) if (b !== a && Math.abs(ok[a].v - ok[b].v) <= ok[a].v * 0.02) return ok[a].v;
  }
  return ok.length ? ok[0].v : 0;
}

/** 아직 못 받은 국내 주식·미국 주식·환율을 '시세도우미' 시트의 GOOGLEFINANCE 로 찾아요(구글 금융은 조금 늦을 수 있어요) */
function sheetQuotes_(keys, got) {
  var q = got.quotes, need = [], usd = {};
  keys.forEach(function (k) {
    if (q[k]) return;
    var i = k.indexOf(':'), kind = k.slice(0, i), code = k.slice(i + 1);
    if (kind === 'stock') need.push(['KRX:' + code, k]);
    else if (kind === 'us') need.push([code, k]);
    else if (kind === 'fx') need.push(['CURRENCY:' + code + 'KRW', k]);
  });
  var hasUs = keys.some(function (k) { return k.indexOf('us:') === 0; });
  if (hasUs && !q['fx:USD']) need.push(['CURRENCY:USDKRW', 'fx:USD']);
  if (need.length) {
    var vals = sheetFinance_(need.map(function (x) { return x[0]; }));
    need.forEach(function (x) {
      var v = vals[x[0]];
      if (!(v > 0) || q[x[1]]) return;
      if (x[1].indexOf('us:') === 0) usd[x[1]] = v; else q[x[1]] = { price: v, src: '구글' };
    });
  }
  // 그래도 없는 환율은 설정 탭의 환율로
  var rates = settings_().rates;
  keys.concat(hasUs ? ['fx:USD'] : []).forEach(function (k) {
    var c = k.indexOf('fx:') === 0 ? k.slice(3) : '';
    if (c && !q[k] && rates[c] > 0) q[k] = { price: rates[c], src: '설정 환율', guess: true }; // 어림값: 전에 받아 둔 값이 있으면 그 값을 그대로 둬요
  });
  Object.keys(usd).forEach(function (k) { if (q['fx:USD']) q[k] = { price: usd[k] * q['fx:USD'].price, src: '구글', guess: q['fx:USD'].guess }; });
}
/** 숨긴 '시세도우미' 시트에 GOOGLEFINANCE 수식을 두고 값을 읽어요. 처음 넣은 수식은 계산되는 데 몇 초 걸려서, 넣은 뒤 잠깐씩 기다렸다가 다시 읽어요 */
var GF_NOTE_ = '보유자산 시세를 못 받을 때 쓰는 예비 값이에요(코스피·코스닥). 지워도 다시 만들어져요.';
function sheetFinance_(queries) {
  var out = {};
  queries = queries.filter(function (x) { return /^[A-Z0-9.:\-]{1,24}$/.test(x); });
  if (!queries.length) return out;
  var ss = ss_(), sh = ss.getSheetByName(GF_SHEET_);
  if (!sh) {
    sh = ss.insertSheet(GF_SHEET_);
    sh.getRange(1, 1, 1, 3).setValues([['찾는 것', '값', '설명']]).setFontWeight('bold').setBackground('#d5dbe0');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat(T_);
    try { sh.hideSheet(); } catch (e) { /* 숨기지 못해도 괜찮아요 */ }
  }
  function read() {
    var last = sh.getLastRow();
    return last >= 2 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
  }
  // 국내 주식은 코스피('KRX:')로 찾고, 없으면 코스닥('KOSDAQ:')으로
  function formula(x) {
    var kr = x.indexOf('KRX:') === 0 ? 'IFERROR(GOOGLEFINANCE("KOSDAQ:' + x.slice(4) + '"),"")' : '""';
    return '=IFERROR(GOOGLEFINANCE("' + x + '"),' + kr + ')';
  }
  var vals = read(), have = {}, fresh = 0;
  vals.forEach(function (r, i) {
    var k = String(r[0]).trim();
    have[k] = 1;
    // 예전 수식(코스피만 찾던 것)으로 값이 안 나오던 줄은 새 수식으로 바꿔요
    if (k.indexOf('KRX:') === 0 && queries.indexOf(k) >= 0 && !(r[1] > 0) && String(r[2]) !== GF_NOTE_) { sh.getRange(i + 2, 2, 1, 2).setValues([[formula(k), GF_NOTE_]]); fresh++; }
  });
  var add = queries.filter(function (x) { return !have[x]; });
  if (add.length) {
    var at = Math.max(sh.getLastRow(), 1) + 1;
    if (sh.getMaxRows() < at + add.length - 1) sh.insertRowsAfter(sh.getMaxRows(), add.length + 20);
    sh.getRange(at, 1, add.length, 3).setValues(add.map(function (x) {
      return [x, formula(x), GF_NOTE_];
    }));
    fresh += add.length;
  }
  if (fresh) {
    for (var t = 0; t < 4; t++) {
      if (t) Utilities.sleep(500 * t);
      SpreadsheetApp.flush();
      vals = read();
      var ok = {};
      vals.forEach(function (r) { if (typeof r[1] === 'number' && r[1] > 0) ok[String(r[0]).trim()] = 1; });
      if (queries.every(function (x) { return ok[x]; })) break;
    }
  }
  vals.forEach(function (r) { var k = String(r[0]).trim(), v = r[1]; if (k && typeof v === 'number' && v > 0 && !(k in out)) out[k] = v; });
  return out;
}

// ---------------------------------------------------------------------------
// 한 번만 하는 정리
// ---------------------------------------------------------------------------
// 12월 16일 전 버전이 롯데카드 앱 '이용금액' 목록 캡처를 잘못 읽어 넣은 거래를, 새 버전이 처음 돌 때 한 번만 지워요
// (setup 을 돌리거나 대시보드를 처음 열 때). 지운 줄은 '지운 거래' 시트에 그대로 남겨서 필요하면 되살릴 수 있어요.
var FIX_KEY_ = 'FIX_OLD_LIST_1216', FIX_TRIES_ = 'FIX_OLD_LIST_TRIES', FIXING_ = false, BACKUP_SHEET_ = '지운 거래';

function oneTimeFix_() {
  if (FIXING_) return null;
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(FIX_KEY_)) return null;
  FIXING_ = true;
  try {
    return withLock_(function () {
      if (props.getProperty(FIX_KEY_)) return null; // 다른 실행이 먼저 했어요
      var res = removeOldListJunk_();
      props.setProperty(FIX_KEY_, JSON.stringify(res));
      return res;
    });
  } catch (e) {
    // 잠깐 막혀도 다음에 다시 해요. 세 번 실패하면 그만둬요(화면이 계속 느려지지 않게).
    var n = Number(props.getProperty(FIX_TRIES_) || 0) + 1;
    props.setProperty(FIX_TRIES_, String(n));
    if (n >= 3) props.setProperty(FIX_KEY_, JSON.stringify({ removed: 0, error: String((e && e.message) || e).slice(0, 200), shown: true }));
    console.warn('예전 줄 정리 실패: ' + e);
    return null;
  } finally {
    FIXING_ = false;
  }
}

function removeOldListJunk_() {
  var st = loadState_({});
  var junk = MT.Importer.oldListJunk(st.state);
  var res = { removed: 0, at: MT.time.now(new Date()), shown: true };
  if (!junk.length) return res;
  backupTxRows_(st.tables.tx, junk, '예전 버전이 롯데카드 이용금액 캡처를 잘못 읽어 넣은 줄');
  var u = MT.Ledger.dropImported(st.state, junk, new Date());
  persistChanges_(st, null, u.changed);
  junk.forEach(function (t) { deleteRowById_(st.tables.tx, t.id); });
  snapshot_(st.state);
  bump_();
  res.removed = junk.length;
  res.cards = u.changed.accounts.map(function (a) { return a.name; });
  res.shown = false;
  return res;
}

/** 지우기 전에 줄을 '지운 거래' 시트에 그대로 옮겨 적어요. 머리글은 거래내역과 같고 지운 시각·이유를 덧붙여요. */
function backupTxRows_(t, txs, reason) {
  var ss = ss_(), sh = ss.getSheetByName(BACKUP_SHEET_);
  var head = t.header.slice(0, t.width).concat(['지운 시각', '지운 이유']);
  if (!sh) {
    sh = ss.insertSheet(BACKUP_SHEET_);
    if (sh.getMaxColumns() < head.length) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#d5dbe0');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), head.length).setNumberFormat(T_);
  }
  var width = Math.max(head.length, sh.getLastColumn());
  if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
  var now = MT.time.now(new Date());
  var rows = txs.map(function (x) {
    var r = findRow_(t, x.id);
    var vals = r ? t.sh.getRange(r, 1, 1, t.width).getValues()[0].map(function (v) { return v instanceof Date ? cellOut_(v) : cellIn_(v); })
      : rowOf_(t, TX_FIELDS, toSheetTx_(x), null);
    var row = vals.concat([now, reason]);
    while (row.length < width) row.push('');
    return row.slice(0, width);
  });
  var at = sh.getLastRow() + 1;
  if (sh.getMaxRows() < at + rows.length - 1) sh.insertRowsAfter(sh.getMaxRows(), at + rows.length - 1 - sh.getMaxRows() + 50);
  sh.getRange(at, 1, rows.length, width).setValues(rows);
}

function fixText_(r) {
  return '예전 버전이 롯데카드 캡처를 잘못 읽어 넣은 거래 ' + r.removed + '건을 지웠어요' +
    (r.cards && r.cards.length ? ' (' + r.cards.join(', ') + ' 미결제액도 되돌렸어요)' : '') + '. 지운 줄은 시트의 \'' + BACKUP_SHEET_ + '\' 탭에 남겨 뒀어요.';
}

/** 정리한 결과를 대시보드에 한 번만 알려요 */
function fixNotice_() {
  var props = PropertiesService.getScriptProperties(), raw = props.getProperty(FIX_KEY_), r = null;
  if (!raw) return '';
  try { r = JSON.parse(raw); } catch (e) { return ''; }
  if (!r || r.shown || !r.removed) return '';
  r.shown = true;
  props.setProperty(FIX_KEY_, JSON.stringify(r));
  return fixText_(r);
}

// ---------------------------------------------------------------------------
// 작은 도우미
// ---------------------------------------------------------------------------
var LOCK_DEPTH_ = 0;
function withLock_(fn) {
  if (LOCK_DEPTH_ > 0) return fn(); // 같은 실행 안에서 이미 잠갔어요
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('잠시 뒤 다시 시도해 주세요 (다른 기록을 저장하는 중이에요).');
  LOCK_DEPTH_++;
  try { return fn(); } finally { LOCK_DEPTH_--; lock.releaseLock(); }
}
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function num_(v) { if (typeof v === 'number') return isFinite(v) ? v : 0; var n = Number(String(v == null ? '' : v).replace(/[^\d.\-]/g, '')); return isFinite(n) ? n : 0; }
function won_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '원'; }
function randomKey_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 20); }
function esc_(s) { return String(s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function strip_(o) {
  var r = {};
  Object.keys(o).forEach(function (k) { if (k.charAt(0) !== '_') r[k] = o[k] instanceof Date ? cellOut_(o[k]) : o[k]; });
  return r;
}
function ver_() { return PropertiesService.getScriptProperties().getProperty('VERSION') || '0'; }
function bump_() { PropertiesService.getScriptProperties().setProperty('VERSION', String(Date.now())); }
function monthsAgo_(n) { var p = MT.time.kst(new Date()), y = p.y, m = p.m - n; while (m < 1) { m += 12; y--; } return y + '-' + MT.time.pad(m) + '-01'; }
function webUrl_() { return PropertiesService.getScriptProperties().getProperty('WEB_URL') || ''; }
function rememberUrl_() {
  try {
    var u = ScriptApp.getService().getUrl();
    if (u && /\/exec$/.test(u) && u !== webUrl_()) PropertiesService.getScriptProperties().setProperty('WEB_URL', u);
  } catch (e) { /* 배포 전에는 주소가 없습니다 */ }
}

  // ===========================================================================
  // 직접 방식의 이음매 — build.mjs 가 이 글을 MTEngine 함수 안(server.js 바로 뒤)에 끼워 넣어요.
  // 그래서 server.js 의 함수(api, setup, handleIngest_ …)와 변수(CACHE_ …)를 그대로 부를 수 있어요.
  // 한 요청의 흐름: 시트를 읽어 사본을 만들고(pull) → 휴대폰이 넣어 둔 알림을 장부에 적고 → 요청을 처리하고 → 한 번에 보내요(push).
  // 읽은 뒤에 다른 기기가 먼저 저장했으면 보낸 것은 하나도 적히지 않아요(gas.js 의 저장 순서표). 그때는 새로 읽어서 처음부터 다시 해요.
  // ===========================================================================
  var INBOX_ = '받은알림', INBOX_HEAD_ = ['받은시각', '앱', '꾸러미', '제목', '내용'], INBOX_MAX_ = 300;
  // 휴대폰이 알림을 붙일 때마다 탭에 줄이 하나씩 늘어요(읽은 줄은 비우기만 하니까). 많이 늘면 아래쪽 빈 줄을 잘라 내요
  var INBOX_FAT_ = 3000, INBOX_KEEP_ = 1000, inboxFat_ = false;

  /** 실행마다 새로 시작하는 Apps Script 와 달리 여기는 계속 살아 있어서, 요청마다 기억해 둔 것을 비워요 */
  function resetRun_() { reading_ = null; G.begin(); CACHE_.settings = null; CACHE_.ss = null; CACHE_.tz = null; LOCK_DEPTH_ = 0; FIXING_ = false; }

  // 직접 방식은 열쇠(보기키·수집토큰)를 쓰지 않아요. 시트의 설정 탭에서 지워져 있어도 그대로 돌게 해요
  var settings0_ = settings_;
  settings_ = function () { var c = settings0_(); if (!c.viewKey) c.viewKey = 'direct'; if (!c.token) c.token = 'direct'; return c; };

  // 시트가 통째로 이 기기에 와 있으니 알림을 적을 때도 거래를 다 봐요
  // (최근 것만 보면, 예전에 산 할부와 지난 내역 수백 줄 앞에 적힌 같은 거래를 놓쳐요)
  RECENT_ = 0;
  // 밀린 알림을 차례로 적는 동안은 한 번 읽은 거래·계좌를 이어서 써요(한 건마다 시트 전부를 다시 읽으면 몇천 줄짜리 가계부에서 느려요)
  var reading_ = null, loadState0_ = loadState_;
  loadState_ = function (opts) {
    if (!reading_ || !opts || opts.recent !== RECENT_) return loadState0_(opts);
    return reading_.st || (reading_.st = loadState0_(opts));
  };

  function open_(sheetId) {
    resetRun_();
    G.pull(sheetId);
    if (!G.book().getSheetByName(SHEETS.SET)) setup();   // 새 시트(또는 설정 탭을 지운 시트)면 탭·머리글·기본 분류를 만들어요
    checkHeads_();
    ensureInbox_();
  }
  /** 시트 맨 윗줄(머리글)이나 탭 이름이 바뀌었으면 멈추고 알려요. 그대로 읽으면 빈 가계부로 보이고 새 거래가 엉뚱한 곳에 적혀요. 온 알림은 받은알림에서 기다려요 */
  function checkHeads_() {
    var WAIT = '그동안 온 알림은 기다렸다가 적어요.';
    function headOf(sh) { return sh.getLastRow() < 1 ? [] : sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(function (v) { return String(v).trim(); }); }
    function hits(head, fields) { return fields.filter(function (f) { return head.indexOf(f[1]) >= 0; }).length; }
    var ours = Object.keys(SHEETS).map(function (k) { return SHEETS[k]; });
    [[SHEETS.TX, TX_FIELDS], [SHEETS.ACC, ACC_FIELDS], [SHEETS.HOLD, HOLD_FIELDS], [SHEETS.RULE, RULE_FIELDS], [SHEETS.CAT, CAT_FIELDS], [SHEETS.HIST, HIST_FIELDS], [SHEETS.LOG, LOG_FIELDS]].forEach(function (x) {
      var sh = ss_().getSheetByName(x[0]);
      if (!sh) {
        var moved = ss_().getSheets().filter(function (s) { return ours.indexOf(s.getName()) < 0 && !/지운/.test(s.getName()) && hits(headOf(s), x[1]) === x[1].length; })[0];
        if (moved) throw G.fail('head', '구글 시트의 ‘' + x[0] + '’ 탭 이름이 ‘' + moved.getName() + '’로 바뀌었어요. ‘' + x[0] + '’로 되돌려 주세요. ' + WAIT);
        return;   // 탭을 지웠으면 새로 만들어요
      }
      var head = headOf(sh);
      if (!head.length || hits(head, x[1]) >= 2) return;   // 텅 빈 탭은 머리글을 새로 적어요
      throw G.fail('head', '구글 시트 ‘' + x[0] + '’ 탭의 맨 윗줄이 바뀌어서 읽을 수 없어요. 맨 위에 넣은 줄은 지우고, 지운 윗줄(' + x[1][0][1] + ' · ' + x[1][1][1] + ' …)은 되돌려 주세요. ' + WAIT);
    });
  }

  /** 휴대폰 앱이 알림을 넣어 두는 숨긴 탭. 받은시각은 1970년부터 센 밀리초(숫자)예요 */
  function ensureInbox_() {
    var ss = ss_(), sh = ss.getSheetByName(INBOX_);
    if (sh) return sh;
    sh = ss.insertSheet(INBOX_);
    sh.getRange(1, 1, 1, INBOX_HEAD_.length).setValues([INBOX_HEAD_]).setFontWeight('bold').setBackground('#d5dbe0');
    sh.setFrozenRows(1);
    try { sh.hideSheet(); } catch (e) { /* 숨기지 못해도 괜찮아요 */ }
    return sh;
  }

  /** 알림을 보낸 앱. 휴대폰이 보여 주는 이름으로 어느 회사인지 모르면(이름이 영어이거나 바뀐 것) 꾸러미 이름을 써요 */
  function appOf_(r) {
    var nm = String(r[1] == null ? '' : r[1]).trim(), pkg = String(r[2] == null ? '' : r[2]).trim();
    return !MT.appHint(nm) && MT.appHint(pkg) ? pkg : nm;
  }

  /**
   * 받은 알림을 차례로 읽어 장부에 적고, 읽은 데까지 비워요(줄을 지우지 않아서 그사이 새로 붙은 알림과 엇갈리지 않아요).
   * 한 번에 INBOX_MAX_ 건까지: 더 밀려 있으면 다음에 열 때 이어서 읽어요. 돌려줌: 읽은 건수
   */
  function processInbox_() {
    var sh = ss_().getSheetByName(INBOX_);
    if (!sh) return 0;
    var last = sh.getLastRow(), w = INBOX_HEAD_.length;
    inboxFat_ = sh.getMaxRows() > INBOX_FAT_ && last <= INBOX_MAX_; // 밀린 알림이 많을 때는 건드리지 않아요
    if (last < 2) return 0;
    var rows = sh.getRange(2, 1, last - 1, w).getValues(), token = settings_().token, done = 0, upto = 0;
    reading_ = {};
    for (var i = 0; i < rows.length && done < INBOX_MAX_; i++) {
      upto = i + 1;
      var r = rows[i], title = String(r[3] == null ? '' : r[3]).trim(), body = String(r[4] == null ? '' : r[4]).trim();
      if (!title && !body) continue;   // 이미 읽어 비운 줄
      var text = body;
      if (title && text.indexOf(title) !== 0) text = title + '\n' + text;
      var at = Number(r[0]);
      var got = takeNoti_({ token: token, text: text, title: title, app: appOf_(r), source: '휴대폰', at: at > 0 ? at : 0 });
      if (got.error === 'failed') reading_ = {};   // 적다가 잘못된 것이 있으면 시트에 적힌 대로 다시 읽어요
      done++;
    }
    reading_ = null;
    sh.getRange(2, 1, upto, w).setValues(rows.slice(0, upto).map(function () { return INBOX_HEAD_.map(function () { return ''; }); }));
    return done;
  }

  /**
   * 예전 가계부의 계좌 a 와 같은 계좌가 이 가계부에 이미 있는지(새 앱이 알림을 먼저 받아 스스로 만들어 둔 것 등).
   * 계좌번호가 같거나, 같은 곳·같은 종류이면서 이름이 같거나 한쪽에 번호가 없는 것. 여럿이라 모르겠으면 null(따로 넣어요)
   */
  function sameAcc_(list, a, taken) {
    function num(k) { return !!String(k).split('|')[1]; }
    var keys = (Array.isArray(a.keys) ? a.keys : []).map(String), inst = str_(a.institution), name = str_(a.name).trim();
    var free = list.filter(function (x) { return !taken[x.id] && x.kind === a.kind; });
    var hit = free.filter(function (x) { return x.keys.some(function (k) { return num(k) && keys.indexOf(k) >= 0; }); })[0];
    if (hit) return hit;
    var near = free.filter(function (x) { return x.institution === inst && (x.name === name || (inst && !(x.keys.some(num) && keys.some(num)))); });
    return near.filter(function (x) { return x.name === name; })[0] || (near.length === 1 ? near[0] : null);
  }
  /** 때(분). 두 앱이 같은 알림을 함께 적으면 몇 분 다를 수 있어서 견줄 때 써요 */
  function minutes_(s) { var m = /^(\d{4})-(\d\d)-(\d\d)(?: (\d\d):(\d\d))?/.exec(str_(s)); return m ? Date.UTC(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0)) / 60000 : 0; }

  /**
   * 예전 가계부(구글 시트에 코드를 붙여 쓰던 것)의 기록을 이 가계부로 옮겨요. 화면이 예전 가계부에서 받아 온 data 를 넘겨줘요.
   * 같은 ID 는 다시 넣지 않아서 여러 번 해도 겹치지 않아요. 두 가계부가 함께 알림을 받던 때가 있어도 두 벌이 되지 않게,
   * 같은 계좌는 하나로 잇고 같은 거래·같은 종목은 넣지 않아요. 돌려줌: 새로 넣은 수(same: 이미 있어서 넣지 않은 거래)
   */
  function importOld_(payload) {
    var d = (payload && payload.data) || {}, res = { txs: 0, accounts: 0, holdings: 0, rules: 0, days: 0, same: 0 };
    function isId(x) { return typeof x === 'string' && /^[\w-]{3,60}$/.test(x); }
    withLock_(function () {
      // 분류부터(거래의 구분이 분류를 따라가요): 같은 이름은 예산·순서만 맞추고, 없는 분류는 더해요
      var tCat = table_(SHEETS.CAT), byName = {};
      ensureColumns_(tCat, CAT_FIELDS);
      readObjects_(tCat, CAT_FIELDS, 0).forEach(function (c) { byName[str_(c.name).trim()] = c; });
      (d.categories || []).slice(0, 200).forEach(function (c) {
        var name = str_(c && c.name).trim().slice(0, 40);
        if (!name) return;
        var obj = { name: name, type: /^(수입|이체)$/.test(str_(c.type)) ? c.type : '지출', budget: num_(c.budget), order: num_(c.order) };
        byName[name] = { _row: writeObj_(tCat, CAT_FIELDS, obj, byName[name] ? byName[name]._row : 0) };
      });
      var st = loadState_({}), catType = {};
      st.state.categories.forEach(function (c) { catType[c.name] = c.type; });
      // 계좌: 같은 계좌가 이미 있으면 거기에 이어요. 이은 것은 기억해 두어서(시스템 탭) 다음에 또 가져와도 잔액을 두 번 더하지 않아요
      var props = PropertiesService.getScriptProperties(), accBy = {}, joinTo = {}, taken = {}, joined = [], adding = [], nameTo = {};
      try { joinTo = JSON.parse(props.getProperty('OLD_ACCOUNTS') || '{}') || {}; } catch (e) { joinTo = {}; }
      st.state.accounts.forEach(function (a) { accBy[a.id] = a; });
      var olds = (d.accounts || []).slice(0, 500).filter(function (a) { return a && isId(a.id); });
      olds.forEach(function (a) { if (accBy[a.id]) taken[a.id] = 1; else if (accBy[joinTo[a.id]]) taken[joinTo[a.id]] = 1; else delete joinTo[a.id]; });
      olds.forEach(function (a) {
        if (accBy[a.id] || joinTo[a.id]) return;
        var same = sameAcc_(st.state.accounts, a, taken);
        if (same) { joinTo[a.id] = same.id; taken[same.id] = 1; joined.push({ a: a, b: same, twice: 0 }); }
        else { accBy[a.id] = 1; adding.push(a); }
      });
      var touched = { txs: [], accounts: [] };
      joined.forEach(function (j) {
        var a = j.a, b = j.b, was = b.name;
        (Array.isArray(a.keys) ? a.keys : []).forEach(function (k) { if (b.keys.indexOf(String(k)) < 0) b.keys.push(String(k)); });
        var x = fromSheetAcc_({ name: a.name, kind: a.kind, balance: 0, include: a.include, institution: a.institution, balanceAt: '', keys: '', memo: a.memo, id: a.id, payDay: a.payDay, cycleStart: a.cycleStart, payFrom: a.payFrom, monthly: a.monthly });
        ['payDay', 'cycleStart', 'payFrom', 'monthly'].forEach(function (k) { if (!b[k]) b[k] = x[k]; });
        if (b.memo === '알림으로 자동 추가') { b.name = x.name; b.memo = x.memo; b.include = x.include; }   // 앱이 스스로 만든 것이면 예전에 정해 둔 이름·표시로
        if (b.name !== was) st.state.txs.forEach(function (t) { if (t.accountId === b.id && t.accountName !== b.name) { t.accountName = b.name; touched.txs.push(t); } });
        nameTo[x.name] = b.name;
        touched.accounts.push(b);
      });
      adding.forEach(function (a) {
        var acc = fromSheetAcc_({ name: a.name, kind: a.kind, balance: a.balance, include: a.include !== false, institution: a.institution, balanceAt: a.balanceAt,
          keys: (Array.isArray(a.keys) ? a.keys : []).join(', '), memo: a.memo, id: a.id, payDay: a.payDay, cycleStart: a.cycleStart, payFrom: nameTo[str_(a.payFrom)] || a.payFrom, monthly: a.monthly, setAt: a.setAt });
        acc._row = writeObj_(st.tables.acc, ACC_FIELDS, toSheetAcc_(acc), 0);
        st.state.accounts.push(acc); res.accounts++;
      });
      if (Object.keys(joinTo).length) props.setProperty('OLD_ACCOUNTS', JSON.stringify(joinTo));
      // 거래(날짜순). 두 가계부가 같은 알림을 함께 적은 것(같은 계좌·방향·금액, 3분 안)은 넣지 않아요
      var txHave = {}, fromOld = {}, pool = {}, sameAs = {};
      /** 거래가 함께 바꾼 계좌('계좌ID:금액;…')도 이은 계좌로 옮겨 적어요. 이어진 계좌가 없는 것은 빼요 */
      function sideTo(v) {
        return str_(v).split(';').map(function (x) {
          var c = x.lastIndexOf(':'), id = x.slice(0, c), now = joinTo[id] || id;
          return c > 0 && st.state.accounts.some(function (a) { return a.id === now; }) ? now + x.slice(c) : '';
        }).filter(String).join(';');
      }
      function txKey(t, acc) { return [t.dir, Math.round(num_(t.amount)), acc || 'i:' + str_(t.institution)].join('|'); }
      (d.txs || []).forEach(function (t) { if (t && isId(t.id)) fromOld[t.id] = 1; });
      st.state.txs.forEach(function (t) { txHave[t.id] = 1; if (!fromOld[t.id]) { var k = txKey(t, t.accountId); (pool[k] || (pool[k] = [])).push(t); } });
      var fresh = [];
      (d.txs || []).slice(0, 50000).forEach(function (t) {
        if (!t || !isId(t.id) || txHave[t.id] || !/^\d{4}-\d{2}-\d{2}/.test(str_(t.date))) return;
        txHave[t.id] = 1;
        var to = joinTo[t.accountId] || '', list = pool[txKey(t, to || t.accountId)] || [], at = minutes_(t.date);
        for (var i = 0; i < list.length; i++) {
          if (Math.abs(minutes_(list[i].date) - at) > 3) continue;
          var twin = list.splice(i, 1)[0];
          sameAs[t.id] = twin.id; res.same++;
          joined.forEach(function (j) { if (j.b.id === twin.accountId && twin.status !== MT.Ledger.VOID) j.twice += twin.dir === 'in' ? num_(twin.amount) : -num_(twin.amount); });
          return;
        }
        fresh.push(fromSheetTx_({ date: t.date, type: t.type, category: t.category, merchant: t.merchant, amount: t.amount, dir: t.dir, accountName: to && accBy[to] ? accBy[to].name : t.accountName, institution: t.institution,
          balance: t.balance == null ? '' : t.balance, installment: t.installment, memo: t.memo, status: t.status, source: t.source, raw: t.raw, created: t.created, locked: t.locked === true,
          pair: t.pair, accountId: to || t.accountId, kind: t.kind, id: t.id, side: sideTo(t.side) }, catType));
      });
      fresh.forEach(function (t) { if (t.pair && sameAs[t.pair]) t.pair = sameAs[t.pair]; });
      // 이은 계좌의 잔액: 직접 맞춘 값이나 더 새로 안 은행 잔액이 있으면 그대로, 아니면 예전 잔액에 새 가계부에만 있는 거래를 더해요
      joined.forEach(function (j) {
        var a = j.a, b = j.b, was = num_(a.balance);
        if (b.setAt || b.kind === '체크카드') return;
        if (b.kind === '신용카드') b.balance = Math.max(0, was + b.balance + j.twice);   // 갚을 돈이라 나간 거래가 더해져 있어요
        else if (st.state.txs.some(function (t) { return t.accountId === b.id && t.balance != null && t.balance !== ''; })) { if (str_(a.balanceAt) > b.balanceAt) b.balance = was; else return; }
        else b.balance = was + b.balance - j.twice;
        if (str_(a.balanceAt) > b.balanceAt) b.balanceAt = str_(a.balanceAt);
        b.setAt = str_(a.setAt);
      });
      persistChanges_(st, null, touched);
      fresh.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
      appendTxs_(st, fresh);
      st.state.txs = st.state.txs.concat(fresh);
      res.txs = fresh.length;
      // 보유 자산
      var hHave = {}, newH = [];
      function hKey(h) { return ['k', h.group, h.type, h.code || h.name].join('|'); }
      st.state.holdings.forEach(function (h) { hHave[h.id] = hHave[hKey(h)] = 1; });
      (d.holdings || []).slice(0, 500).forEach(function (h) {
        if (!h || !isId(h.id) || hHave[h.id]) return;
        var x = fromSheetHold_(h);
        if (hHave[hKey(x)]) return;   // 같은 계좌의 같은 종목이 이미 있으면 지금 것을 그대로 둬요
        hHave[h.id] = 1;
        newH.push(x);
      });
      if (newH.length) {
        var tH0 = st.tables.hold, at0 = appendRows_(tH0, HOLD_FIELDS, newH.map(function (h) { return rowOf_(tH0, HOLD_FIELDS, toSheetHold_(h), null); }));
        newH.forEach(function (h, i) { h._row = at0 + i; });
        st.state.holdings = st.state.holdings.concat(newH);
      }
      res.holdings = newH.length;
      // 분류 규칙(같은 낱말은 덮어써요)
      (d.rules || []).slice(0, 2000).forEach(function (r) {
        if (!r || !r.keyword || !r.category || !catType[r.category]) return;
        saveRule_({ keyword: str_(r.keyword).slice(0, 60), category: r.category, dir: r.dir === 'in' || r.dir === 'out' ? r.dir : 'any', memo: str_(r.memo).slice(0, 100) });
        res.rules++;
      });
      // 자산추이: 날짜가 겹치지 않는 날만 더해 날짜순으로 다시 적어요
      var tHist = table_(SHEETS.HIST), seen = {}, all = [];
      ensureColumns_(tHist, HIST_FIELDS);
      function day(h, own) {
        var k = str_(h && h.date).slice(0, 10);
        if (!/^\d{4}-\d{2}-\d{2}$/.test(k) || seen[k]) return;
        seen[k] = 1;
        all.push({ date: k, assets: num_(h.assets), liabilities: num_(h.liabilities), net: num_(h.net), hold: h.hold === '' || h.hold == null ? '' : num_(h.hold) });
        if (!own) res.days++;
      }
      readObjects_(tHist, HIST_FIELDS, 0).forEach(function (h) { day(h, true); });
      (d.history || []).slice(0, 5000).forEach(function (h) { day(h, false); });
      if (res.days) {
        all.sort(function (a, b) { return a.date < b.date ? -1 : 1; });
        var lastH = tHist.sh.getLastRow();
        if (lastH >= 2) tHist.sh.getRange(2, 1, lastH - 1, tHist.width).setValues(tHist.sh.getRange(2, 1, lastH - 1, tHist.width).getValues().map(function (r) { return r.map(function () { return ''; }); }));
        appendRows_(tHist, HIST_FIELDS, all.map(function (h) { return rowOf_(tHist, HIST_FIELDS, h, null); }));
      }
      // 설정: 이 가계부에 아직 정하지 않은 것만
      var cfg = settings_(), s0 = d.settings || {}, sd = parseInt(s0.monthStartDay, 10);
      if (s0.myName && !cfg.myName) saveSetting_('내이름', str_(s0.myName).slice(0, 40));
      if (sd >= 1 && sd <= 28 && cfg.monthStartDay === 1) saveSetting_('월시작일', String(sd));
      if (s0.spayCard && !cfg.spayCard) saveSetting_('삼성페이카드', (nameTo[str_(s0.spayCard)] || str_(s0.spayCard)).slice(0, 60));
      if (Array.isArray(s0.fixedHide) && s0.fixedHide.length && !cfg.fixedHide.length) saveSetting_('고정지출제외', s0.fixedHide.map(function (k) { return str_(k).replace(/[,\s]/g, '').slice(0, 80); }).filter(String).slice(0, 100).join(','));
      CACHE_.settings = null;
      st.state.settings = { myName: settings_().myName, monthStartDay: settings_().monthStartDay, spayCard: settings_().spayCard };
      snapshot_(st.state);
      bump_();
    });
    res.state = apiLoad_(payload || {});
    return res;
  }

  /** 결과에 '시트가 몇 번째 모습인지'(드라이브가 매기는 번호)를 붙여요. 화면은 이 번호가 달라지면 새로 받아요 */
  function stamp_(out, rev) {
    if (out && out.state && typeof out.state === 'object') out.state.version = rev;
    else if (out && out.txs && out.accounts) out.version = rev;
    return out;
  }
  var NO_SHEET_ = { readCapture: 1, findStocks: 1, cleanCaptures: 1 }; // 시트를 읽지 않아도 되는 요청
  var REPEAT_ = { load: 1, refreshPrices: 1, quoteStocks: 1 }; // 두 번 해도 괜찮은 요청(새로 적는 것이 없거나 같은 값을 다시 적어요)
  var TRIES_ = 5;
  // 적혔는지 모른 채 오류로 끝난 일 { key, own, part, out }. 같은 일을 또 부탁받으면(다시 누름, 앱이 저절로 다시 함) 먼저 적혔는지 봐요
  var unsure_ = null;

  /** 다른 기기와 엇갈렸을 때 잠깐 쉬었다가: 두 기기가 똑같이 다시 하다 또 부딪히지 않게 조금씩 다르게 쉬어요 */
  function rest_(n) { G.sleep(150 * n + Math.floor(Math.random() * 250)); }

  /** 화면이 부르는 입구. action·payload 는 server.js 의 api() 와 같아요 */
  function call(sheetId, action, payload) {
    payload = payload || {};
    if (!sheetId) throw G.fail('setup', '가계부 시트가 아직 없어요. 다시 로그인해 주세요.');
    if (action === 'version') return { version: G.revision(sheetId) };
    if (NO_SHEET_[action]) {
      resetRun_();
      if (action === 'findStocks') return findStocks_(payload);
      if (action === 'cleanCaptures') return { ok: cleanupCaptures_(ScriptApp.getOAuthToken()) === true };
      try { return readCapture_(payload); } catch (e) {
        // 로그인이 풀렸거나 권한이 없으면 화면이 알아보게(다시 로그인하고 이어서 해요). 저장 공간이 꽉 찬 것 같은 다른 까닭은 서버의 글 그대로
        if (e.http === 401 || e.http === 403) { var x = G.explain(e.http, e.body || ''); if (x.mt === 'auth' || x.mt === 'setup') throw x; }
        throw e;
      }
    }
    if (action === 'quoteStocks') {
      // 바로 받을 수 있는 시세로 다 되면 시트는 열지 않아요(웹에서는 네이버가 막혀 있어서 시트의 GOOGLEFINANCE 로 마저 찾아요)
      resetRun_();
      var direct = quoteStocks_(payload, true);
      if (!direct.left) return direct;
    }
    var rev = '', took = 0, kept = null, done = false, stuck = null;
    var key = REPEAT_[action] || action === 'importOld' ? '' : action + '\n' + JSON.stringify(payload);   // 가져오기는 ID 로 겹침을 알아봐서 또 해도 돼요
    for (var n = 1; ; n++) {
      var read = 0, out = null, opened = false;
      try {
        resetRun_();
        // 번호는 시트를 읽기 '전'에 봐요. 읽는 사이에 붙은 알림이나 다른 기기가 고친 것이 있으면 번호가 달라져서, 다음 확인 때 다시 받아요
        rev = G.revision(sheetId);
        // 화면이 들고 있는 모습과 번호가 같으면 시트를 읽지 않아요(빨리 열기)
        if (n === 1 && action === 'load' && payload.have && payload.api === API_VER_ && String(payload.have) === rev) return { same: true, version: rev };
        open_(sheetId); opened = true;
        if (key && unsure_ && unsure_.key === key) {
          if (unsure_.part || G.marked(unsure_.own)) { done = true; kept = unsure_.out || kept; }
          else unsure_ = null;   // 적히지 않은 것을 확인했어요
        }
        if (stuck) { out = apiLoad_(payload); G.drop(); out.notice = stuck.message; stamp_(out, rev); return out; }   // 적지는 못해도 지금 있는 기록은 보여 줘요
        inboxFat_ = false;
        read = processInbox_();
        if (done) { out = kept || {}; out.state = apiLoad_(payload); }   // 하려던 일은 이미 적혔어요. 새 모습만 읽어서 돌려줘요
        else out = action === 'importOld' ? importOld_(payload) : api(settings_().viewKey, action, payload);
        G.push();
        if (inboxFat_) G.trim(INBOX_, INBOX_KEEP_);
        took += read;
        stamp_(out, rev);
        if (took && out && typeof out === 'object') out.inbox = took;
        if (unsure_ && unsure_.key === key) unsure_ = null;
        return out;
      } catch (e) {
        var err = G.lost() || e, again = G.clashed() && n < TRIES_, part = opened && G.applied() > 0, own = G.unsure();
        G.drop();
        // 여는 중에 밀린 알림을 적지 못했으면(저장 공간이 꽉 참, 구글이 거절함) 적지 않고 읽기만 해서라도 보여 줘요
        if (!again && action === 'load' && !stuck && opened && !part && /^(full|denied|api|busy)$/.test(err.mt)) { stuck = err; continue; }
        if (!again) { if (key && (part || own || done)) unsure_ = { key: key, own: own, part: part || done, out: out || kept }; throw err; }
        // 앞부분은 적힌 뒤에(시세를 받으려고 중간에 한 번 보내요) 엇갈렸으면, 같은 일을 또 하면 두 번 적혀요
        if (part) { took += read; if (!REPEAT_[action]) { done = true; kept = out || kept; } }
        rest_(n);
      }
    }
  }

  /** 로그인한 뒤 처음: 이 계정에 가계부 시트가 있으면 그것을, 없으면 새로 만들어요 */
  function boot(opts) {
    opts = opts || {};
    var list = G.findLedgers(), title = opts.title || '실시간 가계부', created = false, id;
    if (!list.length) {
      // 표시가 붙은 시트가 없으면 이름으로도 찾아봐요: 만들자마자 끊겨서 표시를 못 붙인 것이 있으면 그것을 마저 써요
      list = G.findLedgers(title).slice(0, 1);
      if (!list.length) {
        id = G.createLedger(title); created = true;
        // 다른 기기가 거의 동시에 만들었으면 먼저 만든 것 하나만 쓰고, 방금 만든 빈 시트는 치워요
        var first = G.findLedgers(title)[0];
        if (first && first.id !== id) { list = [first]; created = false; G.trashFile(id); }
      }
      if (list.length) G.markLedger(list[0].id);
    }
    if (list.length) id = list[0].id;
    for (var n = 1; ; n++) {
      try { open_(id); G.push(); break; } catch (e) {
        var err = G.lost() || e, again = G.clashed() && n < TRIES_;
        G.drop();
        if (!again) throw err;
        rest_(n);
      }
    }
    return { sheetId: id, created: created, found: list.length, who: G.whoAmI(), url: 'https://docs.google.com/spreadsheets/d/' + id + '/edit' };
  }

  return { boot: boot, call: call, who: G.whoAmI, gas: G, MT: MT, stats: G.stats, inboxName: INBOX_, inboxHead: INBOX_HEAD_ };

}
// ===========================================================================
// 워커로 돌 때의 입구: 화면이 보낸 요청을 하나씩 차례로 처리해요.
// 워커 안에서는 기다렸다가 답을 받는(동기) 요청을 써도 화면이 멈추지 않아요. server.js 가 Apps Script 처럼 한 줄씩 차례로 돌 수 있는 까닭이에요.
// ===========================================================================
if (typeof self !== 'undefined' && typeof importScripts === 'function' && typeof XMLHttpRequest !== 'undefined') {
  (function () {
    var TOKEN = '';
    function http(q) {
      var x = new XMLHttpRequest();
      try {
        x.open(q.method, q.url, false);
        x.timeout = 45000;
        Object.keys(q.headers || {}).forEach(function (k) { try { x.setRequestHeader(k, q.headers[k]); } catch (e) { /* 브라우저가 막는 머리글은 건너뛰어요 */ } });
        if (q.contentType) x.setRequestHeader('Content-Type', q.contentType);
        x.send(q.body === null || q.body === undefined ? null : q.body);
        return { code: x.status, text: x.responseText };
      } catch (e) {
        return { code: 0, text: String((e && e.message) || e) };
      }
    }
    function uuid() {
      if (self.crypto && self.crypto.randomUUID) return self.crypto.randomUUID();
      var b = new Uint8Array(16), s = '';
      self.crypto.getRandomValues(b);
      for (var i = 0; i < 16; i++) s += (b[i] < 16 ? '0' : '') + b[i].toString(16);
      return s.slice(0, 8) + '-' + s.slice(8, 12) + '-' + s.slice(12, 16) + '-' + s.slice(16, 20) + '-' + s.slice(20);
    }
    // 서버 코드가 남기는 안내 글(log)은 버리고, 경고와 오류만 개발자 도구에 남겨요
    var quiet = { log: function () {}, warn: function (m) { self.console.warn(m); }, error: function (m) { self.console.error(m); } };
    var engine = MTEngine({ http: http, token: function () { return TOKEN; }, uuid: uuid, console: quiet });
    self.onmessage = function (ev) {
      var m = ev.data || {}, out;
      if (m.token) TOKEN = String(m.token);
      try {
        var v = m.op === 'boot' ? engine.boot(m.payload) : m.op === 'who' ? engine.who() : engine.call(m.sheetId, m.action, m.payload);
        out = { id: m.id, ok: true, v: v === undefined ? null : v };
      } catch (e) {
        out = { id: m.id, ok: false, e: String((e && e.message) || e), code: (e && e.mt) || '' };
      }
      self.postMessage(out);
    };
  })();
}

