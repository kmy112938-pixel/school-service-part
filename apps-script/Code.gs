// 스쿨서비스 파트 — 시트 저장 서버
// 스크립트 속성: SHEET_ID(시트 ID)
// 서비스: Google Sheets API(Sheets) — 없으면 탭을 하나씩 읽어 느려진다

const TZ = 'Asia/Seoul';
const SH = { tasks: '업무리스트', records: '업무기록', requests: '확인요청', news: '파트 소식', plans: '개선과제', lists: '목록', trash: '삭제한 업무' };
// 업무리스트 J~N: 주기 · 과제 번호 · 협의 · 협의 내용 · 하위 업무 / 목록 D: 과제(10대 과제 번호와 이름)
// 하위 업무는 한 줄에 하나: '[x] 끝난 일' / '[ ] 남은 일'
const COLS = { tasks: 14, records: 9, requests: 11, news: 5, plans: 6, trash: 16, lists: 4 };
const D_ = 'yyyy-mm-dd';
const FORMATS = {
  tasks: ['0', '0', '@', '@', '@', '@', D_, '@', '@', '@', '@', '@', '@', '@'],
  records: ['0', '0', '@', D_, '@', '@', '@', '@', '@'],
  requests: ['0', '0', '@', D_, '@', '@', '@', '@', '@', '@', '@'],
  news: [D_, '@', '@', '@', '@'],
  trash: ['0', '0', '@', '@', '@', '@', D_, '@', '@', '@', '@', '@', '@', '@', '@', '@']
};
const STATUSES = ['진행중', '대기', '보류', '완료'];

function doGet() {
  return ContentService.createTextOutput('OK');
}

function doPost(e) {
  const api = { getData: getData, addTask: addTask, editTask: editTask, setDue: setDue, setStatus: setStatus, setSubs: setSubs, deleteTask: deleteTask, addRecord: addRecord, updateRequest: updateRequest, addNews: addNews };
  let out;
  ROWS_ = {};
  try {
    const body = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(api, body.fn)) {
      out = { ok: false, error: '지원하지 않는 작업이에요.' };
    } else {
      out = { ok: true, data: api[body.fn].apply(null, Array.isArray(body.args) ? body.args : []) };
    }
  } catch (err) {
    out = { ok: false, error: (err && err.message) || '처리하지 못했어요.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function prop_(name) { return PropertiesService.getScriptProperties().getProperty(name) || ''; }

let SS_ = null;
function ss_() { return SS_ || (SS_ = SpreadsheetApp.openById(prop_('SHEET_ID'))); }
function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('시트에 ‘' + name + '’ 탭이 없어요.');
  return sh;
}
function str_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v).trim();
}
// '='로 시작하는 글이 수식이 되지 않게 한다
function text_(v) {
  const s = String(v === null || v === undefined ? '' : v).trim();
  return s.charAt(0) === '=' ? ' ' + s : s;
}
function id_(v) {
  const s = str_(v), n = Number(s);
  return s !== '' && isFinite(n) ? n : s;
}
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function date_(s) {
  const raw = String(s || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(raw)) throw new Error('날짜를 확인해 주세요.');
  const d = Utilities.parseDate(raw, TZ, 'yyyy-MM-dd');
  if (Utilities.formatDate(d, TZ, 'yyyy-MM-dd') !== raw) throw new Error('날짜를 확인해 주세요.');
  return d;
}

// 탭은 요청 한 번에 한 번만 읽고, 쓴 내용은 ROWS_에도 반영해 다시 읽지 않는다
let ROWS_ = {}, NO_BATCH_ = false;
// 2행부터 내용이 있는 행을 { r: 시트 행 번호, v: 값 }으로 읽는다
function rows_(kind) {
  if (!ROWS_[kind] && kind !== 'trash') loadAll_();
  if (ROWS_[kind]) return ROWS_[kind];
  const n = COLS[kind];
  return (ROWS_[kind] = sheet_(SH[kind]).getDataRange().getValues().slice(1)
    .map(function (v, i) {
      const row = v.slice(0, n);
      while (row.length < n) row.push('');
      return { r: i + 2, v: row };
    })
    .filter(function (x) { return x.v.some(function (c) { return str_(c) !== ''; }); }));
}
// 탭 여러 개를 한 번에 읽는다 (탭마다 따로 읽으면 하나에 0.4초쯤 걸린다)
function loadAll_() {
  if (NO_BATCH_ || typeof Sheets === 'undefined') return;
  const kinds = ['tasks', 'records', 'requests', 'news', 'plans', 'lists'].filter(function (k) { return !ROWS_[k]; });
  let ranges;
  try {
    ranges = Sheets.Spreadsheets.Values.batchGet(prop_('SHEET_ID'), {
      ranges: kinds.map(function (k) { return "'" + SH[k] + "'!A2:" + String.fromCharCode(64 + COLS[k]); }),
      valueRenderOption: 'UNFORMATTED_VALUE',
      dateTimeRenderOption: 'SERIAL_NUMBER'
    }).valueRanges;
  } catch (err) {
    NO_BATCH_ = true;
    console.warn('한 번에 읽기 실패: ' + err.message);
    return;
  }
  kinds.forEach(function (k, i) {
    const formats = FORMATS[k] || [];
    ROWS_[k] = (ranges[i].values || []).map(function (v, j) {
      const row = v.map(function (c, n) {
        return formats[n] === D_ && typeof c === 'number' ? new Date(Date.UTC(1899, 11, 30) + Math.floor(c) * 864e5).toISOString().slice(0, 10) : c;
      });
      while (row.length < COLS[k]) row.push('');
      return { r: j + 2, v: row };
    }).filter(function (x) { return x.v.some(function (c) { return str_(c) !== ''; }); });
  });
}
function nextId_(rows) {
  return rows.reduce(function (m, x) { return Math.max(m, Number(x.v[0]) || 0); }, 0) + 1;
}
// 글자 칸은 텍스트 서식으로 두어 '11.4' 같은 글이 숫자나 날짜로 바뀌지 않게 한다
function write_(kind, row, values) {
  const sh = sheet_(SH[kind]);
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
  sh.getRange(row, 1, 1, values.length).setNumberFormats([FORMATS[kind]]).setValues([values]);
}
function append_(kind, values) {
  const rows = rows_(kind);
  const row = rows.length ? rows[rows.length - 1].r + 1 : 2;
  write_(kind, row, values);
  rows.push({ r: row, v: values });
}
function update_(kind, row, values) {
  write_(kind, row, values);
  rows_(kind).forEach(function (x) { if (x.r === row) x.v = values; });
}
// 바뀐 우선순위만 쓴다
function writePriorities_(tasks) {
  const sh = sheet_(SH.tasks), byRow = {};
  tasks.forEach(function (t) { byRow[t.r] = t.priority; });
  const changed = rows_('tasks').filter(function (x) { return byRow[x.r] && Number(x.v[1]) !== byRow[x.r]; });
  if (!changed.length) return;
  changed.forEach(function (x) { x.v[1] = byRow[x.r]; });
  // 이어진 행은 묶어서 한 번에 쓴다
  for (let i = 0; i < changed.length;) {
    let j = i;
    while (j + 1 < changed.length && changed[j + 1].r === changed[j].r + 1) j++;
    sh.getRange(changed[i].r, 2, j - i + 1, 1).setValues(changed.slice(i, j + 1).map(function (x) { return [x.v[1]]; }));
    i = j + 1;
  }
}
function column_(index) {
  return rows_('lists').map(function (x) { return str_(x.v[index]); }).filter(String);
}
function names_() { return column_(2); }
function cats_() { return column_(1); }
function goals_() { return column_(3); }

function readTasks_() {
  return rows_('tasks').filter(function (x) { return str_(x.v[2]); }).map(function (x) {
    const v = x.v;
    return { r: x.r, no: str_(v[0]), priority: Number(v[1]) || 0, name: str_(v[2]), cat: str_(v[3]), owner: str_(v[4]),
             status: str_(v[5]), due: str_(v[6]), issue: str_(v[7]), link: str_(v[8]),
             cycle: str_(v[9]), goal: str_(v[10]), partner: str_(v[11]), agree: str_(v[12]), subs: str_(v[13]) };
  });
}

function getData() {
  const tasks = readTasks_().map(function (t) { delete t.r; return t; });
  const records = rows_('records').map(function (x) {
    const v = x.v;
    return { row: x.r, recordId: str_(v[0]), taskId: str_(v[1]), task: str_(v[2]), date: str_(v[3]), author: str_(v[4]),
             done: str_(v[5]), next: str_(v[6]), created: str_(v[7]), from: '', to: '', req: '', reqStatus: '', reply: '' };
  }).filter(function (r) { return r.task; });
  const requests = rows_('requests').map(function (x) {
    const v = x.v;
    return { row: 1000000 + x.r, requestId: str_(v[0]), taskId: str_(v[1]), task: str_(v[2]), date: str_(v[3]), author: '',
             done: '', next: '', from: str_(v[4]), to: str_(v[5]), req: str_(v[6]), reqStatus: str_(v[7]), reply: str_(v[8]) };
  }).filter(function (r) { return r.task; });
  const news = rows_('news').filter(function (x) { return str_(x.v[1]); }).map(function (x) {
    const v = x.v;
    return { date: str_(v[0]), title: str_(v[1]), summary: str_(v[2]), link: str_(v[3]), by: str_(v[4]) };
  }).reverse().sort(function (a, b) { return b.date.localeCompare(a.date); });
  const plans = rows_('plans').filter(function (x) { return str_(x.v[1]); }).map(function (x) {
    const v = x.v;
    return { no: Number(v[0]) || 999, title: str_(v[1]), why: str_(v[2]), first: str_(v[3]), stage: str_(v[4]), memo: str_(v[5]) };
  }).sort(function (a, b) { return a.no - b.no; });
  return { today: today_(), names: names_(), cats: cats_(), goals: goals_(), tasks: tasks, records: records.concat(requests), news: news, plans: plans };
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('다른 사람이 저장하고 있어요. 잠시 뒤 다시 눌러 주세요.');
  ROWS_ = {}; // 잠금 전에 읽은 값은 쓰지 않는다
  try {
    const out = fn();
    SpreadsheetApp.flush();
    return out;
  } finally {
    lock.releaseLock();
  }
}
function member_(name) {
  const n = String(name || '').trim();
  if (names_().indexOf(n) < 0) throw new Error('이름을 확인해 주세요.');
  return n;
}

/* 업무 */
// 저장 직전에 다른 사람이 바꿨는지 비교하는 칸
const TASK_KEYS_ = ['name', 'cat', 'owner', 'status', 'due', 'issue', 'link', 'cycle', 'goal', 'partner', 'agree', 'subs'];
function addTask(p) { return saveTask_(p, false); }
function editTask(p) { return saveTask_(p, true); }

function rank_(t) {
  const n = Number(t.priority || t.no);
  return n > 0 ? n : Infinity;
}
function byRank_(a, b) {
  const x = rank_(a), y = rank_(b);
  return x === y ? 0 : x - y;
}

// 이벤트 업무: 이름에 '이벤트'·'공모전'이 있고 기획·효과 분석 업무가 아닌 것
function isEventName_(name) {
  return /이벤트|공모전/.test(name) && !/기획|효과 분석/.test(name);
}

function saveTask_(p, editing, quick) {
  p = p || {};
  const name = text_(p.name), rank = Number(p.priority);
  if (!name) throw new Error('업무명을 입력해 주세요.');
  if (!Number.isSafeInteger(rank) || rank < 1 || rank > 100000) throw new Error('우선순위를 확인해 주세요.');
  if (STATUSES.indexOf(p.status) < 0) throw new Error('상태를 선택해 주세요.');
  if (!Array.isArray(p.owners) || (!quick && !p.owners.length)) throw new Error('담당자를 선택해 주세요.');
  if (p.due) date_(p.due);
  const rec = p.record || {};
  const hasRecord = !!(text_(rec.done) || text_(rec.next));
  if (hasRecord) date_(rec.date);

  return withLock_(function () {
    const members = names_();
    if (!p.owners.every(function (n) { return members.indexOf(n) >= 0; })) throw new Error('담당자를 확인해 주세요.');
    const author = hasRecord ? member_(p.me) : '';
    const tasks = readTasks_();
    const existing = editing ? tasks.filter(function (t) { return t.no === String(p.id); })[0] : null;
    if (editing && !existing) throw new Error('업무를 찾지 못했어요. 새로고침해 주세요.');
    if (tasks.some(function (t) { return t.name === name && t !== existing; })) throw new Error('이미 등록된 업무명이에요.');
    if (existing && p.base && TASK_KEYS_.some(function (k) { return str_(p.base[k]) !== existing[k]; })) {
      throw new Error('다른 사람이 먼저 수정한 업무예요. 새로고침 후 다시 저장해 주세요.');
    }

    const completed = p.status === '완료';
    const newlyCompleted = completed && (!existing || existing.status !== '완료');
    const peers = tasks.filter(function (t) { return t !== existing && (t.status === '완료') === completed; }).sort(byRank_);
    const oldName = existing ? existing.name : '';
    const task = existing || { no: String(nextTaskId_()), r: 0 };
    task.priority = newlyCompleted ? 1000000 : rank;
    task.name = name;
    task.cat = text_(p.cat);
    task.owner = p.owners.join(', ');
    task.status = p.status;
    task.due = p.due || '';
    task.issue = text_(p.issue);
    task.link = text_(p.link);
    task.cycle = text_(p.cycle);
    task.goal = text_(p.goal);
    task.partner = text_(p.partner);
    task.agree = text_(p.agree);
    task.subs = p.subs === undefined ? (existing ? existing.subs : '') : text_(p.subs);
    if (!existing) tasks.push(task);
    // 이벤트를 완료하면 2주 뒤 마감인 '효과 분석' 할 일을 자동으로 만든다 (이미 있으면 만들지 않음)
    let follow = null;
    if (newlyCompleted && isEventName_(name) && !tasks.some(function (t) { return t.name === name + ' 효과 분석'; })) {
      follow = { no: '', r: 0, priority: 999999, name: name + ' 효과 분석', cat: task.cat, owner: task.owner, status: '진행중',
        due: Utilities.formatDate(new Date(Date.now() + 14 * 864e5), TZ, 'yyyy-MM-dd'),
        issue: '이벤트를 완료해서 자동으로 생긴 할 일', link: '', cycle: '', goal: task.goal || '7-3', partner: task.partner, agree: '', subs: '' };
      tasks.push(follow);
    }
    if (!newlyCompleted) {
      const first = completed ? tasks.filter(function (t) { return t.status !== '완료'; }).length + 1 : 1;
      peers.splice(Math.max(0, rank - first), 0, task);
      peers.forEach(function (t, i) { t.priority = first + i; });
    }
    tasks.slice().sort(function (a, b) {
      return (a.status === '완료' ? 1 : 0) - (b.status === '완료' ? 1 : 0) || byRank_(a, b);
    }).forEach(function (t, i) { t.priority = i + 1; });

    const values = [id_(task.no), task.priority, task.name, task.cat, task.owner, task.status, task.due ? date_(task.due) : '', task.issue, task.link,
      task.cycle, task.goal, task.partner, task.agree, task.subs];
    if (existing) {
      update_('tasks', task.r, values);
    } else {
      append_('tasks', values);
      task.r = rows_('tasks')[rows_('tasks').length - 1].r;
    }
    if (follow) {
      follow.no = String(nextTaskId_());
      append_('tasks', [id_(follow.no), follow.priority, follow.name, follow.cat, follow.owner, follow.status, date_(follow.due), follow.issue, '',
        '', follow.goal, follow.partner, '', '']);
      follow.r = rows_('tasks')[rows_('tasks').length - 1].r;
    }
    writePriorities_(tasks);
    if (existing && oldName !== name) renameTask_(task.no, oldName, name);
    if (hasRecord) putRecord_(task, rec.date, author, rec.done, rec.next);
    return getData();
  });
}
// 마감일만 바꾸기 (화면에서 날짜를 바로 고칠 때). oldDue가 지금 값과 다르면 다른 사람이 먼저 바꾼 것
function setDue(id, due, oldDue) {
  due = String(due || '').trim();
  if (due) date_(due);
  return withLock_(function () {
    const task = readTasks_().filter(function (t) { return t.no === String(id); })[0];
    if (!task) throw new Error('업무를 찾지 못했어요. 새로고침해 주세요.');
    if (task.due !== String(oldDue || '')) throw new Error('다른 사람이 먼저 마감일을 바꿨어요. 새로고침해 주세요.');
    sheet_(SH.tasks).getRange(task.r, 7).setNumberFormat(D_).setValue(due ? date_(due) : '');
    rows_('tasks').forEach(function (x) { if (x.r === task.r) x.v[6] = due; });
    return getData();
  });
}
// 상태만 바꾸기 (화면에서 바로). 완료하면 우선순위 정렬·이벤트 효과 분석 자동 생성까지 같은 규칙
function setStatus(id, status, oldStatus) {
  const all = readTasks_();
  const t = all.filter(function (x) { return x.no === String(id); })[0];
  if (!t) throw new Error('업무를 찾지 못했어요. 새로고침해 주세요.');
  if (t.status !== String(oldStatus || '')) throw new Error('다른 사람이 먼저 상태를 바꿨어요. 새로고침해 주세요.');
  const base = {};
  TASK_KEYS_.forEach(function (k) { base[k] = t[k]; });
  return saveTask_({ id: t.no, name: t.name, priority: t.status === '완료' && status !== '완료'
      ? all.filter(function (x) { return x.status !== '완료'; }).length + 1 // 완료를 되돌리면 진행 업무 맨 뒤로
      : (t.priority > 0 && t.priority <= 100000 ? t.priority : 1), status: status,
    owners: t.owner ? t.owner.split(/\s*[,·\/]\s*/).filter(String) : [], due: t.due, cat: t.cat, issue: t.issue, link: t.link,
    cycle: t.cycle, goal: t.goal, partner: t.partner, agree: t.agree, subs: t.subs, base: base }, true, true);
}
// 하위 업무 저장 (체크·추가·삭제). oldSubs가 지금 값과 다르면 다른 사람이 먼저 바꾼 것
function setSubs(id, subs, oldSubs) {
  return withLock_(function () {
    const task = readTasks_().filter(function (t) { return t.no === String(id); })[0];
    if (!task) throw new Error('업무를 찾지 못했어요. 새로고침해 주세요.');
    if (task.subs !== String(oldSubs || '')) throw new Error('다른 사람이 먼저 하위 업무를 바꿨어요. 새로고침해 주세요.');
    const value = text_(subs);
    sheet_(SH.tasks).getRange(task.r, 14).setNumberFormat('@').setValue(value);
    rows_('tasks').forEach(function (x) { if (x.r === task.r) x.v[13] = value; });
    return getData();
  });
}
// 지운 업무의 번호를 다시 쓰면 지난 기록이 새 업무에 붙으므로 지운 업무·기록의 번호까지 본다
function nextTaskId_() {
  const trash = ss_().getSheetByName(SH.trash) ? rows_('trash') : [];
  const ids = rows_('tasks').concat(trash).map(function (x) { return x.v[0]; })
    .concat(rows_('records').concat(rows_('requests')).map(function (x) { return x.v[1]; }));
  return ids.reduce(function (m, v) { return Math.max(m, Number(v) || 0); }, 0) + 1;
}
// 업무 삭제: 행을 '삭제한 업무' 탭으로 옮긴다
function deleteTask(id, base, me) {
  return withLock_(function () {
    const by = member_(me);
    const tasks = readTasks_();
    const task = tasks.filter(function (t) { return t.no === String(id); })[0];
    if (!task) throw new Error('업무를 찾지 못했어요. 새로고침해 주세요.');
    if (!base || TASK_KEYS_.some(function (k) { return str_(base[k]) !== task[k]; })) {
      throw new Error('다른 사람이 먼저 수정한 업무예요. 새로고침 후 다시 확인해 주세요.');
    }
    const open = rows_('requests').filter(function (x) {
      const taskId = str_(x.v[1]);
      return str_(x.v[6]) && str_(x.v[7]) !== '완료' && (taskId === task.no || (!taskId && str_(x.v[2]) === task.name));
    });
    if (open.length) throw new Error('처리 안 된 확인 요청이 ' + open.length + '건 있어 삭제할 수 없어요.');

    const sh = sheet_(SH.tasks);
    if (!ss_().getSheetByName(SH.trash)) {
      const created = ss_().insertSheet(SH.trash, ss_().getNumSheets());
      created.getRange(1, 1, 1, COLS.trash).setValues([sh.getRange(1, 1, 1, 9).getValues()[0].concat(['삭제 일시', '삭제한 사람', '주기', '과제 번호', '협의', '협의 내용', '하위 업무'])]);
      created.setFrozenRows(1);
    }
    append_('trash', [id_(task.no), task.priority, task.name, task.cat, task.owner, task.status, task.due ? date_(task.due) : '',
      text_(task.issue), text_(task.link), now_(), by, text_(task.cycle), text_(task.goal), text_(task.partner), text_(task.agree), text_(task.subs)]);
    SpreadsheetApp.flush();
    sh.deleteRow(task.r);
    ROWS_.tasks = rows_('tasks').filter(function (x) { return x.r !== task.r; });
    ROWS_.tasks.forEach(function (x) { if (x.r > task.r) x.r--; });

    const rest = readTasks_().sort(function (a, b) {
      return (a.status === '완료' ? 1 : 0) - (b.status === '완료' ? 1 : 0) || byRank_(a, b);
    });
    rest.forEach(function (t, i) { t.priority = i + 1; });
    writePriorities_(rest);
    return getData();
  });
}
function renameTask_(no, oldName, name) {
  ['records', 'requests'].forEach(function (kind) {
    const sh = sheet_(SH[kind]);
    rows_(kind).forEach(function (x) {
      const taskId = str_(x.v[1]);
      if (taskId === no || (!taskId && str_(x.v[2]) === oldName)) {
        x.v[1] = id_(no);
        x.v[2] = name;
        sh.getRange(x.r, 2, 1, 2).setNumberFormats([['0', '@']]).setValues([[x.v[1], name]]);
      }
    });
  });
}

/* 기록·요청 */
function putRecord_(task, date, author, done, next) {
  append_('records', [nextId_(rows_('records')), id_(task.no), task.name, date_(date), author, text_(done), text_(next), now_(), '']);
}
function addRecord(p) {
  p = p || {};
  const done = text_(p.done), next = text_(p.next), req = text_(p.req);
  date_(p.date);
  if (!done && !next && !req) throw new Error('기록할 내용을 입력해 주세요.');
  return withLock_(function () {
    const me = member_(p.from);
    const task = readTasks_().filter(function (t) { return t.name === String(p.task || '').trim(); })[0];
    if (!task) throw new Error('업무를 찾지 못했어요. 새로고침해 주세요.');
    let to = '';
    if (req) {
      to = member_(p.to);
      if (to === me) throw new Error('요청 받는 사람을 확인해 주세요.');
    }
    if (done || next) putRecord_(task, p.date, me, done, next);
    if (req) {
      append_('requests', [nextId_(rows_('requests')), id_(task.no), task.name, date_(p.date), me, to, req, '확인 전', '', '', '']);
    }
    return getData();
  });
}
function updateRequest(id, status, reply) {
  if (['확인 중', '완료'].indexOf(status) < 0) throw new Error('요청 상태를 확인해 주세요.');
  return withLock_(function () {
    const found = rows_('requests').filter(function (x) { return str_(x.v[0]) === String(id); })[0];
    if (!found || str_(found.v[7]) === '완료') throw new Error('이미 처리했거나 찾을 수 없는 요청이에요. 새로고침해 주세요.');
    const answer = text_(reply);
    const replied = answer !== str_(found.v[8]) ? now_() : str_(found.v[9]);
    const row = found.v.slice();
    row[7] = status; row[8] = answer; row[9] = replied; row[10] = status === '완료' ? now_() : '';
    found.v = row;
    sheet_(SH.requests).getRange(found.r, 8, 1, 4).setNumberFormats([['@', '@', '@', '@']]).setValues([row.slice(7, 11)]);
    return getData();
  });
}

/* 소식 */
function addNews(p) {
  p = p || {};
  const title = text_(p.title), link = text_(p.link);
  if (!title) throw new Error('소식 제목을 적어 주세요.');
  if (link && !/^https?:\/\//i.test(link)) throw new Error('문서 링크를 확인해 주세요.');
  return withLock_(function () {
    append_('news', [date_(today_()), title, text_(p.summary), link, member_(p.by)]);
    return getData();
  });
}
