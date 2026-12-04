const ZONE = 'Asia/Seoul';
const TEAM = '기획지원팀';
const LEAD_PIN_LIMIT = 5;
const LEAD_PIN_WINDOW_MS = 10 * 60 * 1000;
const LEAD_PIN_ATTEMPTS = 'FIELDWORK_LEAD_PIN_ATTEMPTS';
const AUTHORS = ['authorId', 'name', 'job', 'role', 'active', 'keyHash'];
const LOG = ['id', 'date', 'team', 'authorId', 'state', 'recordJson'];
const TRANSPORT = ['스파크', '레이', '아반떼', '카니발', '스타렉스', '자차'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle('외근기록부');
}

// Run in the Apps Script editor of the designated spreadsheet.
function initializeFieldwork() {
  const db = SpreadsheetApp.getActiveSpreadsheet();
  if (!db) throw new Error('외근기록부 스프레드시트의 확장 프로그램에서 실행해 주세요.');
  const properties = PropertiesService.getScriptProperties();
  const stored = properties.getProperty('FIELDWORK_DB_ID');
  if (stored && stored !== db.getId()) throw new Error('이미 다른 스프레드시트에 연결되어 있습니다.');
  [['Authors', AUTHORS], ['Fieldwork', LOG]].forEach(([name, headers]) => {
    const sheet = db.getSheetByName(name) || db.insertSheet(name);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    } else {
      if (name === 'Fieldwork' && sheet.getRange(1, 4, 1, 1).getDisplayValues()[0][0] === 'employeeEmail') {
        const legacy = LOG.slice();
        legacy[3] = 'employeeEmail';
        checkHeaders_(sheet, legacy);
        sheet.getRange(1, 4, 1, 1).setValues([['authorId']]);
      }
      checkHeaders_(sheet, headers);
    }
  });
  db.setSpreadsheetTimeZone(ZONE);
  properties.setProperty('FIELDWORK_DB_ID', db.getId());
}

function registerAuthor(input) {
  if (!input || typeof input !== 'object') deny_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('잠시 후 다시 시도해 주세요.');
  try {
    const db = database_();
    const sheet = sheet_(db, 'Authors', AUTHORS);
    const authors = rows_(sheet, AUTHORS.length);
    const name = text_(input.name, 40, true);
    const job = text_(input.job, 50, true);
    if (authors.some(row => row[1] === name && row[2] === job && row[4].toLowerCase() === 'true')) {
      throw new Error('같은 이름과 직위가 이미 등록되어 있습니다. 목록에서 이름을 선택해 주세요.');
    }
    const actor = {id: Utilities.getUuid(), name, job, role: 'staff', team: TEAM};
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, AUTHORS.length)
      .setValues([[actor.id, "'" + name, "'" + job, actor.role, true, '']]);
    SpreadsheetApp.flush();
    return snapshot_(db, actor);
  } finally {
    lock.releaseLock();
  }
}

function listAuthors() {
  return activeAuthors_(database_()).map(([id, name, job, role]) => ({id, name, job, canLead: role === 'lead'}))
    .sort((a, b) => a.name.localeCompare(b.name, 'ko'));
}

function loadFieldwork(authorId, leadPassword) {
  const db = database_();
  return snapshot_(db, author_(db, authorId, leadPassword));
}

function changeFieldwork(input) {
  if (!input || typeof input !== 'object') throw new Error('요청 형식이 올바르지 않습니다.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('다른 요청을 처리 중입니다. 잠시 후 다시 시도해 주세요.');
  try {
    const db = database_();
    const actor = author_(db, input.authorId, input.leadPassword, true);
    const sheet = sheet_(db, 'Fieldwork', LOG);
    const id = text_(input.id, 40, true);
    if (!/^[a-f0-9-]{36}$/.test(id)) throw new Error('기록 번호가 올바르지 않습니다.');
    const all = entries_(sheet);
    const existing = all.find(item => item.record.id === id);
    const now = Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd HH:mm:ss');
    const op = input.operation;
    const values = input.values || {};
    let row, action;

    if (op === 'create') {
      if (existing) {
        if (existing.record.authorId !== actor.id) deny_();
        return snapshot_(db, actor, all);
      }
      row = {
        id, authorId: actor.id, name: actor.name, team: actor.team, job: actor.job,
        ...plan_(values), state: 'pre', preSelf: now, history: [], version: 0
      };
      action = '사전 확인 요청';
    } else {
      if (!existing) throw new Error('외근 기록을 찾을 수 없습니다.');
      row = existing.record;
      const review = op === 'approve' || op === 'revise';
      if (review) {
        if (actor.role !== 'lead' || row.team !== actor.team || row.authorId === actor.id) deny_();
      } else if (row.authorId !== actor.id) {
        deny_();
      }
      if (row.version !== input.version) throw new Error('다른 화면에서 기록이 변경됐습니다. 화면을 갱신해 주세요.');
      if (op === 'resubmit' && row.state === 'back') {
        Object.assign(row, plan_(values, row.transport), {state: 'pre', preSelf: now});
        action = '사전 확인 재요청';
      } else if (op === 'return' && ['ready', 'postBack'].includes(row.state)) {
        const [actualStart, actualEnd] = interval_(values.actualStart, values.actualEnd);
        const reason = text_(values.reason, 500, actualStart !== row.start || actualEnd !== row.end);
        Object.assign(row, {actualStart, actualEnd, reason, state: 'post', postSelf: now});
        action = '복귀 확인 요청';
      } else if (review && ['pre', 'post'].includes(row.state)) {
        const pre = row.state === 'pre';
        if (op === 'approve') {
          row.state = pre ? 'ready' : 'done';
          row[pre ? 'preLead' : 'postLead'] = now;
          row[pre ? 'preLeadName' : 'postLeadName'] = actor.name;
          action = pre ? '사전 확인' : '복귀 확인';
        } else {
          row.state = pre ? 'back' : 'postBack';
          action = (pre ? '사전' : '복귀') + ' 보완 요청 · ' + text_(values.comment, 500, true);
        }
      } else {
        throw new Error('현재 단계에서는 이 작업을 할 수 없습니다.');
      }
    }

    row.version++;
    row.history.push({authorId: actor.id, name: actor.name, action, at: now});
    const payload = JSON.stringify(row);
    if (payload.length > 45000) throw new Error('확인 이력의 저장 한도에 도달했습니다.');
    // JSON begins with a literal brace, so submitted content cannot be evaluated as a formula.
    sheet.getRange(existing ? existing.index : sheet.getLastRow() + 1, 1, 1, LOG.length)
      .setValues([[row.id, "'" + row.day, "'" + row.team, "'" + (row.authorId || row.employeeEmail), row.state, payload]]);
    SpreadsheetApp.flush();
    if (!existing) all.push({record: row});
    return snapshot_(db, actor, all);
  } finally {
    lock.releaseLock();
  }
}

function database_() {
  const id = PropertiesService.getScriptProperties().getProperty('FIELDWORK_DB_ID');
  if (!id) throw new Error('관리자가 스프레드시트 초기화를 완료해야 합니다.');
  return SpreadsheetApp.openById(id);
}

function checkHeaders_(sheet, expected) {
  const actual = sheet.getRange(1, 1, 1, expected.length).getDisplayValues()[0];
  if (!expected.every((key, i) => key === actual[i])) {
    throw new Error(sheet.getName() + ' 시트의 헤더를 확인해 주세요.');
  }
}

function sheet_(db, name, headers) {
  const sheet = db.getSheetByName(name);
  if (!sheet) throw new Error(name + ' 시트를 찾을 수 없습니다.');
  checkHeaders_(sheet, headers);
  return sheet;
}

function rows_(sheet, width) {
  const size = sheet.getLastRow() - 1;
  return size > 0 ? sheet.getRange(2, 1, size, width).getDisplayValues() : [];
}

function activeAuthors_(db) {
  return rows_(sheet_(db, 'Authors', AUTHORS), AUTHORS.length).filter(([id, name, job, role, active]) =>
    id && name && job && ['staff', 'lead'].includes(role) && active.toLowerCase() === 'true');
}

function author_(db, authorId, leadPassword, alreadyLocked = false) {
  const row = activeAuthors_(db).find(author => author[0] === authorId);
  if (!row) throw new Error('사용할 수 없는 작성자입니다. 다시 선택해 주세요.');
  const [id, name, job, registeredRole] = row;
  let role = 'staff';
  if (leadPassword) {
    if (registeredRole !== 'lead') deny_();
    verifyLeadPin_(leadPassword, alreadyLocked);
    role = 'lead';
  }
  return {id, name, job, role, team: TEAM};
}

function verifyLeadPin_(pin, alreadyLocked) {
  const lock = alreadyLocked ? null : LockService.getScriptLock();
  if (lock && !lock.tryLock(10000)) throw new Error('다른 요청을 처리 중입니다. 잠시 후 다시 시도해 주세요.');
  try {
    const properties = PropertiesService.getScriptProperties();
    const expected = properties.getProperty('FIELDWORK_LEAD_CODE');
    if (!expected || !/^[0-9]{4}$/.test(expected)) {
      throw new Error('관리자가 스크립트 속성 FIELDWORK_LEAD_CODE에 숫자 4자리 PIN을 설정해야 합니다.');
    }
    const now = Date.now();
    const stored = JSON.parse(properties.getProperty(LEAD_PIN_ATTEMPTS) || 'null');
    const active = stored && stored.until > now;
    if (active && stored.count >= LEAD_PIN_LIMIT) throw leadPinLocked_(stored.until - now);
    if (typeof pin === 'string' && pin === expected) {
      if (stored) properties.deleteProperty(LEAD_PIN_ATTEMPTS);
      return;
    }
    const count = (active ? stored.count : 0) + 1;
    const until = count === LEAD_PIN_LIMIT || !active ? now + LEAD_PIN_WINDOW_MS : stored.until;
    properties.setProperty(LEAD_PIN_ATTEMPTS, JSON.stringify({count, until}));
    if (count >= LEAD_PIN_LIMIT) throw leadPinLocked_(until - now);
    throw new Error('팀장 PIN이 일치하지 않습니다. 남은 시도 횟수는 ' + (LEAD_PIN_LIMIT - count) + '회입니다.');
  } finally {
    if (lock) lock.releaseLock();
  }
}

function leadPinLocked_(remainingMs) {
  return new Error('팀장 모드 입력이 잠겼습니다. 약 ' + Math.ceil(remainingMs / 60000) + '분 후 다시 시도해 주세요.');
}

function entries_(sheet) {
  return rows_(sheet, LOG.length).flatMap((cells, i) => {
    if (cells.every(cell => !cell)) return [];
    const record = JSON.parse(cells[5]);
    if (record.id !== cells[0]) throw new Error('기록 시트의 데이터가 일치하지 않습니다.');
    return [{index: i + 2, record}];
  });
}

function snapshot_(db, actor, entries) {
  const items = entries || entries_(sheet_(db, 'Fieldwork', LOG));
  return {
    person: actor,
    today: Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd'),
    records: items.map(item => item.record)
      .filter(row => row.authorId === actor.id || (actor.role === 'lead' && row.team === actor.team))
      .map(({employeeEmail, ...row}) => ({
        ...row, own: row.authorId === actor.id, teamScope: row.team === actor.team,
        history: row.history.map(event => [event.name, event.action, event.at].join(' · '))
      }))
  };
}

function plan_(values, previousTransport) {
  const day = text_(values.day, 10, true);
  const parsed = new Date(day + 'T00:00:00Z');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day) || isNaN(parsed) || parsed.toISOString().slice(0, 10) !== day) {
    throw new Error('올바른 외근일을 입력해 주세요.');
  }
  const [start, end] = interval_(values.start, values.end);
  const transport = text_(values.transport, 15, true);
  if (!TRANSPORT.includes(transport) && transport !== previousTransport) throw new Error('이동수단을 선택해 주세요.');
  return {day, start, end, transport, dest: text_(values.dest, 120, true), activity: text_(values.activity, 500, true)};
}

function interval_(start, end) {
  const pattern = /^(?:[01]\d|2[0-3]):[0-5]\d$/;
  if (typeof start !== 'string' || typeof end !== 'string' || !pattern.test(start) || !pattern.test(end) || start >= end) {
    throw new Error('종료시간은 시작시간보다 늦어야 합니다.');
  }
  return [start, end];
}

function text_(value, max, required) {
  const text = typeof value === 'string' ? value.trim() : '';
  if ((required && !text) || text.length > max) throw new Error('필수 항목과 입력 길이를 확인해 주세요.');
  return text;
}

function deny_() {
  throw new Error('이 작업을 수행할 권한이 없습니다.');
}
