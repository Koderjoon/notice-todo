/******************************************************
 * 디데이 25 — 카톡 공지 → 마감·일정 정리 (Google Apps Script)
 *
 *  - 드라이브 폴더에 올린 '대화 내용 내보내기' 파일로 목록을 매번 다시 만듦
 *    (최근 2주 공지 기준 → 삭제·수정된 공지도 반영)
 *  - 관리자(TOKEN)는 목록 페이지에서 직접 추가·수정·삭제 → 다시 만들어도 유지
 *  - 학급(VIEW_KEY)은 보기만
 *
 *  ※ 실제 기능 코드(이 파일, apps-script/app.js)는 GitHub에만 있습니다.
 *    Apps Script에는 이 파일을 불러와 실행하는 작은 로더(Code.gs)만 붙여넣어 두고,
 *    로더가 실행 때마다 최신 app.js를 가져와 씁니다(5분 캐시). 배포를 다시 할 필요 없음.
 *  ※ 비밀값은 코드에 두지 않고 [프로젝트 설정 → 스크립트 속성]에 둡니다:
 *    TOKEN(관리자 키), VIEW_KEY(학급 보기 키), GEMINI_API_KEY (또는 ANTHROPIC_API_KEY)
 ******************************************************/

const CONFIG = {
  ROOMS: ['25 실습공지', '전남대치전원 25 공지방'],   // 카톡 방 이름 그대로 (화면 표시·기록용 이름)
  // 카톡 방 이름이 바뀌어도 같은 방으로 인식: '바뀐 이름': '원래 이름'
  ROOM_ALIASES: {
    '25 공지방': '전남대치전원 25 공지방',
  },
  LLM: 'gemini',                                 // 'gemini' 또는 'claude'
  GEMINI_MODEL: 'gemini-flash-lite-latest',
  GEMINI_FALLBACKS: ['gemini-2.5-flash', 'gemini-flash-latest'],   // 붐빌 때 차례로 시도
  CLAUDE_MODEL: 'claude-haiku-5-5',
  EXPORT_FOLDER: '카톡공지_내보내기',
  REBUILD_DAYS: 21,          // 내보내기 파일에서 최근 며칠 공지로 목록을 만들지
  SUPPLIES: false,           // 실습 준비물 기능 (true로 바꾸면 다시 켜짐)
  // 요일별 실습 (1=월 … 5=금)
  LABS: {
    1: ['소아치과학'],
    2: ['예방치과학', '금관가공의치학', '보존수복학'],
    3: ['국소의치학', '근관치료학'],
    4: ['예방치과학', '치주학'],
    5: ['총의치학', '교정학'],
  },
  BATCH: 40,                 // 한 번에 AI에 넘길 메시지 수
};

const TZ = 'Asia/Seoul';
const SH_TASK = 'tasks';
const SH_HIDDEN = 'hidden';
const TASK_HEAD = ['id', 'title', 'due', 'room', 'detail', 'status', 'created', 'updated', 'source', 'src', 'repeat', 'link'];
const HIDDEN_HEAD = ['src', 'titleKey', 'dueDate', 'title', 'created'];
const SH_SUP = 'supplies';
const SUP_HEAD = ['id', 'subject', 'date', 'items', 'detail', 'room', 'status', 'updated', 'source', 'src'];
const SH_STATE = 'roomstate';
const HEADS = { tasks: TASK_HEAD, hidden: HIDDEN_HEAD, supplies: SUP_HEAD, roomstate: ['room', 'seen', 'updated'] };

/* ---------- 최초 1회(그리고 이번 업데이트 후 1회) 실행 ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SH_TASK, TASK_HEAD);
  ensureSheet_(ss, SH_HIDDEN, HIDDEN_HEAD);
  ensureSheet_(ss, SH_SUP, SUP_HEAD);
  getExportFolder_();
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('processExports').timeBased().everyMinutes(CHECK_MINUTES).create();
  PropertiesService.getScriptProperties().setProperty('trigger_v', TRIGGER_V);
  ['TOKEN', 'VIEW_KEY'].forEach(function (k) {
    if (!secret_(k)) console.warn('스크립트 속성에 ' + k + ' 가 없습니다. 프로젝트 설정 → 스크립트 속성에서 추가하세요.');
  });
  console.log('설정 완료: ' + CHECK_MINUTES + '분마다 내보내기 폴더를 확인합니다.');
}

/* 자동 확인 주기가 바뀌었으면 예약을 알아서 새로 맞춤 (setup을 다시 안 해도 되게) */
const CHECK_MINUTES = 5;          // 1·5·10·15·30 중 하나
const TRIGGER_V = 'every' + CHECK_MINUTES + 'min';
function ensureTriggers_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('trigger_v') === TRIGGER_V) return;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processExports' || t.getHandlerFunction() === 'updateFromGitHub') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('processExports').timeBased().everyMinutes(CHECK_MINUTES).create();
  props.setProperty('trigger_v', TRIGGER_V);
  console.log('자동 확인 주기를 ' + CHECK_MINUTES + '분으로 바꿨습니다.');
}

/* 설치 확인용: 가짜 공지로 AI 추출만 해보고 저장은 하지 않음 */
function testSample() {
  const msgs = [{ i: 0, room: CONFIG.ROOMS[0], sender: '조교', time: fmt_(new Date()),
    text: '[공지] 다음 주 화요일 오후 1시 보존 실습 있습니다. 러버댐 키트 지참, 실습 보고서는 이번 주 금요일 18시까지 이클래스 제출 바랍니다. 그리고 엔도 실습은 앞으로 매번 K-file 세트와 확대경 챙겨오세요.' }];
  console.log(JSON.stringify(callLLM_(buildPrompt_([], msgs, [])), null, 2));
}

/* ---------- 관리자 편집 (목록 페이지에서 호출) ---------- */
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  const admin = secret_('TOKEN');
  if (!admin || body.token !== admin) return json_({ ok: false, error: 'token' });
  if (body.type === 'reload') {         // 다음 실행부터 GitHub의 최신 코드를 쓰도록 로더 캐시 비우기
    const c = CacheService.getScriptCache();
    c.remove('appsrc'); c.remove('page');
    return json_({ ok: true });
  }
  if (body.type === 'sync') {           // 관리자 페이지의 '지금 정리' 버튼
    try {
      const r = processExports();
      return json_({ ok: true, busy: !r, log: r || ['다른 정리가 진행 중입니다. 잠시 후 새로고침해 보세요.'] });
    } catch (err) {
      console.error(err);
      return json_({ ok: false, error: '정리 중 오류: ' + err });   // 오류도 JSON으로 돌려줘야 페이지가 읽을 수 있음
    }
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const r = adminOp_(body);
    CacheService.getScriptCache().remove('page');
    return json_(r);
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function adminOp_(b) {
  if (/^s(add|edit|delete)$/.test(b.type)) return supplyOp_(b);
  const sh = sheet_(SH_TASK);
  const now = fmt_(new Date());
  const title = String(b.title || '').trim().slice(0, 60);
  const due = normDue_(b.due);
  const detail = String(b.detail || '').trim().slice(0, 500);
  const room = String(b.room || '').trim().slice(0, 40);
  const link = safeLink_(b.link);
  if (String(b.link || '').trim() && !link) return { ok: false, error: '링크는 http:// 또는 https:// 로 시작해야 합니다' };

  if (b.type === 'add') {
    if (!title || !due) return { ok: false, error: '제목과 날짜는 꼭 필요합니다' };
    appendText_(sh, [newId_(), title, due, room, detail, 'open', now, now, 'manual', '', '', link]);
    return { ok: true };
  }

  const vals = sh.getDataRange().getValues();
  let row = -1;
  for (let i = 1; i < vals.length; i++) if (String(vals[i][0]) === String(b.id)) { row = i; break; }
  if (row === -1) return { ok: false, error: '항목을 찾을 수 없습니다. 새로고침해 주세요' };
  const t = rowToTask_(vals[row]);

  if (b.type === 'edit') {
    if (!title || !due) return { ok: false, error: '제목과 날짜는 꼭 필요합니다' };
    if (t.source === 'manual') {
      sh.getRange(row + 1, 2, 1, 4).setNumberFormat('@').setValues([[title, due, room, detail]]);
      sh.getRange(row + 1, 8).setValue(now);
      sh.getRange(row + 1, 12).setNumberFormat('@').setValue(link);
    } else {
      // 자동 항목을 고치면: 원래 것은 숨기고, 고친 내용은 '직접 입력'으로 따로 보관
      hide_(t);
      sh.getRange(row + 1, 6).setValue('replaced');
      appendText_(sh, [newId_(), title, due, room, detail, 'open', now, now, 'manual', t.src, t.repeat, link]);
    }
    return { ok: true };
  }

  if (b.type === 'delete') {
    if (t.source !== 'manual') hide_(t);
    sh.getRange(row + 1, 6).setValue('deleted');
    sh.getRange(row + 1, 8).setValue(now);
    return { ok: true };
  }
  return { ok: false, error: 'type' };
}

/* 준비물 편집: 날짜를 비우면 '매 실습' 준비물 */
function supplyOp_(b) {
  const sh = sheet_(SH_SUP);
  const now = fmt_(new Date());
  const subject = String(b.subject || '').trim();
  const items = String(b.items || '').trim().slice(0, 300);
  const detail = String(b.detail || '').trim().slice(0, 300);
  const date = b.date ? normDue_(b.date).slice(0, 10) : '';
  if (b.type !== 'sdelete') {
    if (allSubjects_().indexOf(subject) === -1) return { ok: false, error: '과목을 골라주세요' };
    if (!items) return { ok: false, error: '준비물을 입력하세요' };
    if (b.date && !date) return { ok: false, error: '날짜 형식이 맞지 않습니다' };
  }
  if (b.type === 'sadd') {
    appendText_(sh, [newId_(), subject, date, items, detail, '', 'open', now, 'manual', '']);
    return { ok: true };
  }
  const vals = sh.getDataRange().getValues();
  let row = -1;
  for (let i = 1; i < vals.length; i++) if (String(vals[i][0]) === String(b.id)) { row = i; break; }
  if (row === -1) return { ok: false, error: '항목을 찾을 수 없습니다. 새로고침해 주세요' };
  const s = rowToSupply_(vals[row]);
  if (b.type === 'sedit') {
    if (s.source === 'manual') {
      sh.getRange(row + 1, 2, 1, 4).setNumberFormat('@').setValues([[subject, date, items, detail]]);
      sh.getRange(row + 1, 8).setValue(now);
    } else {
      // 자동 항목을 고치면: 원래 것은 숨기고, 고친 내용은 '직접 입력'으로 따로 보관
      hideSupply_(s);
      sh.getRange(row + 1, 7).setValue('replaced');
      appendText_(sh, [newId_(), subject, date, items, detail, s.room, 'open', now, 'manual', s.src]);
    }
    return { ok: true };
  }
  if (s.source !== 'manual') hideSupply_(s);
  sh.getRange(row + 1, 7).setValue('deleted');
  sh.getRange(row + 1, 8).setValue(now);
  return { ok: true };
}

function supplyKey_(s) { return 'S:' + s.subject + ':' + titleKey_(s.items); }
function hideSupply_(s) {
  appendText_(sheet_(SH_HIDDEN), [s.src || '', supplyKey_(s), s.date || 'always', s.subject + ' ' + s.items, fmt_(new Date())]);
}
function isSupplyHidden_(s, hidden) {
  const day = s.date || 'always';
  const k = supplyKey_(s);
  return hidden.some(function (h) {
    if (h.dueDate !== day) return false;
    return (h.src && s.src && h.src === s.src && h.titleKey.indexOf('S:' + s.subject + ':') === 0) || h.titleKey === k;
  });
}
function allSubjects_() {
  const out = [];
  Object.keys(CONFIG.LABS).forEach(function (d) {
    CONFIG.LABS[d].forEach(function (x) { if (out.indexOf(x) === -1) out.push(x); });
  });
  return out;
}

function hide_(t) {
  appendText_(sheet_(SH_HIDDEN), [t.src || '', titleKey_(t.title), String(t.due).slice(0, 10), t.title, fmt_(new Date())]);
}

/* ---------- 목록 데이터 ---------- */
function doGet(e) {
  const k = e.parameter.k || '';
  const admin = secret_('TOKEN'), view = secret_('VIEW_KEY');
  if (!k || (k !== view && k !== admin)) return json_({ ok: false, error: 'key' });
  try { ensureTriggers_(); } catch (err) { console.warn(err); }
  const cache = CacheService.getScriptCache();
  let d = cache.get('page');
  if (!d) {                             // 여러 명이 동시에 열어도 시트는 1분에 한 번만 읽음
    const o = pageData_(); o.ok = true;
    d = JSON.stringify(o);
    cache.put('page', d, 60);
  }
  if (admin && k === admin) {           // 관리자에게만 편집 버튼 표시
    const o = JSON.parse(d); o.admin = true;
    return json_(o);
  }
  return ContentService.createTextOutput(d).setMimeType(ContentService.MimeType.JSON);
}

function pageData_() {
  const now = Date.now();
  const hidden = readHidden_();
  const all = readTasks_();
  const manual = all.filter(function (t) {             // 화면에 실제로 보이는 직접 입력 일정만
    const end = dueEnd_(t.due);
    return t.source === 'manual' && t.status === 'open' && end && end.getTime() >= now;
  });
  const tasks = all.filter(function (t) {
    if (t.status !== 'open') return false;
    if (t.source !== 'manual' && (isHidden_(t, hidden) || dupOfManual_(t, manual))) return false;
    if (t.repeat === 'weekly') t.due = nextWeekly_(t.due, now);   // 매주 반복: 다음 마감으로
    const end = dueEnd_(t.due);
    return !!end && end.getTime() >= now;                     // 마감이 명확하고 아직 안 지난 것만
  }).sort(function (a, b) { return dueEnd_(a.due) - dueEnd_(b.due); })
    .map(function (t) {
      return { id: t.id, title: t.title, due: t.due, room: t.room, detail: t.detail, manual: t.source === 'manual',
               repeat: t.repeat || '', link: t.link || '' };
    });
  const today = fmt_(new Date()).slice(0, 10);
  const supplies = readSupplies_().filter(function (x) {
    if (x.status !== 'open' || !x.items) return false;
    if (x.date && x.date < today) return false;            // 지난 날짜 준비물은 숨김
    return x.source === 'manual' || !isSupplyHidden_(x, hidden);
  }).map(function (x) {
    return { id: x.id, subject: x.subject, date: x.date, items: x.items, detail: x.detail, manual: x.source === 'manual' };
  });
  return {
    tasks: tasks,
    supplies: CONFIG.SUPPLIES ? supplies : [],
    labs: CONFIG.SUPPLIES ? CONFIG.LABS : null,
    rooms: CONFIG.ROOMS,
    polls: openPolls_(tasks),
    lastSync: PropertiesService.getScriptProperties().getProperty('lastSync') || '',
    now: fmt_(new Date())
  };
}

/* 직접 입력한 일정과 같은 날짜·비슷한 제목의 자동 항목은 중복이므로 숨김 */
/* 매주 반복 마감: 지났으면 7일씩 밀어서 다음 마감을 돌려줌 */
function nextWeekly_(due, now) {
  let end = dueEnd_(due);
  if (!end) return due;
  const time = String(due).slice(10);   // ' HH:mm' 또는 ''
  let guard = 0;
  while (end.getTime() < now && guard++ < 200) end = new Date(end.getTime() + 7 * 864e5);
  return fmt_(end).slice(0, 10) + time;
}

function dupOfManual_(t, manual) {
  return manual.some(function (m) { return similarTask_(t, m); });
}
/* 같은 날짜 + 제목이 비슷하면 같은 일정으로 봄 */
function similarTask_(a, b) {
  if (String(a.due).slice(0, 10) !== String(b.due).slice(0, 10)) return false;
  const x = bigrams_(titleKey_(a.title)), y = bigrams_(titleKey_(b.title));
  if (!x.length || !y.length) return false;
  let same = 0;
  x.forEach(function (g) { if (y.indexOf(g) !== -1) same++; });
  return same / Math.min(x.length, y.length) >= 0.6;
}
function bigrams_(s) { const out = []; for (let i = 0; i < s.length - 1; i++) out.push(s.slice(i, i + 2)); return out; }

function isHidden_(t, hidden) {
  const day = String(t.due).slice(0, 10);
  const tk = titleKey_(t.title);
  return hidden.some(function (h) {
    if (h.dueDate !== day) return false;
    return (h.src && t.src && h.src === t.src) || (h.titleKey && h.titleKey === tk);
  });
}

/* ---------- 내보내기 파일 → 목록 다시 만들기 ---------- */
function processExports() {
  try { ensureTriggers_(); } catch (err) { console.warn(err); }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return null;  // 이미 처리 중이면 다음 기회에
  const summary = [];
  const note = function (m) { console.log(m); summary.push(m); };
  try {
    const t0 = Date.now();
    const folder = getExportFolder_();
    const doneFolder = getSubFolder_(folder, '처리완료');
    const files = [];
    const it = folder.getFiles();
    while (it.hasNext()) files.push(it.next());
    files.sort(function (a, b) { return a.getDateCreated() - b.getDateCreated(); });   // 오래된 것부터

    if (!files.length) note('폴더에 새 내보내기 파일이 없습니다.');
    files.forEach(function (f) {
      if (Date.now() - t0 > 4 * 60 * 1000) { note('시간 부족 → 다음 확인 때 처리: ' + f.getName()); return; }
      const name = f.getName();
      const mime = f.getMimeType();
      if (/^application\/vnd\.google-apps/.test(mime) || /^(image|video|audio)\//.test(mime)) {
        console.log('건너뜀(카톡 내보내기 아님): ' + name + ' / ' + mime);
        return;
      }
      let texts = [];
      try { texts = extractTexts_(f.getBlob()); }
      catch (err) { console.warn('파일을 읽지 못함: ' + name + ' / ' + err); return; }

      let found = false, ok = true;
      texts.forEach(function (raw) {
        const parsed = parseKakaoExport_(raw, name);
        if (!parsed.room) {
          console.warn('방 이름을 못 찾음: ' + name + '\n첫 줄: ' + raw.split(/\r?\n/)[0] +
                       '\n→ CONFIG.ROOMS 이름과 비교해 보세요: ' + CONFIG.ROOMS.join(', '));
          return;
        }
        if (!parsed.messages.length) {
          console.warn('메시지를 하나도 못 읽음: ' + name + '\n' + raw.split(/\r?\n/).slice(1, 6).join('\n'));
          return;
        }
        found = true;
        const r = rebuildRoom_(parsed.room, parsed.messages);
        ok = !!r && ok;
        note(r ? r : parsed.room + ': AI 서버가 붐벼서 실패 → 기존 목록 유지, ' + CHECK_MINUTES + '분 뒤 자동 재시도');
      });
      if (found && ok) f.moveTo(doneFolder);
      else if (!found) note('읽을 수 없는 파일: ' + name);
    });
  } finally {
    lock.releaseLock();
  }
  return summary;
}

/* 한 방의 자동 항목을 최근 공지로 통째로 다시 만듦. AI가 끝까지 성공했을 때만 교체 */
/* 한 방의 자동 항목 갱신.
 * - 지난번에 읽은 메시지가 그대로면: 새로 올라온 메시지만 AI가 읽고 기존 목록을 고침(증분)
 * - 지난번 메시지 중 삭제·수정된 게 있거나 처음이면: 최근 공지로 목록을 처음부터 다시 만듦
 * - AI가 끝까지 성공했을 때만 교체(실패하면 기존 목록 유지) */
function rebuildRoom_(room, messages) {
  const since = Date.now() - CONFIG.REBUILD_DAYS * 864e5;
  savePolls_(room, messages, since);
  const msgs = messages.filter(function (m) {
    if (m.time.getTime() < since) return false;
    const s = m.text.trim();
    if (s.length < 2) return false;
    if (/^(삭제된 메시지입니다\.?|메시지가 삭제되었습니다\.?)$/.test(s)) return false;
    if (/^(사진|동영상|이모티콘|파일|사진 \d+장|음성메시지)$/.test(s)) return false;
    return true;
  }).map(function (m) {
    const key = [room, fmt_(m.time), m.sender, norm_(m.text).slice(0, 20)].join('|');
    return { room: room, sender: m.sender, time: fmt_(m.time), text: m.text, key: key,
             h: fmt_(m.time) + '|' + shortHash_(m.sender + '|' + m.text) };
  });

  // 지난번 상태와 비교
  const prev = loadRoomState_(room);
  const cutoff = fmt_(new Date(since));
  const cur = {};
  msgs.forEach(function (m) { cur[m.h] = true; });
  let full = !prev || CONFIG.SUPPLIES;
  let reason = !prev ? '처음 정리' : '';
  if (prev) {
    const gone = prev.filter(function (h) { return h.slice(0, 16) >= cutoff && !cur[h]; });
    if (gone.length) { full = true; reason = '삭제·수정된 메시지 ' + gone.length + '개'; }
  }
  const seen = {};
  (prev || []).forEach(function (h) { seen[h] = true; });
  const todo = full ? msgs : msgs.filter(function (m) { return !seen[m.h]; });

  const props = PropertiesService.getScriptProperties();
  const today = fmt_(new Date()).slice(0, 10);
  const sweepKey = 'sweep_' + room;
  const needSweep = !full && props.getProperty(sweepKey) !== today;   // 하루 한 번 놓친 항목 재확인

  let list = full ? [] : readTasks_().filter(function (t) {
    return t.source !== 'manual' && t.room === room && t.status === 'open';
  });
  const byKey = {};
  msgs.forEach(function (m) { byKey[m.key] = m; });
  // 기존 항목 중 원문에 적힌 날짜와 다르게 저장된 것 바로잡기
  let fixedN = 0;
  list.forEach(function (t) {
    if (t.src && byKey[t.src]) {
      const d = fixDueBySource_(t.due, byKey[t.src]);
      if (d !== t.due) { t.due = d; fixedN++; }
    }
  });

  if (!full && !todo.length && !needSweep && !fixedN) {
    props.setProperty('lastSync', fmt_(new Date()));
    return room + ': 새 메시지 없음 (변경 없음)';
  }
  let slist = [];
  for (let i = 0; i < todo.length; i += CONFIG.BATCH) {
    const batch = todo.slice(i, i + CONFIG.BATCH).map(function (m, j) { m.i = j; return m; });
    let result;
    try {
      result = callLLM_(buildPrompt_(list.map(taskForPrompt_), batch, slist.map(supplyForPrompt_)));
    } catch (err) {
      console.error(room + ' 처리 중 오류: ' + err);
      return false;                     // 기존 목록은 그대로 유지
    }
    list = applyOpsMem_(list, result.ops || [], batch, room);
    if (CONFIG.SUPPLIES) slist = applySupplyOpsMem_(slist, result.ops || [], batch, room);
  }

  // 하루 한 번: 최근 공지 전체를 다시 훑되, 기존 목록에 '없는 것만' 추가 (기존 항목은 건드리지 않음)
  let swept = -1;
  if (needSweep) {
    swept = 0;
    let ok = true;
    for (let i = 0; i < msgs.length && ok; i += CONFIG.BATCH) {
      const batch = msgs.slice(i, i + CONFIG.BATCH).map(function (m, j) { m.i = j; return m; });
      try {
        const r = callLLM_(buildPrompt_(list.map(taskForPrompt_), batch, []));
        const adds = (r.ops || []).filter(function (op) {
          if (op.op !== 'add' || !op.title) return false;
          const due = normDue_(op.due);
          return due && !list.some(function (t) { return t.status === 'open' && similarTask_(t, { title: op.title, due: due }); });
        });
        const before = list.length;
        list = applyOpsMem_(list, adds, batch, room);
        swept += list.length - before;
      } catch (err) {
        console.warn(room + ' 재확인 중 오류(다음에 다시 시도): ' + err);
        ok = false;
      }
    }
    if (ok) props.setProperty(sweepKey, today);
  }

  // 링크 없는 기존 항목: 원본 공지에 링크가 하나뿐이면 그 링크를 붙임
  list.forEach(function (t) {
    if (!t.link && t.src && byKey[t.src]) t.link = pickLink_('', byKey[t.src], []);
  });

  const open = list.filter(function (t) { return t.status === 'open' && t.due; });
  writeAutoTasks_(room, open);
  if (CONFIG.SUPPLIES) writeAutoSupplies_(room, slist.filter(function (x) { return x.status === 'open' && x.items; }));
  saveRoomState_(room, msgs.map(function (m) { return m.h; }));
  PropertiesService.getScriptProperties().setProperty('lastSync', fmt_(new Date()));
  CacheService.getScriptCache().remove('page');
  if (full) props.setProperty(sweepKey, today);   // 처음부터 만든 날은 재확인 불필요
  return (full
    ? room + ': ' + reason + ' → 최근 ' + CONFIG.REBUILD_DAYS + '일 공지 ' + msgs.length + '개로 다시 만듦, 일정 ' + open.length + '개'
    : room + ': 새 메시지 ' + todo.length + '개 반영, 일정 ' + open.length + '개') +
    (swept >= 0 ? ' (오늘의 재확인: 놓친 일정 ' + swept + '개 추가)' : '');
}

/* 방별로 '지난번에 읽은 메시지' 목록 보관 (시트 roomstate) */
/* 카톡 톡게시판 투표: 내보내기 파일엔 마감 시각이 없어서, 시작~종료 기록으로 '진행 중'만 추적 */
function savePolls_(room, messages, since) {
  const polls = {};
  messages.forEach(function (m) {
    if (m.time.getTime() < since) return;
    const t = m.text.trim();
    let r;
    if ((r = /^톡게시판 '투표': ?([\s\S]+)$/.exec(t))) {
      polls[r[1].trim()] = { title: r[1].trim(), room: room, since: fmt_(m.time), soon: false, closed: false };
    } else if ((r = /^톡게시판 '투표 종료 전 알림': ?([\s\S]+)$/.exec(t))) {
      const k = r[1].trim();
      polls[k] = polls[k] || { title: k, room: room, since: fmt_(m.time), closed: false };
      polls[k].soon = fmt_(m.time);
    } else if ((r = /^톡게시판 '투표 종료': ?([\s\S]+)$/.exec(t))) {
      if (polls[r[1].trim()]) polls[r[1].trim()].closed = true;
    }
  });
  const open = Object.keys(polls).map(function (k) { return polls[k]; }).filter(function (p) { return !p.closed; });
  PropertiesService.getScriptProperties().setProperty('polls_' + room, JSON.stringify(open).slice(0, 8000));
}
function openPolls_(tasks) {
  const props = PropertiesService.getScriptProperties();
  let out = [];
  CONFIG.ROOMS.forEach(function (room) {
    try { out = out.concat(JSON.parse(props.getProperty('polls_' + room) || '[]')); } catch (e) {}
  });
  // 같은 투표가 날짜 있는 일정으로 이미 잡혀 있으면 빼기
  return out.filter(function (p) {
    return !tasks.some(function (t) {
      return /투표/.test(t.title) && similarTask_({ title: t.title, due: 'x' }, { title: p.title + ' 투표', due: 'x' });
    });
  });
}

function shortHash_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8)).slice(0, 10);
}
function loadRoomState_(room) {
  const vals = sheet_(SH_STATE).getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === room && vals[i][1]) {
      try { return JSON.parse(String(vals[i][1])); } catch (e) { return null; }
    }
  }
  return null;
}
function saveRoomState_(room, hashes) {
  const sh = sheet_(SH_STATE);
  const vals = sh.getDataRange().getValues();
  const data = JSON.stringify(hashes);
  if (data.length > 45000) return;      // 셀 용량 초과 시 저장 안 함 → 다음엔 처음부터 다시 만듦
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === room) {
      sh.getRange(i + 1, 2, 1, 2).setNumberFormat('@').setValues([[data, fmt_(new Date())]]);
      return;
    }
  }
  appendText_(sh, [room, data, fmt_(new Date())]);
}
/* 처음부터 다시 만들고 싶을 때 실행 (방별 기록 삭제) */
function resetRoomState() {
  const sh = sheet_(SH_STATE);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
}

function taskForPrompt_(t) { return { id: t.id, title: t.title, due: t.due || null, detail: t.detail }; }

/* 원문에 '11/29', '11월 29일', '11.29(일)'처럼 날짜가 직접 적혀 있는데
 * AI가 그중 어느 것도 아닌 날짜를 적었으면, 원문 날짜(여럿이면 가장 가까운 것)로 바로잡음. 시각은 유지 */
function explicitDates_(text, msgTime) {
  const t = String(text || '').replace(/https?:\/\/\S+/gi, ' ');
  const base = String(msgTime || fmt_(new Date()));
  const y0 = Number(base.slice(0, 4)), m0 = Number(base.slice(5, 7));
  const out = [];
  const push = function (mo, d) {
    mo = Number(mo); d = Number(d);
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return;
    let y = y0;
    if (mo < m0 - 6) y++; else if (mo > m0 + 6) y--;           // 연말·연초 넘어가는 경우
    const s = y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
    if (out.indexOf(s) === -1) out.push(s);
  };
  let m;
  const re1 = /(^|[^\d\/.#-])(\d{1,2})\s*\/\s*(\d{1,2})(?![\d\/])/g;        // 11/29
  while ((m = re1.exec(t))) push(m[2], m[3]);
  const re2 = /(\d{1,2})\s*월\s*(\d{1,2})\s*일/g;                              // 11월 29일
  while ((m = re2.exec(t))) push(m[1], m[2]);
  const re3 = /(^|[^\d.])(\d{1,2})\.(\d{1,2})\s*\(?\s*[월화수목금토일]/g;       // 11.29(일)
  while ((m = re3.exec(t))) push(m[2], m[3]);
  return out;
}
function fixDueBySource_(due, srcMsg) {
  if (!due || !srcMsg) return due;
  const dates = explicitDates_(srcMsg.text, srcMsg.time);
  const day = String(due).slice(0, 10);
  if (!dates.length || dates.indexOf(day) !== -1) return due;
  // '다음날까지', '3일 후' 처럼 적힌 날짜에서 계산하는 표현이 있으면 AI 판단을 그대로 둠
  if (/다음\s*날|익일|전날|하루\s*전|이틀|\d+\s*일\s*(후|뒤|전)|당일\s*(밤|자정)/.test(String(srcMsg.text))) return due;
  const dist = function (a) { return Math.abs(new Date(a) - new Date(day)); };
  const best = dates.slice().sort(function (a, b) { return dist(a) - dist(b); })[0];
  if (dist(best) > 3 * 864e5) return due;                      // 너무 멀면 다른 일정일 수 있으니 그대로
  return best + String(due).slice(10);
}

/* 링크는 http(s)만 허용 */
function safeLink_(v) {
  const s = String(v == null ? '' : v).trim();
  return /^https?:\/\/[^\s<>"']+$/i.test(s) ? s.slice(0, 1000) : '';
}
function urlsIn_(text) {
  return (String(text || '').match(/https?:\/\/[^\s<>"']+/gi) || []).map(function (u) { return u.replace(/[.,!?)\]]+$/, ''); });
}
/* AI가 고른 링크는 실제 메시지에 있는 주소일 때만 인정. 없으면 원본 메시지에 링크가 하나뿐일 때 그것을 사용 */
function pickLink_(aiLink, srcMsg, batch) {
  const want = safeLink_(aiLink);
  if (want) {
    const found = batch.some(function (m) { return urlsIn_(m.text).indexOf(want) !== -1; });
    if (found) return want;
  }
  if (srcMsg) {
    const urls = urlsIn_(srcMsg.text);
    if (urls.length === 1) return safeLink_(urls[0]);
  }
  return '';
}

function applyOpsMem_(list, ops, batch, room) {
  const now = fmt_(new Date());
  ops.forEach(function (op) {
    if (op.op === 'add' && op.title) {
      let due = normDue_(op.due);
      if (!due) return;
      if (batch[Number(op.src)]) due = fixDueBySource_(due, batch[Number(op.src)]);   // AI 날짜 실수 보정
      const src = batch[Number(op.src)] ? batch[Number(op.src)].key : '';
      list.push({ id: newId_(), title: String(op.title).slice(0, 60), due: due, room: room, repeat: op.repeat === 'weekly' ? 'weekly' : '',
                  link: pickLink_(op.link, batch[Number(op.src)], batch),
                  detail: String(op.detail || ''), status: 'open', created: now, updated: now,
                  source: 'auto', src: src });
    } else if (op.op === 'update') {
      const t = list.filter(function (x) { return x.id === op.id; })[0];
      if (!t) return;
      if (op.title) t.title = String(op.title).slice(0, 60);
      if (op.due) { const d = normDue_(op.due); if (d) t.due = d; }
      if (op.detail) t.detail = String(op.detail);
      if (op.link) { const l = pickLink_(op.link, null, batch); if (l) t.link = l; }
    } else if (op.op === 'cancel') {
      const t = list.filter(function (x) { return x.id === op.id; })[0];
      if (t) t.status = 'cancelled';
    }
  });
  return list;
}

function supplyForPrompt_(x) { return { id: x.id, subject: x.subject, date: x.date || null, items: x.items, detail: x.detail }; }

function applySupplyOpsMem_(slist, ops, batch, room) {
  const now = fmt_(new Date());
  const subjects = allSubjects_();
  ops.forEach(function (op) {
    if (op.op === 'supply' && op.items && subjects.indexOf(op.subject) !== -1) {
      const date = op.date ? normDue_(op.date).slice(0, 10) : '';
      if (op.date && !date) return;
      const src = batch[Number(op.src)] ? batch[Number(op.src)].key : '';
      slist.push({ id: newId_(), subject: op.subject, date: date, items: String(op.items).slice(0, 300),
                   detail: String(op.detail || '').slice(0, 300), room: room, status: 'open', updated: now,
                   source: 'auto', src: src });
    } else if (op.op === 'supply_update') {
      const x = slist.filter(function (y) { return y.id === op.id; })[0];
      if (!x) return;
      if (op.items) x.items = String(op.items).slice(0, 300);
      if (op.detail) x.detail = String(op.detail).slice(0, 300);
      if (op.date !== undefined) { const d = op.date ? normDue_(op.date).slice(0, 10) : ''; if (!op.date || d) x.date = d; }
    } else if (op.op === 'supply_cancel') {
      const x = slist.filter(function (y) { return y.id === op.id; })[0];
      if (x) x.status = 'cancelled';
    }
  });
  return slist;
}

function writeAutoSupplies_(room, newRows) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SH_SUP);
    const vals = sh.getDataRange().getValues();
    const keep = [];
    for (let i = 1; i < vals.length; i++) {
      if (!vals[i][0]) continue;
      const x = rowToSupply_(vals[i]);
      if (x.source !== 'manual' && x.room === room) continue;      // 이 방의 자동 항목은 교체
      keep.push(padTo_(vals[i], SUP_HEAD.length));
    }
    newRows.forEach(function (x) {
      keep.push([x.id, x.subject, x.date, x.items, x.detail, x.room, 'open', x.updated, 'auto', x.src]);
    });
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, SUP_HEAD.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, SUP_HEAD.length).setNumberFormat('@').setValues(keep);
  } finally {
    lock.releaseLock();
  }
}

function writeAutoTasks_(room, newTasks) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SH_TASK);
    const vals = sh.getDataRange().getValues();
    const keep = [];
    for (let i = 1; i < vals.length; i++) {
      if (!vals[i][0]) continue;
      const t = rowToTask_(vals[i]);
      if (t.source !== 'manual' && t.room === room) continue;      // 이 방의 자동 항목은 교체
      keep.push(pad_(vals[i]));
    }
    newTasks.forEach(function (t) {
      keep.push([t.id, t.title, t.due, t.room, t.detail, 'open', t.created, t.updated, 'auto', t.src, t.repeat === 'weekly' ? 'weekly' : '', safeLink_(t.link)]);
    });
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TASK_HEAD.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, TASK_HEAD.length).setNumberFormat('@').setValues(keep);
  } finally {
    lock.releaseLock();
  }
}

/* ---------- AI ---------- */
function buildPrompt_(known, msgs, knownSup) {
  const on = CONFIG.SUPPLIES;
  const supRules = on ? [
    '## 실습 준비물 규칙',
    '- 정규 실습 시간표: ' + labsText_(),
    '- subject는 반드시 이 중 하나: ' + allSubjects_().join(', '),
    '- 줄임말도 알맞은 과목으로 연결하라 (예: 보존·수복→보존수복학, 엔도·근관→근관치료학, 크라운·브릿지·금관→금관가공의치학, 파샬·RPD·국소→국소의치학, 덴처·총의치·CD→총의치학, 치주→치주학, 교정→교정학, 소아→소아치과학, 예방→예방치과학). 어느 과목인지 알 수 없으면 supply 하지 마라.',
    '- 실습에 가져와야 할 물품·기구·재료·복장·출력물이 공지되면 supply 하라.',
    '- 특정 날짜 실습에만 해당하면 date에 그 날짜("YYYY-MM-DD"). "다음 실습", "이번 주 실습" 같은 표현은 위 시간표와 메시지 time으로 실제 날짜를 계산하라.',
    '- "매 실습", "앞으로", "학기 내내"처럼 계속 챙겨야 하면 date는 null.',
    '- items는 쉼표로 구분한 물품 목록(예: "러버댐 키트, 핸드피스, 실습 가운"). detail에는 수량·주의사항을 짧게.',
    '- 이미 있는 준비물이 바뀌면 supply_update(id 사용), 필요 없어졌다고 하면 supply_cancel.',
    '- 준비물은 일정의 detail에도 적어도 되지만, 실습 준비물이면 supply도 반드시 함께 만들어라.',
    ''
  ] : [];
  return [
    '너는 치의학전문대학원 학급의 공지 비서다. 카카오톡 공지방 메시지에서 학생들이 챙겨야 할 ' + (on ? '"마감·일정"과 "실습 준비물"을' : '"마감·일정"을') + ' 뽑는다.',
    '현재 시각(KST): ' + fmt_(new Date()),
    '',
    '## 규칙',
    '- 대상: 마감기한이나 날짜가 있는 모든 것. 제출·과제·레포트·자체평가, 검사·재검, 신청·접수·참가 신청, 설문·수요조사·링크/시트 작성, 투표, 공동구매·주문, 회비·납부·환불, 서명·확인, 댓글/선착순 신청, 사진·서류 제출, 실습/시험/특강/학회/행사 일정, 출결 관련 지시.',
    '- 희망자만 하는 것(선택 사항)이라도 마감이 있으면 add 하고 detail 맨 앞에 "희망자만"이라고 적어라.',
    '- 그 일을 하려면 열어야 하는 링크(구글 시트·설문 폼·신청 페이지 등)가 메시지에 있으면 link에 그 주소를 글자 하나 바꾸지 말고 그대로 넣어라. 링크가 여러 개면 그 일에 해당하는 것 하나만. 없으면 link는 "".',
    '- "매주 ○요일까지", "매주 ○요일 ○시"처럼 매주 반복되는 마감은 메시지 time 이후 처음 오는 그 요일을 due로 add 하고 "repeat":"weekly"를 넣어라.',
    '- 투표 안내(예: "○일 ○시까지 투표 부탁드립니다")는 "○○ 투표" 제목으로 add 하라. "톡게시판 \'투표\'" 같은 시스템 줄은 날짜가 없으면 무시해도 된다(따로 처리함).',
    '- 날짜가 명확히 제시된 것만 add 하라. "추후 공지", "곧", "빠른 시일 내" 처럼 날짜 자체를 특정할 수 없으면 add 하지 마라.',
    '- 날짜는 있는데 시각만 정해지지 않았으면("시간 추후", "시간 미정", "시간은 추후 공지") 반드시 날짜만으로 add 하고 detail 맨 앞에 "시각 추후 공지"라고 적어라.',
    '- "11/2", "11/2월", "11.2(월)", "11월 2일"처럼 쓰인 것은 모두 날짜다. 연도가 없으면 메시지 time에 가장 가까운 미래 날짜로 정하라.',
    '- 한 메시지 안에 여러 일정이 섞여 있으면(예: 실습 공지 끝에 붙은 검사·제출·재검 안내) 하나도 빠뜨리지 말고 각각 add 하라.',
    '- 괄호 안이나 메시지 끝에 덧붙인 일정도 일정이다. 예: "(월욜 11/30 검사 / 시간미정)" → 11/30 검사로 add (detail에 "시각 추후 공지").',
    '- 메시지에 "메시지가 삭제되었습니다" 같은 줄이 섞여 있어도 나머지 내용은 정상 공지로 읽어라.',
    '- 한두 줄짜리 짧은 공지도 놓치지 마라. "검사", "제출", "확인", "재검" 같은 말과 날짜·시각(또는 "○○까지")이 함께 있으면 반드시 add 하라.',
    '- "○일 ○시까지 기공실(실습실) 이용", "○시까지 완료" 처럼 검사·과제 공지에 붙은 시각은 그 일을 끝내야 하는 마감으로 보고 due에 넣어라.',
    '- 공지에 조별 명단·번호·담당자 이름이 길게 섞여 있어도, 학생들이 기한까지 해야 할 일(점검·확인·제출·신청·준비 등)이 있으면 반드시 add 하라. 명단 때문에 단순 안내로 판단하지 마라.',
    '- 번호 목록(1. 2. 3. …)으로 된 점검·준비 항목은 하나의 할 일로 묶어 add 하고, 항목 요약은 detail에 적어라. 담당자에게 알리라는 지시도 detail에 포함하라.',
    '- "이번주 ○요일", "다음주 ○요일", "○요일까지"는 그 메시지의 time 날짜를 기준으로 계산하라. 이번주 = 메시지가 올라온 날이 속한 월~일 주.',
    '- 기존 목록에 있는 항목은 다시 add 하지 마라. 새 메시지가 기존 항목을 바꾸거나(시간 변경·연기) 취소하면 update/cancel 하라.',
    '- 제출·신청류는 마감 시각을, 실습·시험·행사류는 시작 시각을 due로 한다. "오후 6시"→18:00, "자정까지"→23:59, "정오"→12:00.',
    '- 준비물·지참물·장소·대상(조, 번호)은 따로 add 하지 말고 해당 일정의 detail에 넣어라.',
    '- 무시: 인사, "넵/확인했습니다" 같은 답장, 날짜도 할 일도 없는 단순 안내. 애매하면 무시하지 말고 add 하라.',
    '- "내일", "다음 주 화요일", "이번 주 금요일까지" 같은 상대 날짜는 해당 메시지의 time 기준으로 절대 날짜로 바꿔라.',
    '- due 형식: 시각이 있으면 "YYYY-MM-DD HH:mm"(24시간제), 날짜만 있으면 "YYYY-MM-DD".',
    '- 기존 목록에 이미 있는 일을 다시 언급·변경·연기하면 add 하지 말고 update(id 사용). 취소되면 cancel.',
    '- 한 메시지에 일정이 여러 개면 각각 add (예: 실습 일정과 보고서 제출은 별개).',
    '- title: 25자 이내 명사형(예: "보존 실습 보고서 제출"). detail: 한두 줄, 없으면 "".',
    '- add 할 때 src에는 그 내용이 나온 메시지의 i 값을 넣어라.',
    '',
    ...supRules,
    '## 출력 (JSON만, 설명 금지)',
    '{"ops":[{"op":"add","src":0,"title":"","due":"","detail":"","repeat":"","link":""},{"op":"update","id":"","title":"","due":"","detail":"","link":""},{"op":"cancel","id":""}' +
      (on ? ',\n {"op":"supply","src":0,"subject":"","date":null,"items":"","detail":""},{"op":"supply_update","id":"","date":null,"items":"","detail":""},{"op":"supply_cancel","id":""}' : '') + ']}',
    '없으면 {"ops":[]}',
    '',
    '## 기존 일정 목록',
    JSON.stringify(known),
    '',
    on ? '## 기존 준비물 목록\n' + JSON.stringify(knownSup || []) : '',
    '',
    '## 메시지 (시간순)',
    JSON.stringify(msgs.map(function (m) { return { i: m.i, sender: m.sender, time: m.time, text: m.text }; }))
  ].join('\n');
}

function callLLM_(prompt) {
  const props = PropertiesService.getScriptProperties();
  let text = '';
  if (CONFIG.LLM === 'claude') {
    const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-api-key': props.getProperty('ANTHROPIC_API_KEY'), 'anthropic-version': '2023-06-01' },
      payload: JSON.stringify({ model: CONFIG.CLAUDE_MODEL, max_tokens: 8000,
                                messages: [{ role: 'user', content: prompt }] })
    });
    if (res.getResponseCode() !== 200) throw new Error('Claude ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
    text = JSON.parse(res.getContentText()).content.map(function (c) { return c.text || ''; }).join('');
  } else {
    // 서버가 붐비면(503/429/500) 잠시 쉬었다 재시도하고, 그래도 안 되면 다른 모델로 넘어감
    const models = [CONFIG.GEMINI_MODEL].concat(CONFIG.GEMINI_FALLBACKS || [])
      .filter(function (m, i, a) { return m && a.indexOf(m) === i; });
    let data = null, lastErr = '';
    for (let mi = 0; mi < models.length && !data; mi++) {
      for (let attempt = 0; attempt < 2 && !data; attempt++) {
        const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[mi] + ':generateContent', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          headers: { 'x-goog-api-key': props.getProperty('GEMINI_API_KEY') },
          payload: JSON.stringify({
            contents: [{ role: 'user', parts: [{ text: prompt }] }],
            generationConfig: { responseMimeType: 'application/json' }
          })
        });
        const code = res.getResponseCode();
        if (code === 200) { data = JSON.parse(res.getContentText()); break; }
        lastErr = 'Gemini ' + models[mi] + ' ' + code + ': ' + res.getContentText().slice(0, 200);
        if (code === 404) break;                                   // 없는 모델 → 다음 모델
        if ([429, 500, 503].indexOf(code) === -1) throw new Error(lastErr);   // 키 오류 등은 바로 중단
        console.log(lastErr.slice(0, 80) + ' → 재시도');
        Utilities.sleep(attempt === 0 ? 4000 : 10000);
      }
    }
    if (!data) { const e = new Error(lastErr); e.busy = true; throw e; }
    const cand = (data.candidates || [])[0];
    const parts = (cand && cand.content && cand.content.parts) || [];
    text = parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('');
  }
  return parseJson_(text);
}

function parseJson_(text) {
  const s = text.indexOf('{');
  const e = text.lastIndexOf('}');
  if (s === -1 || e === -1) throw new Error('JSON 없음: ' + text.slice(0, 200));
  return JSON.parse(text.slice(s, e + 1));
}

/* ---------- 파일 읽기 ---------- */
/* 파일 → 텍스트 목록 (txt, zip, 안드로이드 공유로 생긴 메일 형식(message/rfc822) 모두) */
function extractTexts_(blob) {
  const bytes = blob.getBytes();
  if (bytes.length > 1 && bytes[0] === 0x50 && bytes[1] === 0x4B) {   // zip
    return zipTexts_(blob);
  }
  const raw = blob.getDataAsString('UTF-8').replace(/^\uFEFF/, '');
  if (/카카오톡 대화|KakaoTalk/i.test(raw.split(/\r?\n/).slice(0, 3).join('\n'))) return [raw];
  if (/^[A-Za-z-]+:[^\n]*\r?\n/.test(raw) && /\r?\n\r?\n/.test(raw)) {   // 메일 형식
    const out = mimeTexts_(raw);
    if (out.length) return out;
  }
  return [raw];
}

function zipTexts_(blob) {
  return Utilities.unzip(blob)
    .filter(function (b) { return /\.txt$/i.test(b.getName()); })
    .map(function (b) { return b.getDataAsString('UTF-8').replace(/^\uFEFF/, ''); });
}

function mimeTexts_(raw) {
  const sep = /\r?\n\r?\n/.exec(raw);
  const headText = raw.slice(0, sep.index).replace(/\r?\n[ \t]+/g, ' ');
  const body = raw.slice(sep.index + sep[0].length);
  const hdr = {};
  headText.split(/\r?\n/).forEach(function (l) {
    const i = l.indexOf(':');
    if (i > 0) hdr[l.slice(0, i).trim().toLowerCase()] = l.slice(i + 1).trim();
  });
  const ctype = hdr['content-type'] || 'text/plain';
  const enc = (hdr['content-transfer-encoding'] || '').toLowerCase();

  const bm = /boundary="?([^";]+)"?/i.exec(ctype);
  if (/^multipart\//i.test(ctype) && bm) {
    let out = [];
    body.split('--' + bm[1]).slice(1).forEach(function (part) {
      if (/^--/.test(part)) return;                       // 끝 표시
      part = part.replace(/^\r?\n/, '');
      if (!/\r?\n\r?\n/.test(part)) return;
      out = out.concat(mimeTexts_(part));
    });
    return out;
  }

  if (enc === 'base64') {
    const b = Utilities.newBlob(Utilities.base64Decode(body.replace(/\s+/g, '')));
    const by = b.getBytes();
    if (by.length > 1 && by[0] === 0x50 && by[1] === 0x4B) return zipTexts_(b);
    if (/^(text\/|application\/octet-stream)/i.test(ctype) || /\.txt/i.test(ctype + (hdr['content-disposition'] || ''))) {
      return [b.getDataAsString('UTF-8').replace(/^\uFEFF/, '')];
    }
    return [];
  }
  if (enc === 'quoted-printable') return [qpDecode_(body)];
  if (/^text\//i.test(ctype) || !hdr['content-type']) return [body];
  return [];
}

function qpDecode_(s) {
  s = s.replace(/=\r?\n/g, '').replace(/%/g, '%25').replace(/=([0-9A-Fa-f]{2})/g, '%$1');
  try { return decodeURIComponent(s); } catch (e) { return s; }
}

/* 카톡 내보내기 파싱 (모바일·PC 형식 모두) */
function parseKakaoExport_(text, fileName) {
  text = String(text).replace(/^\uFEFF/, '');
  const lines = text.split(/\r?\n/);
  const head = lines.slice(0, 3).join('\n');
  let room = '';
  const nsp = function (s) { return String(s || '').replace(/[\s_]+/g, ''); };   // 띄어쓰기·밑줄 차이 무시
  // 원래 이름 + 바뀐 이름 후보를 긴 것부터 비교 (짧은 이름이 긴 이름 안에 들어 있는 경우 대비)
  const aliases = CONFIG.ROOM_ALIASES || {};
  const cands = CONFIG.ROOMS.map(function (r) { return [r, r]; })
    .concat(Object.keys(aliases).map(function (a) { return [a, aliases[a]]; }))
    .sort(function (x, y) { return nsp(y[0]).length - nsp(x[0]).length; });
  cands.forEach(function (c) {
    if (!room && (nsp(head).indexOf(nsp(c[0])) !== -1 || nsp(fileName).indexOf(nsp(c[0])) !== -1)) room = c[1];
  });

  const reMobile = /^(\d{4})[년.]\s*(\d{1,2})[월.]\s*(\d{1,2})[일.]?\s*(오전|오후)\s*(\d{1,2}):(\d{2}),\s*(.+?)\s:\s([\s\S]*)$/;
  const reMobileSys = /^(\d{4})[년.]\s*(\d{1,2})[월.]\s*(\d{1,2})[일.]?\s*(오전|오후)\s*\d{1,2}:\d{2}(,|$)/;
  const reDateHead = /^(\d{4})[년.]\s*(\d{1,2})[월.]\s*(\d{1,2})[일.]?\s*([월화수목금토일](요일)?)?\s*$/;
  const rePcDate = /^-{3,}\s*(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일/;
  const rePcMsg = /^\[(.+?)\]\s\[(오전|오후)\s*(\d{1,2}):(\d{2})\]\s([\s\S]*)$/;

  const out = [];
  let cur = null;
  let pcDate = null;
  function flush() { if (cur) { cur.text = cur.text.trim(); out.push(cur); } cur = null; }

  for (let i = 1; i < lines.length; i++) {
    const line = lines[i];
    let m;
    if ((m = reMobile.exec(line))) {
      flush();
      cur = { sender: m[7], time: kst_(m[1], m[2], m[3], hour24_(m[4], m[5]), m[6]), text: m[8] };
    } else if ((m = rePcDate.exec(line))) {
      flush(); pcDate = [m[1], m[2], m[3]];
    } else if (pcDate && (m = rePcMsg.exec(line))) {
      flush();
      cur = { sender: m[1], time: kst_(pcDate[0], pcDate[1], pcDate[2], hour24_(m[2], m[3]), m[4]), text: m[5] };
    } else if (reDateHead.test(line) || reMobileSys.test(line)) {
      flush();
    } else if (/^\s*(메시지가 삭제되었습니다|삭제된 메시지입니다)\.?\s*$/.test(line)) {
      // 지워진 다른 메시지의 흔적(시각 없이 한 줄만 남음) → 앞 메시지에 붙이지 않음
      flush();
    } else if (cur) {
      cur.text += '\n' + line;
    }
  }
  flush();
  return { room: room, messages: out };
}

/* ---------- 유틸 ---------- */
function cell_(v) { return v instanceof Date ? fmt_(v) : String(v == null ? '' : v); }
/* 날짜 칸: 시트가 글자를 날짜로 바꿔버려 자정(00:00)이 붙었으면 '날짜만'으로 되돌림 */
function dateCell_(v) {
  if (!(v instanceof Date)) return String(v == null ? '' : v);
  const s = fmt_(v);
  return /00:00$/.test(s) ? s.slice(0, 10) : s;
}
/* 행 추가: 날짜가 자동 변환되지 않게 글자 형식으로 먼저 지정한 뒤 기록 */
function appendText_(sh, row) {
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);
}

function rowToTask_(r) {
  return { id: String(r[0]), title: String(r[1]), due: normDue_(dateCell_(r[2])), room: String(r[3] || ''),
           detail: String(r[4] || ''), status: String(r[5] || 'open'), created: cell_(r[6]), updated: cell_(r[7]),
           source: String(r[8] || 'auto'), src: String(r[9] || ''), repeat: String(r[10] || ''), link: safeLink_(r[11]) };
}

function readTasks_() {
  const vals = sheet_(SH_TASK).getDataRange().getValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) if (vals[i][0]) out.push(rowToTask_(vals[i]));
  return out;
}

function labsText_() {
  const wd = ['일', '월', '화', '수', '목', '금', '토'];
  return Object.keys(CONFIG.LABS).map(function (d) { return wd[d] + '요일: ' + CONFIG.LABS[d].join(', '); }).join(' / ');
}

function rowToSupply_(r) {
  return { id: String(r[0]), subject: String(r[1] || ''), date: dateCell_(r[2]).slice(0, 10), items: String(r[3] || ''),
           detail: String(r[4] || ''), room: String(r[5] || ''), status: String(r[6] || 'open'), updated: cell_(r[7]),
           source: String(r[8] || 'auto'), src: String(r[9] || '') };
}

function readSupplies_() {
  const vals = sheet_(SH_SUP).getDataRange().getValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) if (vals[i][0]) out.push(rowToSupply_(vals[i]));
  return out;
}

function padTo_(r, n) {
  const out = [];
  for (let i = 0; i < n; i++) out.push(r[i] instanceof Date ? dateCell_(r[i]) : (r[i] == null ? '' : r[i]));
  return out;
}

function readHidden_() {
  const vals = sheet_(SH_HIDDEN).getDataRange().getValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    if (!vals[i][1] && !vals[i][0]) continue;
    out.push({ src: String(vals[i][0] || ''), titleKey: String(vals[i][1] || ''), dueDate: dateCell_(vals[i][2]).slice(0, 10) });
  }
  return out;
}

function pad_(r) {
  const out = [];
  for (let i = 0; i < TASK_HEAD.length; i++) out.push(r[i] instanceof Date ? dateCell_(r[i]) : (r[i] == null ? '' : r[i]));
  return out;
}

function titleKey_(s) { return String(s || '').toLowerCase().replace(/[^0-9a-z가-힣]/g, ''); }
function newId_() { return Utilities.getUuid().slice(0, 8); }

/* 여러 날짜 표기를 "YYYY-MM-DD" 또는 "YYYY-MM-DD HH:mm"으로 */
function normDue_(d) {
  if (!d) return '';
  if (d instanceof Date) return dateCell_(d);
  if (/^\d{4}-\d{2}-\d{2} 00:00$/.test(String(d).trim())) return String(d).trim().slice(0, 10);   // 자정 = 시트 자동 변환 흔적 → 날짜만
  const s = String(d).trim();
  const m = /(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})일?(?:[T\s]+(?:(오전|오후)\s*)?(\d{1,2})(?::(\d{2})|시(?:\s*(\d{1,2})분?)?))?/.exec(s);
  if (!m) return '';
  const p = function (n) { return ('0' + n).slice(-2); };
  const date = m[1] + '-' + p(m[2]) + '-' + p(m[3]);
  if (m[5] === undefined) return date;
  let h = Number(m[5]);
  if (m[4]) h = hour24_(m[4], h);
  const mi = Number(m[6] || m[7] || 0);
  if (h > 23 || mi > 59) return date;
  return date + ' ' + p(h) + ':' + p(mi);
}

/* 마감 시점: 시각 있으면 그 시각, 날짜만 있으면 그날 23:59 */
function dueEnd_(due) {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2}))?$/.exec(due || '');
  if (!m) return null;
  return m[4] ? kst_(m[1], m[2], m[3], m[4], m[5]) : kst_(m[1], m[2], m[3], 23, 59);
}

function norm_(s) { return String(s).replace(/\s+/g, '').replace(/[.…]+$/, ''); }
function hour24_(ampm, h) { h = Number(h); if (ampm === '오전') return h === 12 ? 0 : h; return h === 12 ? 12 : h + 12; }
function kst_(y, mo, d, h, mi) { return new Date(Date.UTC(Number(y), Number(mo) - 1, Number(d), Number(h) - 9, Number(mi))); }
function fmt_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm'); }
function secret_(name) { return String(PropertiesService.getScriptProperties().getProperty(name) || '').trim(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ensureSheet_(ss, name, HEADS[name]);
}

function ensureSheet_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');   // 날짜 자동변환 방지
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}

function getExportFolder_() {
  const it = DriveApp.getFoldersByName(CONFIG.EXPORT_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CONFIG.EXPORT_FOLDER);
}
function getSubFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/* 로더(Code.gs)가 바깥에서 부를 수 있게 내보내는 함수들 */
return { doGet: doGet, doPost: doPost, setup: setup, processExports: processExports, testSample: testSample };
