/**
 * 투표 앱 백엔드 (Google Apps Script 웹 앱)
 * - 찬반 투표(yesno), 순위 투표(rank)
 * - 프런트엔드(vote/index.html)가 POST {fn, args} 로 호출 → {ok} 또는 {err} 반환
 *
 * 설치
 *  1) script.google.com → 새 프로젝트 → 이 파일 내용을 Code.gs 에 붙여 넣기
 *  2) 편집기에서 setup 함수를 한 번 실행(권한 승인) → 실행 로그에 관리자 키가 표시됨
 *  3) 배포 → 새 배포 → 유형: 웹 앱 / 실행 계정: 나 / 액세스: 모든 사용자 → 배포
 *  4) 나온 웹 앱 URL(…/exec)을 vote/index.html 의 API 상수에 넣기
 */

const TZ = 'Asia/Seoul';
const MAX_OPTIONS = 30;
const CACHE_SEC = 3; // 집계 캐시(초): 동시 접속자가 많아도 시트를 매번 읽지 않도록

/* ── 저장소 ── */
function P_() { return PropertiesService.getScriptProperties(); }
function adminKey_() {
  let k = P_().getProperty('ADMIN_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); P_().setProperty('ADMIN_KEY', k); }
  return k;
}
function book_() {
  const id = P_().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('투표 앱 데이터');
  const v = ss.getSheets()[0];
  v.setName('votes'); v.appendRow(['id', 'json', 'created', 'status']);
  const b = ss.insertSheet('ballots'); b.appendRow(['voteId', 'voter', 'name', 'json', 'updated']);
  P_().setProperty('SHEET_ID', ss.getId());
  return ss;
}
function sheet_(name) { return book_().getSheetByName(name); }

/** 편집기에서 한 번 실행: 데이터 시트를 만들고 관리자 키를 로그에 표시 */
function setup() {
  const ss = book_();
  Logger.log('데이터 시트: ' + ss.getUrl());
  Logger.log('관리자 키: ' + adminKey_());
}
/** 관리자 키를 새로 발급(유출 시) */
function resetAdminKey() { P_().deleteProperty('ADMIN_KEY'); Logger.log('새 관리자 키: ' + adminKey_()); }

/* ── 웹 앱 진입점 ── */
function doGet() { return ContentService.createTextOutput('vote api ok'); }
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = API[req.fn];
    if (!fn) throw new Error('알 수 없는 요청입니다.');
    out = { ok: fn.apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { err: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ── 공통 ── */
const str_ = (v, n) => String(v == null ? '' : v).trim().slice(0, n);
function checkAdmin_(key) { if (!key || String(key) !== adminKey_()) throw new Error('관리자 키가 올바르지 않습니다.'); }
function withLock_(f) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(10000)) throw new Error('요청이 몰려 있습니다. 잠시 후 다시 시도해 주세요.');
  try { return f(); } finally { l.releaseLock(); }
}
function findVoteRow_(id) {
  const sh = sheet_('votes'), n = sh.getLastRow();
  if (n < 2) return null;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return null;
}
function loadVote_(id) {
  id = str_(id, 40);
  const r = id && findVoteRow_(id);
  if (!r) throw new Error('투표를 찾을 수 없습니다. 링크를 다시 확인해 주세요.');
  return JSON.parse(sheet_('votes').getRange(r, 2).getValue());
}
function saveVote_(v) {
  const sh = sheet_('votes'), r = findVoteRow_(v.id);
  const row = [v.id, JSON.stringify(v), v.created, v.status];
  if (r) sh.getRange(r, 1, 1, 4).setValues([row]); else sh.appendRow(row);
  CacheService.getScriptCache().remove('t:' + v.id);
}
/** 마감 시각이 지나면 자동 마감으로 취급 */
function isOpen_(v) {
  if (v.status !== 'open') return false;
  if (v.deadline && Date.now() > new Date(v.deadline + ':00+09:00').getTime()) return false;
  return true;
}
function publicVote_(v) {
  return { id: v.id, title: v.title, desc: v.desc, type: v.type, options: v.options, rule: v.rule,
    deadline: v.deadline, show: v.show, needName: v.needName, anon: v.anon, open: isOpen_(v), status: v.status };
}
function ballots_(id) {
  const sh = sheet_('ballots'), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 5).getValues().filter(r => r[0] === id)
    .map(r => ({ voter: r[1], name: r[2], choice: JSON.parse(r[3]), updated: r[4] }));
}

/* ── 집계 ── */
function tally_(v, bs) {
  if (v.type === 'yesno') {
    const c = { yes: 0, no: 0, abstain: 0 };
    bs.forEach(b => { if (c[b.choice] != null) c[b.choice]++; });
    const total = c.yes + c.no + c.abstain;
    let pass;
    if (v.rule === 'twothirds') pass = total > 0 && c.yes * 3 >= total * 2;
    else if (v.rule === 'majority') pass = c.yes * 2 > total;
    else pass = c.yes > c.no; // simple: 찬성 > 반대
    return { type: 'yesno', total, counts: c, pass };
  }
  // 순위 투표: 보르다 점수 + 1순위 득표 + 즉석 결선(IRV)
  const n = v.options.length, borda = Array(n).fill(0), first = Array(n).fill(0);
  const rankSum = Array(n).fill(0), rankCnt = Array(n).fill(0);
  bs.forEach(b => b.choice.forEach((o, p) => {
    borda[o] += n - p; rankSum[o] += p + 1; rankCnt[o]++;
    if (p === 0) first[o]++;
  }));
  const rounds = [], alive = Array(n).fill(true);
  let winner = null;
  if (bs.length) {
    for (let guard = 0; guard < n; guard++) {
      const cnt = Array(n).fill(0); let active = 0;
      bs.forEach(b => { const top = b.choice.find(o => alive[o]); if (top != null) { cnt[top]++; active++; } });
      const live = cnt.map((c, i) => i).filter(i => alive[i]);
      const lead = live.reduce((a, i) => (cnt[i] > cnt[a] ? i : a), live[0]);
      if (live.length === 1 || cnt[lead] * 2 > active) { rounds.push({ counts: cnt, active }); winner = lead; break; }
      // 최하위 탈락. 동률이면 보르다 점수가 낮은 후보, 그것도 같으면 뒤 번호 후보
      const low = live.reduce((a, i) => (cnt[i] < cnt[a] || (cnt[i] === cnt[a] && borda[i] <= borda[a]) ? i : a), live[0]);
      rounds.push({ counts: cnt, active, out: low });
      alive[low] = false;
    }
  }
  return { type: 'rank', total: bs.length, borda, first, avg: rankSum.map((s, i) => (rankCnt[i] ? s / rankCnt[i] : null)), rounds, winner };
}
function cachedTally_(v) {
  const cache = CacheService.getScriptCache(), k = 't:' + v.id;
  const hit = cache.get(k);
  if (hit) return JSON.parse(hit);
  const t = tally_(v, ballots_(v.id));
  t.at = Utilities.formatDate(new Date(), TZ, 'HH:mm:ss');
  cache.put(k, JSON.stringify(t), CACHE_SEC);
  return t;
}

/* ── API ── */
const API = {
  apiVote(id) { return publicVote_(loadVote_(id)); },

  apiMyBallot(id, voter) {
    voter = str_(voter, 64);
    const b = ballots_(str_(id, 40)).find(x => x.voter === voter);
    return b ? { name: b.name, choice: b.choice } : null;
  },

  apiCast(id, voter, name, choice) {
    return withLock_(() => {
      const v = loadVote_(id);
      if (!isOpen_(v)) throw new Error('투표가 마감되어 저장하지 못했습니다.');
      voter = str_(voter, 64); name = str_(name, 40);
      if (!/^[A-Za-z0-9]{16,64}$/.test(voter)) throw new Error('잘못된 요청입니다. 페이지를 새로 고쳐 주세요.');
      if (v.needName && !name) throw new Error('이름을 입력해 주세요.');
      if (v.type === 'yesno') {
        if (['yes', 'no', 'abstain'].indexOf(choice) < 0) throw new Error('찬성·반대·기권 중 하나를 골라 주세요.');
      } else {
        if (!Array.isArray(choice) || !choice.length) throw new Error('후보를 한 개 이상 순위에 넣어 주세요.');
        const seen = {};
        choice.forEach(o => {
          if (!Number.isInteger(o) || o < 0 || o >= v.options.length || seen[o]) throw new Error('순위 값이 올바르지 않습니다.');
          seen[o] = 1;
        });
        if (v.fullRank && choice.length !== v.options.length) throw new Error('모든 후보의 순위를 정해 주세요.');
      }
      const sh = sheet_('ballots'), n = sh.getLastRow();
      const row = [v.id, voter, name, JSON.stringify(choice), new Date()];
      let r = null;
      if (n >= 2) {
        const keys = sh.getRange(2, 1, n - 1, 2).getValues();
        for (let i = 0; i < keys.length; i++) if (keys[i][0] === v.id && keys[i][1] === voter) { r = i + 2; break; }
      }
      if (r) sh.getRange(r, 1, 1, 5).setValues([row]); else sh.appendRow(row);
      CacheService.getScriptCache().remove('t:' + v.id);
      return true;
    });
  },

  /** 집계: 실시간 공개(live)이거나 마감됐거나 관리자이면 결과, 아니면 참여 인원만 */
  apiTally(id, key) {
    const v = loadVote_(id);
    const admin = key && String(key) === adminKey_();
    const t = cachedTally_(v);
    if (admin || v.show === 'live' || (v.show === 'closed' && !isOpen_(v))) return Object.assign({ open: isOpen_(v) }, t);
    return { hidden: true, total: t.total, open: isOpen_(v), at: t.at };
  },

  apiAdminCheck(key) { checkAdmin_(key); return true; },

  apiAdminList(key) {
    checkAdmin_(key);
    const sh = sheet_('votes'), n = sh.getLastRow();
    if (n < 2) return [];
    const counts = {};
    const bn = sheet_('ballots').getLastRow();
    if (bn >= 2) sheet_('ballots').getRange(2, 1, bn - 1, 1).getValues().forEach(r => { counts[r[0]] = (counts[r[0]] || 0) + 1; });
    return sh.getRange(2, 2, n - 1, 1).getValues().map(r => JSON.parse(r[0]))
      .map(v => Object.assign(publicVote_(v), { created: v.created, count: counts[v.id] || 0 }))
      .reverse();
  },

  apiAdminCreate(key, d) {
    checkAdmin_(key);
    d = d || {};
    const type = d.type === 'rank' ? 'rank' : 'yesno';
    const title = str_(d.title, 120);
    if (!title) throw new Error('투표 제목을 입력해 주세요.');
    let options = [];
    if (type === 'rank') {
      options = (Array.isArray(d.options) ? d.options : []).map(o => str_(o, 80)).filter(Boolean);
      if (options.length < 2) throw new Error('후보를 두 개 이상 입력해 주세요.');
      if (options.length > MAX_OPTIONS) throw new Error('후보는 ' + MAX_OPTIONS + '개까지입니다.');
      if (new Set(options).size !== options.length) throw new Error('같은 이름의 후보가 있습니다.');
    }
    const deadline = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(d.deadline || '') ? d.deadline : '';
    const v = {
      id: Utilities.getUuid().replace(/-/g, '').slice(0, 12),
      title, desc: str_(d.desc, 2000), type, options,
      rule: ['simple', 'majority', 'twothirds'].indexOf(d.rule) >= 0 ? d.rule : 'simple',
      fullRank: !!d.fullRank, deadline,
      show: ['live', 'closed', 'admin'].indexOf(d.show) >= 0 ? d.show : 'live',
      needName: !!d.needName, anon: d.anon !== false,
      status: 'open', created: Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm")
    };
    return withLock_(() => { saveVote_(v); return publicVote_(v); });
  },

  /** status: open | closed */
  apiAdminSet(key, id, patch) {
    checkAdmin_(key);
    return withLock_(() => {
      const v = loadVote_(id);
      if (patch && (patch.status === 'open' || patch.status === 'closed')) v.status = patch.status;
      if (patch && patch.status === 'open' && v.deadline && !isOpen_(v)) v.deadline = '';
      if (patch && ['live', 'closed', 'admin'].indexOf(patch.show) >= 0) v.show = patch.show;
      saveVote_(v);
      return publicVote_(v);
    });
  },

  apiAdminDelete(key, id) {
    checkAdmin_(key);
    return withLock_(() => {
      const v = loadVote_(id);
      sheet_('votes').deleteRow(findVoteRow_(v.id));
      const sh = sheet_('ballots'), n = sh.getLastRow();
      if (n >= 2) {
        const ids = sh.getRange(2, 1, n - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === v.id) sh.deleteRow(i + 2);
      }
      CacheService.getScriptCache().remove('t:' + v.id);
      return true;
    });
  },

  /** 기명 투표(anon=false)일 때만 관리자에게 개별 투표 내역 제공 */
  apiAdminBallots(key, id) {
    checkAdmin_(key);
    const v = loadVote_(id);
    const bs = ballots_(v.id);
    if (v.anon) return { anon: true, names: bs.map(b => b.name).filter(Boolean) };
    return { anon: false, list: bs.map(b => ({ name: b.name, choice: b.choice, updated: Utilities.formatDate(new Date(b.updated), TZ, 'MM-dd HH:mm') })) };
  }
};
