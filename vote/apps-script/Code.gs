/**
 * 투표 앱 백엔드 (Google Apps Script 웹 앱)
 * - 찬반 투표(yesno), 순위 투표(rank), 실시간 집계
 * - 일정조사 앱과 같은 구조: 중앙 서버(국제협력처) + 부서 신청·승인 + 부서별 주최자
 *   · 간편형 부서: 이 중앙 서버에서 부서 전용 시트로 운영 (주소에 ?d=부서코드)
 *   · 설치형 부서: 부서 계정에 이 파일을 그대로 설치 → 웹 앱 URL을 중앙 관리자가 등록
 * - 프런트엔드(vote/index.html)가 POST {fn, args, d} 로 호출 → {ok} 또는 {err}
 *
 * 설치
 *  1) script.google.com → 새 프로젝트 → 이 파일 내용을 Code.gs 에 붙여 넣기
 *  2) setup 함수 실행(권한 승인) → 실행 로그에 관리자 주소가 표시됨
 *  3) 배포 → 새 배포 → 웹 앱 / 실행 계정: 나 / 액세스: 모든 사용자 → 배포
 */

const APP_URL = 'https://jungillee-maker.github.io/meeting-poll/vote/';
const APP_NAME = '투표 앱';
const HOME_NAME = 'KAIST 국제협력처'; // 이 서버를 운영하는 부서 이름(설치형 부서는 자기 부서명으로 바꿔도 됨)
const TZ = 'Asia/Seoul';
const MAX_OPTIONS = 30;
const CACHE_SEC = 3; // 집계 캐시(초)

/* ── 요청 문맥 ── */
let D = '';        // 현재 부서 코드('' = 이 서버의 본 부서)
let BOOK = null;   // 현재 부서 데이터 시트
function P_() { return PropertiesService.getScriptProperties(); }
const str_ = (v, n) => String(v == null ? '' : v).trim().slice(0, n);
const now_ = f => Utilities.formatDate(new Date(), TZ, f || "yyyy-MM-dd'T'HH:mm");
const newKey_ = () => Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);

/* ── 저장소 ── */
function adminKey_() {
  let k = P_().getProperty('ADMIN_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); P_().setProperty('ADMIN_KEY', k); }
  return k;
}
function ensure_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); }
  return sh;
}
function dataSheets_(ss) {
  ensure_(ss, 'votes', ['id', 'json', 'created', 'status']);
  ensure_(ss, 'ballots', ['voteId', 'voter', 'name', 'json', 'updated']);
}
/** 중앙 시트: 본 부서 투표 + 부서 목록 + 주최자 */
function central_() {
  if (central_.c) return central_.c;
  const id = P_().getProperty('SHEET_ID');
  let ss;
  if (id) ss = SpreadsheetApp.openById(id);
  else {
    ss = SpreadsheetApp.create(APP_NAME + ' 데이터');
    const first = ss.getSheets()[0]; first.setName('votes'); first.appendRow(['id', 'json', 'created', 'status']);
    P_().setProperty('SHEET_ID', ss.getId());
  }
  dataSheets_(ss);
  ensure_(ss, 'depts', ['code', 'json']);
  ensure_(ss, 'members', ['dept', 'id', 'key', 'json']);
  return (central_.c = ss);
}
function book_() {
  if (BOOK) return BOOK;
  if (!D) return (BOOK = central_());
  const d = deptGet_(D);
  if (!d || d.status !== 'active') throw new Error('사용할 수 없는 부서 주소입니다. 관리자에게 문의해 주세요.');
  if (d.mode !== 'hosted') throw new Error('이 부서는 별도 서버를 씁니다. 주소를 다시 확인해 주세요.');
  return (BOOK = SpreadsheetApp.openById(d.sheetId));
}
function sheet_(name) { return book_().getSheetByName(name); }

/** 편집기에서 한 번 실행: 데이터 시트를 만들고 관리자 주소를 로그에 표시 */
function setup() {
  const ss = central_();
  Logger.log('데이터 시트: ' + ss.getUrl());
  Logger.log('관리자 키: ' + adminKey_());
  Logger.log('관리자 주소(이 서버가 중앙 서버일 때): ' + APP_URL + '?admin=' + adminKey_());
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
    D = str_(req.d, 20).toLowerCase().replace(/[^a-z0-9]/g, ''); BOOK = null;
    out = { ok: fn.apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { err: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ── 공통 ── */
function withLock_(f) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(10000)) throw new Error('요청이 몰려 있습니다. 잠시 후 다시 시도해 주세요.');
  try { return f(); } finally { l.releaseLock(); }
}
function rows_(sh) { const n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, sh.getLastColumn()).getValues(); }
function findRow_(sh, test) { const r = rows_(sh); for (let i = 0; i < r.length; i++) if (test(r[i])) return i + 2; return null; }
function link_(code, q) { return APP_URL + '?' + (code ? 'd=' + code + '&' : '') + q; }
function mail_(to, subject, html) {
  MailApp.sendEmail({ to, subject, htmlBody: html, name: APP_NAME });
}

/* ── 부서 목록(중앙 시트) ── */
function deptGet_(code) {
  const sh = central_().getSheetByName('depts');
  const r = findRow_(sh, x => x[0] === code);
  return r ? JSON.parse(sh.getRange(r, 2).getValue()) : null;
}
function deptPut_(d) {
  const sh = central_().getSheetByName('depts');
  const r = findRow_(sh, x => x[0] === d.code);
  if (r) sh.getRange(r, 1, 1, 2).setValues([[d.code, JSON.stringify(d)]]); else sh.appendRow([d.code, JSON.stringify(d)]);
}
function deptName_() { if (!D) return HOME_NAME; const d = deptGet_(D); return d ? d.name : ''; }

/* ── 권한: 부서 관리자(owner) / 주최자(member) ── */
function auth_(key) {
  key = String(key || '');
  if (key.length >= 20) {
    if (!D && key === adminKey_()) return { role: 'owner', id: 'owner', name: '관리자', super: true };
    if (D) { const d = deptGet_(D); if (d && d.status === 'active' && key === d.ownerKey) return { role: 'owner', id: 'owner', name: d.applicant || '부서 관리자' }; }
    const sh = central_().getSheetByName('members');
    const r = findRow_(sh, x => x[0] === D && x[2] === key);
    if (r) { const v = sh.getRange(r, 1, 1, 4).getValues()[0]; const j = JSON.parse(v[3]); return { role: 'member', id: v[1], name: j.name, email: j.email }; }
  }
  throw new Error('관리자 주소가 올바르지 않습니다. 받으신 주소를 다시 확인해 주세요.');
}
function needOwner_(me) { if (me.role !== 'owner') throw new Error('부서 관리자만 할 수 있습니다.'); }
function needSuper_(key) { if (D || String(key) !== adminKey_()) throw new Error('중앙 관리자만 할 수 있습니다.'); }
function canEdit_(me, v) { if (me.role !== 'owner' && v.by !== me.id) throw new Error('본인이 만든 투표만 관리할 수 있습니다.'); }

/* ── 투표 저장 ── */
function findVoteRow_(id) { return findRow_(sheet_('votes'), x => x[0] === id); }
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
  CacheService.getScriptCache().remove('t:' + D + ':' + v.id);
}
function isOpen_(v) {
  if (v.status !== 'open') return false;
  if (v.deadline && Date.now() > new Date(v.deadline + ':00+09:00').getTime()) return false;
  return true;
}
function publicVote_(v) {
  return { id: v.id, title: v.title, desc: v.desc, type: v.type, options: v.options, rule: v.rule, fullRank: !!v.fullRank,
    deadline: v.deadline, show: v.show, needName: v.needName, anon: v.anon, open: isOpen_(v), status: v.status, org: deptName_() };
}
function ballots_(id) {
  return rows_(sheet_('ballots')).filter(r => r[0] === id)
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
    else pass = c.yes > c.no;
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
  const cache = CacheService.getScriptCache(), k = 't:' + D + ':' + v.id;
  const hit = cache.get(k);
  if (hit) return JSON.parse(hit);
  const t = tally_(v, ballots_(v.id));
  t.at = now_('HH:mm:ss');
  cache.put(k, JSON.stringify(t), CACHE_SEC);
  return t;
}

/* ── API ── */
const API = {
  /* 투표자 */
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
      const sh = sheet_('ballots');
      const row = [v.id, voter, name, JSON.stringify(choice), new Date()];
      const r = findRow_(sh, x => x[0] === v.id && x[1] === voter);
      if (r) sh.getRange(r, 1, 1, 5).setValues([row]); else sh.appendRow(row);
      CacheService.getScriptCache().remove('t:' + D + ':' + v.id);
      return true;
    });
  },

  /** 실시간 공개(live)이거나 마감됐거나 관리 권한이 있으면 결과, 아니면 참여 인원만 */
  apiTally(id, key) {
    const v = loadVote_(id);
    let admin = false;
    if (key) { try { const me = auth_(key); admin = me.role === 'owner' || v.by === me.id; } catch (e) {} }
    const t = cachedTally_(v);
    if (admin || v.show === 'live' || (v.show === 'closed' && !isOpen_(v))) return Object.assign({ open: isOpen_(v) }, t);
    return { hidden: true, total: t.total, open: isOpen_(v), at: t.at };
  },

  /* 관리자·주최자 */
  apiAdminMe(key) {
    const me = auth_(key);
    return { role: me.role, name: me.name, super: !!me.super, org: deptName_() };
  },

  apiAdminList(key) {
    const me = auth_(key);
    const counts = {};
    rows_(sheet_('ballots')).forEach(r => { counts[r[0]] = (counts[r[0]] || 0) + 1; });
    return rows_(sheet_('votes')).map(r => JSON.parse(r[1]))
      .filter(v => me.role === 'owner' || v.by === me.id)
      .map(v => Object.assign(publicVote_(v), { created: v.created, count: counts[v.id] || 0, byName: v.byName || '', mine: v.by === me.id }))
      .reverse();
  },

  apiAdminCreate(key, d) {
    const me = auth_(key);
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
      by: me.id, byName: me.name,
      status: 'open', created: now_()
    };
    return withLock_(() => { saveVote_(v); return publicVote_(v); });
  },

  apiAdminSet(key, id, patch) {
    const me = auth_(key);
    return withLock_(() => {
      const v = loadVote_(id); canEdit_(me, v);
      if (patch && (patch.status === 'open' || patch.status === 'closed')) v.status = patch.status;
      if (patch && patch.status === 'open' && v.deadline && !isOpen_(v)) v.deadline = '';
      if (patch && ['live', 'closed', 'admin'].indexOf(patch.show) >= 0) v.show = patch.show;
      saveVote_(v);
      return publicVote_(v);
    });
  },

  apiAdminDelete(key, id) {
    const me = auth_(key);
    return withLock_(() => {
      const v = loadVote_(id); canEdit_(me, v);
      sheet_('votes').deleteRow(findVoteRow_(v.id));
      const sh = sheet_('ballots'), r = rows_(sh);
      for (let i = r.length - 1; i >= 0; i--) if (r[i][0] === v.id) sh.deleteRow(i + 2);
      CacheService.getScriptCache().remove('t:' + D + ':' + v.id);
      return true;
    });
  },

  /** 기명 투표(anon=false)일 때만 개별 투표 내역 제공 */
  apiAdminBallots(key, id) {
    const me = auth_(key);
    const v = loadVote_(id); canEdit_(me, v);
    const bs = ballots_(v.id);
    if (v.anon) return { anon: true, names: bs.map(b => b.name).filter(Boolean) };
    return { anon: false, list: bs.map(b => ({ name: b.name, choice: b.choice, updated: Utilities.formatDate(new Date(b.updated), TZ, 'MM-dd HH:mm') })) };
  },

  /* 부서 내 주최자(다른 직원) 관리 — 부서 관리자만 */
  apiOrgList(key) {
    needOwner_(auth_(key));
    return rows_(central_().getSheetByName('members')).filter(r => r[0] === D)
      .map(r => Object.assign({ id: r[1] }, JSON.parse(r[3])));
  },
  apiOrgAdd(key, name, email, send) {
    needOwner_(auth_(key));
    name = str_(name, 40); email = str_(email, 120).toLowerCase();
    if (!name) throw new Error('이름을 입력해 주세요.');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('메일 주소가 올바르지 않습니다.');
    return withLock_(() => {
      const sh = central_().getSheetByName('members');
      if (rows_(sh).some(r => r[0] === D && JSON.parse(r[3]).email === email)) throw new Error('이미 등록된 메일입니다.');
      const id = 'm' + Utilities.getUuid().replace(/-/g, '').slice(0, 8), k = newKey_();
      sh.appendRow([D, id, k, JSON.stringify({ name, email, added: now_() })]);
      const url = link_(D, 'admin=' + k);
      if (send) mailMember_(name, email, url);
      return { id, url, sent: !!send };
    });
  },
  apiOrgMail(key, id) {
    needOwner_(auth_(key));
    const sh = central_().getSheetByName('members'), r = findRow_(sh, x => x[0] === D && x[1] === id);
    if (!r) throw new Error('주최자를 찾을 수 없습니다.');
    const v = sh.getRange(r, 1, 1, 4).getValues()[0], j = JSON.parse(v[3]);
    mailMember_(j.name, j.email, link_(D, 'admin=' + v[2]));
    return true;
  },
  apiOrgLink(key, id) {
    needOwner_(auth_(key));
    const sh = central_().getSheetByName('members'), r = findRow_(sh, x => x[0] === D && x[1] === id);
    if (!r) throw new Error('주최자를 찾을 수 없습니다.');
    return link_(D, 'admin=' + sh.getRange(r, 3).getValue());
  },
  apiOrgReset(key, id) {
    needOwner_(auth_(key));
    return withLock_(() => {
      const sh = central_().getSheetByName('members'), r = findRow_(sh, x => x[0] === D && x[1] === id);
      if (!r) throw new Error('주최자를 찾을 수 없습니다.');
      const k = newKey_(); sh.getRange(r, 3).setValue(k);
      return link_(D, 'admin=' + k);
    });
  },
  apiOrgRemove(key, id) {
    needOwner_(auth_(key));
    return withLock_(() => {
      const sh = central_().getSheetByName('members'), r = findRow_(sh, x => x[0] === D && x[1] === id);
      if (r) sh.deleteRow(r);
      return true;
    });
  },

  /* 부서 신청·조회 (공개) */
  apiDeptResolve(code) {
    const d = deptGet_(str_(code, 20).toLowerCase());
    if (!d || d.status !== 'active') throw new Error('사용할 수 없는 부서 주소입니다. 관리자에게 문의해 주세요.');
    return { name: d.name, url: d.mode === 'install' ? d.url : '' };
  },
  apiDeptApply(f) {
    if (D) throw new Error('잘못된 요청입니다.');
    f = f || {};
    const d = {
      code: '', name: str_(f.name, 60), applicant: str_(f.applicant, 60), email: str_(f.email, 120).toLowerCase(),
      tel: str_(f.tel, 30), mode: f.mode === 'install' ? 'install' : 'hosted', account: str_(f.account, 120).toLowerCase(),
      purpose: str_(f.purpose, 500), status: 'pending', appliedAt: now_()
    };
    if (!d.name || !d.applicant) throw new Error('부서명과 신청자를 입력해 주세요.');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.email)) throw new Error('신청자 메일 주소가 올바르지 않습니다.');
    if (d.mode === 'install' && !/^[^\s@]+@kaist\.edu$/.test(d.account)) throw new Error('설치형은 부서 구글 공용계정(@kaist.edu)이 필요합니다.');
    return withLock_(() => {
      const used = {}; rows_(central_().getSheetByName('depts')).forEach(r => { used[r[0]] = 1; });
      do { d.code = 'v' + Utilities.getUuid().replace(/[^a-z0-9]/g, '').slice(0, 5); } while (used[d.code]);
      deptPut_(d);
      try { mail_(Session.getEffectiveUser().getEmail(), '[' + APP_NAME + '] 부서 사용 신청: ' + d.name,
        `<p>${esc_(d.name)} · ${esc_(d.applicant)} (${esc_(d.email)})이 ${d.mode === 'hosted' ? '간편형' : '설치형'} 사용을 신청했습니다.</p><p><a href="${APP_URL}">관리자 화면에서 승인</a></p>`); } catch (e) {}
      return true;
    });
  },

  /* 부서 관리 (중앙 관리자) */
  apiDeptList(key) {
    needSuper_(key);
    return rows_(central_().getSheetByName('depts')).map(r => {
      const d = JSON.parse(r[1]);
      const out = { code: d.code, name: d.name, applicant: d.applicant, email: d.email, tel: d.tel, mode: d.mode, account: d.account,
        purpose: d.purpose, status: d.status, appliedAt: d.appliedAt, approvedAt: d.approvedAt || '', url: d.url || '' };
      if (d.mode === 'hosted' && d.sheetId) {
        try {
          const ss = SpreadsheetApp.openById(d.sheetId), vs = rows_(ss.getSheetByName('votes'));
          out.stats = { votes: vs.length, ballots: Math.max(0, ss.getSheetByName('ballots').getLastRow() - 1), last: vs.length ? vs[vs.length - 1][2] : '' };
        } catch (e) {}
      }
      out.members = rows_(central_().getSheetByName('members')).filter(m => m[0] === d.code).length;
      return out;
    }).reverse();
  },

  /** act: approve | reject | stop | resume | delete | link | mail */
  apiDeptAct(key, code, act) {
    needSuper_(key);
    return withLock_(() => {
      const d = deptGet_(code);
      if (!d) throw new Error('부서를 찾을 수 없습니다.');
      let res = { status: d.status };
      if (act === 'approve') {
        if (d.mode === 'hosted') {
          if (!d.sheetId) {
            const ss = SpreadsheetApp.create(APP_NAME + ' 데이터 - ' + d.name);
            const first = ss.getSheets()[0]; first.setName('votes'); first.appendRow(['id', 'json', 'created', 'status']);
            dataSheets_(ss);
            if (d.account) { try { ss.addEditor(d.account); } catch (e) {} }
            d.sheetId = ss.getId();
          }
          if (!d.ownerKey) d.ownerKey = newKey_();
          d.status = 'active';
          d.approvedAt = now_();
          deptPut_(d);
          res = { status: d.status, url: link_(d.code, 'admin=' + d.ownerKey) };
          try { mailOwner_(d); res.sent = true; } catch (e) { res.sent = false; }
        } else {
          d.status = 'approved'; d.approvedAt = now_(); deptPut_(d);
          try { mailInstall_(d); res.sent = true; } catch (e) { res.sent = false; }
          res.status = d.status;
        }
      } else if (act === 'reject') { d.status = 'rejected'; deptPut_(d); res.status = d.status; }
      else if (act === 'stop') { d.status = 'stopped'; deptPut_(d); res.status = d.status; }
      else if (act === 'resume') {
        if (d.mode === 'install' && !d.url) throw new Error('설치형은 웹 앱 주소를 먼저 등록해 주세요.');
        d.status = 'active'; deptPut_(d); res.status = d.status;
      }
      else if (act === 'link') { if (d.mode !== 'hosted' || !d.ownerKey) throw new Error('간편형 승인 후에만 관리자 주소가 있습니다.'); res.url = link_(d.code, 'admin=' + d.ownerKey); }
      else if (act === 'mail') { if (d.mode === 'hosted') mailOwner_(d); else mailInstall_(d); res.sent = true; }
      else if (act === 'delete') {
        const sh = central_().getSheetByName('depts'); sh.deleteRow(findRow_(sh, x => x[0] === d.code));
        const ms = central_().getSheetByName('members'), mr = rows_(ms);
        for (let i = mr.length - 1; i >= 0; i--) if (mr[i][0] === d.code) ms.deleteRow(i + 2);
        res = { deleted: true };
      } else throw new Error('알 수 없는 작업입니다.');
      return res;
    });
  },

  /** 설치형 부서의 웹 앱 주소 등록 → 사용 중으로 전환 */
  apiDeptSetUrl(key, code, url) {
    needSuper_(key);
    url = str_(url, 300);
    if (!/^https:\/\/script\.google\.com\/(a\/[^/]+\/)?macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(url)) throw new Error('웹 앱 주소(…/exec)가 올바르지 않습니다.');
    return withLock_(() => {
      const d = deptGet_(code);
      if (!d || d.mode !== 'install') throw new Error('설치형 부서가 아닙니다.');
      d.url = url; d.status = 'active'; deptPut_(d);
      return { status: d.status };
    });
  }
};

/* ── 메일 ── */
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function btn_(url, t) { return `<p><a href="${url}" style="display:inline-block;background:#004191;color:#fff;padding:10px 18px;border-radius:8px;text-decoration:none;font-weight:600">${t}</a></p>`; }
function mailMember_(name, email, url) {
  mail_(email, `[${APP_NAME}] ${deptName_()} 투표 주최자 주소`,
    `<p>${esc_(name)}님, ${esc_(deptName_())} ${APP_NAME}의 주최자로 등록되었습니다. 아래 주소에서 찬반·순위 투표를 만들고 실시간 집계를 볼 수 있습니다.</p>${btn_(url, '내 투표 관리 열기')}<p style="color:#5b6782;font-size:13px">이 주소는 비밀번호와 같습니다. 다른 사람과 나누지 마세요.</p>`);
}
function mailOwner_(d) {
  const url = link_(d.code, 'admin=' + d.ownerKey);
  mail_(d.email, `[${APP_NAME}] ${d.name} 사용 승인 · 관리자 주소`,
    `<p>${esc_(d.applicant)}님, ${esc_(d.name)} 전용 ${APP_NAME} 사용이 승인되었습니다. 설치 없이 바로 쓸 수 있습니다.</p>${btn_(url, '부서 관리자 화면 열기')}
    <ul><li>관리자 화면에서 투표를 만들고, 부서 직원을 주최자로 추가할 수 있습니다(각자 자기 주소로 접속).</li><li>투표 자료는 부서 전용 시트에 따로 저장됩니다.</li></ul>
    <p style="color:#5b6782;font-size:13px">이 주소는 비밀번호와 같습니다. 다른 사람과 나누지 마세요.</p>`);
}
function mailInstall_(d) {
  const code = APP_URL + 'apps-script/Code.gs';
  mail_(d.email, `[${APP_NAME}] ${d.name} 설치형 사용 승인 · 설치 안내`,
    `<p>${esc_(d.applicant)}님, ${esc_(d.name)} 설치형 ${APP_NAME} 사용이 승인되었습니다. 부서 공용계정(${esc_(d.account)})으로 아래 순서대로 설치해 주세요(약 10분).</p>
    <ol><li><a href="${code}">설치 코드</a>를 열어 전체 복사</li><li>부서 공용계정으로 script.google.com → 새 프로젝트 → 붙여 넣기 → 저장</li>
    <li>위쪽에서 setup 함수 실행 → 권한 허용 → 실행 로그의 <b>관리자 키</b> 보관</li>
    <li>배포 → 새 배포 → 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → 배포</li><li>나온 웹 앱 주소(…/exec)를 이 메일에 회신</li></ol>
    <p>등록이 끝나면 부서 관리자 주소는 <b>${esc_(APP_URL)}?d=${esc_(d.code)}&amp;admin=관리자키</b> 입니다.</p>`);
}
