// 투표 항목 데이터 + 저장소(API) 연결
(function () {
  const DATES = [
    { id: '2027-01-06', label: '1월 6일', day: '수요일' },
    { id: '2027-01-13', label: '1월 13일', day: '수요일' },
  ];

  // 장소 상세 정보는 assets/venues.jpg 이미지로 보여주고, 투표는 이름으로만 받습니다.
  const VENUES = [
    { id: 'greenharmony', name: '그린하모니' },
    { id: 'artpie', name: '아트파이 라이브하우스' },
    { id: 'azit', name: '스튜디오 아지트' },
  ];

  const API_URL = (window.VOTE_API_URL || '').trim();
  // 주소 끝에 ?demo 를 붙이면 실제 서버 대신 미리보기 모드로 열립니다 (테스트용).
  const DEMO = !API_URL || /[?&]demo\b/.test(location.search);
  const DEMO_KEY = 'bandvote-demo-v1';
  const DEMO_ADMIN_PASSWORD = 'preview';

  const normName = (s) => String(s || '').replace(/\s+/g, '').toLowerCase();
  // 날짜는 중복 선택 가능: 기록마다 dates 배열 (예전 단일 date 기록도 읽을 수 있게)
  const datesOf = (r) => (Array.isArray(r.dates) ? r.dates : r.date ? [r.date] : []);

  function summarize(records) {
    const dates = {}, venues = {};
    DATES.forEach((d) => (dates[d.id] = 0));
    VENUES.forEach((v) => (venues[v.id] = 0));
    records.forEach((r) => {
      datesOf(r).forEach((d) => { if (d in dates) dates[d]++; });
      if (r.venue in venues) venues[r.venue]++;
    });
    return { ok: true, total: records.length, dates, venues };
  }

  // ---- 미리보기 모드: 이 브라우저(localStorage)에만 저장 ----
  const demoLoad = () => { try { return JSON.parse(localStorage.getItem(DEMO_KEY)) || []; } catch { return []; } };
  const demoSave = (rs) => localStorage.setItem(DEMO_KEY, JSON.stringify(rs));
  const wait = (ms) => new Promise((r) => setTimeout(r, ms));

  async function demoCall(payload) {
    await wait(350);
    const rs = demoLoad();
    if (payload.action === 'vote') {
      const err = validate(payload);
      if (err) return { ok: false, error: err };
      const now = new Date().toISOString();
      const i = rs.findIndex((r) => normName(r.name) === normName(payload.name));
      let updated = false;
      if (i >= 0) {
        rs[i] = { ...rs[i], name: payload.name.trim(), dates: payload.dates, venue: payload.venue, comment: payload.comment || '', updatedAt: now, edits: (rs[i].edits || 0) + 1 };
        updated = true;
      } else {
        rs.push({ name: payload.name.trim(), dates: payload.dates, venue: payload.venue, comment: payload.comment || '', createdAt: now, updatedAt: now, edits: 0 });
      }
      demoSave(rs);
      return { ok: true, updated, summary: summarize(rs) };
    }
    if (payload.action === 'delete') {
      if (payload.password !== DEMO_ADMIN_PASSWORD) return { ok: false, error: 'unauthorized' };
      const j = rs.findIndex((r) => normName(r.name) === normName(payload.name));
      if (j < 0) return { ok: false, error: '해당 이름의 투표를 찾지 못했습니다.' };
      rs.splice(j, 1);
      demoSave(rs);
      return { ok: true, deleted: true, records: rs };
    }
    if (payload.action === 'admin') {
      if (payload.password !== DEMO_ADMIN_PASSWORD) return { ok: false, error: 'unauthorized' };
      return { ok: true, records: rs };
    }
    if (payload.action === 'summary') return summarize(rs);
    return { ok: false, error: 'unknown action' };
  }

  function validate(p) {
    if (!p.name || !String(p.name).trim()) return '이름을 입력해 주세요.';
    if (String(p.name).trim().length > 30) return '이름은 30자 이내로 입력해 주세요.';
    const ds = Array.isArray(p.dates) ? p.dates : [];
    if (!ds.length) return '가능한 날짜를 하나 이상 골라 주세요.';
    if (!ds.every((id) => DATES.some((d) => d.id === id))) return '날짜를 다시 골라 주세요.';
    if (!VENUES.some((v) => v.id === p.venue)) return '장소를 골라 주세요.';
    if (p.comment && String(p.comment).length > 1000) return '의견은 1000자 이내로 입력해 주세요.';
    return '';
  }

  // ---- 실제 모드: 구글 Apps Script 웹 앱 ----
  // text/plain 으로 보내야 브라우저가 CORS 사전 요청(preflight)을 보내지 않습니다.
  async function remoteCall(payload) {
    const res = await fetch(API_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload),
    });
    if (!res.ok) throw new Error('서버 응답 오류 (' + res.status + ')');
    return res.json();
  }

  const call = (payload) => (DEMO ? demoCall(payload) : remoteCall(payload));

  window.BandVote = {
    DATES, VENUES, DEMO, DEMO_ADMIN_PASSWORD, validate, datesOf,
    getSummary: () => call({ action: 'summary' }),
    // date(첫 날짜)도 함께 보내 예전 버전 Apps Script 와도 호환되게 함
    submitVote: (v) => call({ action: 'vote', ...v, date: (v.dates || [])[0] || '' }),
    getAdmin: (password) => call({ action: 'admin', password }),
    deleteVote: (password, name) => call({ action: 'delete', password, name }),
    resetDemo: () => localStorage.removeItem(DEMO_KEY),
  };
})();
