/* Optional Firestore sync (Spark plan): Google sign-in, last-write-wins by updatedAt.
   Layout: users/{uid}/carmile_periods/{id} (+trips inline) · imgs/{tripId} (map screenshot) · exports/{id} (metadata) · meta/settings */
window.Sync = (function () {
  const V = '10.12.0';
  const saved = (() => { try { return JSON.parse(localStorage.getItem('cm_fbcfg') || '{}'); } catch (e) { return {}; } })();
  const fileCfg = window.FIREBASE_CONFIG || {};
  const cfg = fileCfg.apiKey ? fileCfg : saved;                                  // config ในไฟล์ firebase-config.js ก่อน ไม่งั้นใช้ที่กรอกในหน้าตั้งค่า (เก็บในเบราว์เซอร์นี้)
  const enabled = !!(cfg.apiKey && cfg.projectId);
  let auth, fs, user, unsub = [], timer, busy = false;
  const st = { pct: null, state: enabled ? 'off' : 'disabled', msg: enabled ? 'ยังไม่ได้ล็อกอิน' : 'ยังไม่ได้ตั้งค่า Firebase', last: null, email: '' };
  const listeners = [];
  const emit = () => listeners.forEach(f => f(st));
  const LS = k => { try { return JSON.parse(localStorage.getItem(k) || '{}'); } catch (e) { return {}; } };
  const SV = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
  let onRemote = () => {};

  const loadScript = src => new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => rej(new Error('โหลด ' + src + ' ไม่ได้')); document.head.appendChild(s); });
  const withTimeout = (p, ms = 60000) => Promise.race([p, new Promise((_, r) => setTimeout(() => r({ code: 'timeout', message: 'หมดเวลา' }), ms))]);
  const clean = o => JSON.parse(JSON.stringify(o));
  const errText = e => {
    const c = e && e.code || '';
    const hint = c.includes('permission') ? 'Rules ไม่อนุญาต/อีเมลไม่ตรง หรือยังไม่ Publish' : c.includes('unauthorized-domain') ? 'เพิ่มโดเมนใน Authorized domains' : c === 'timeout' ? 'เน็ตช้า ลองใหม่' : c.includes('unavailable') ? 'ติดต่อ Firestore ไม่ได้' : 'ซิงก์ไม่สำเร็จ';
    return `${hint} [${c}] ${e && e.message || ''}`;
  };
  const PFX = 'carmile_';                                                          // ชื่อ collection ขึ้นต้นด้วย carmile_ — ไม่ชนกับแอปอื่นที่ใช้โปรเจกต์ Firebase เดียวกัน (เช่น Check-in: days/photos)
  const col = n => fs.collection('users').doc(user.uid).collection(PFX + n);

  async function init(cb) {
    onRemote = cb || onRemote;
    if (!enabled) return emit();
    try {
      await loadScript(`https://www.gstatic.com/firebasejs/${V}/firebase-app-compat.js`);
      await loadScript(`https://www.gstatic.com/firebasejs/${V}/firebase-auth-compat.js`);
      await loadScript(`https://www.gstatic.com/firebasejs/${V}/firebase-firestore-compat.js`);
      firebase.initializeApp(cfg); auth = firebase.auth(); fs = firebase.firestore();
      try { await auth.getRedirectResult(); } catch (e) { st.msg = errText(e); }
      auth.onAuthStateChanged(u => { user = u; st.email = u ? u.email : ''; if (u) { st.state = 'ok'; st.msg = 'ล็อกอินแล้ว'; emit(); startListen(); pushAll(); } else { stopListen(); st.state = 'off'; st.msg = 'ยังไม่ได้ล็อกอิน'; emit(); } });
    } catch (e) { st.state = 'sick'; st.msg = errText(e); emit(); }
    try { navigator.storage && navigator.storage.persist && navigator.storage.persist(); } catch (e) {}
  }
  async function signIn() {
    const p = new firebase.auth.GoogleAuthProvider();
    try { await auth.signInWithPopup(p); } catch (e) { if (e.code === 'auth/popup-blocked' || e.code === 'auth/operation-not-supported-in-this-environment') await auth.signInWithRedirect(p); else { st.state = 'sick'; st.msg = errText(e); emit(); } }
  }
  const signOut = () => auth && auth.signOut();
  async function signInEmail(email, pass, create) {                                // รหัสผ่านส่งให้ Firebase โดยตรง ไม่เก็บในแอป
    if (!auth) return; if (!email || !pass) { st.state = 'sick'; st.msg = 'กรอกอีเมลและรหัสผ่านก่อน'; return emit(); }
    try { st.state = 'busy'; st.msg = create ? 'กำลังสร้างบัญชี…' : 'กำลังล็อกอิน…'; emit(); await (create ? auth.createUserWithEmailAndPassword(email, pass) : auth.signInWithEmailAndPassword(email, pass)); }
    catch (e) { const c = e.code || ''; st.state = 'sick'; st.msg = (c.includes('operation-not-allowed') ? 'ยังไม่ได้เปิด Email/Password ใน Authentication → Sign-in method' : c.includes('invalid-credential') || c.includes('wrong-password') || c.includes('user-not-found') ? 'อีเมลหรือรหัสผ่านไม่ถูกต้อง (หรือยังไม่มีบัญชี — กด "สร้างบัญชี")' : c.includes('email-already') ? 'อีเมลนี้มีบัญชีแล้ว — กด "ล็อกอิน"' : c.includes('weak-password') ? 'รหัสผ่านสั้นเกินไป (อย่างน้อย 6 ตัว)' : errText(e)); emit(); }
  }
  function setConfig(c) { try { if (c) localStorage.setItem('cm_fbcfg', JSON.stringify(c)); else localStorage.removeItem('cm_fbcfg'); } catch (e) {} }

  function startListen() {
    stopListen();
    unsub.push(col('periods').onSnapshot(async snap => {
      let changed = false;
      for (const ch of snap.docChanges()) {
        const d = ch.doc.data(); const local = await DB.get('periods', d.id);
        if (local && (local.updatedAt || 0) >= (d.updatedAt || 0)) continue;
        if (d.deleted) { await removePeriodLocal(d.id); await DB.put('periods', { id: d.id, deleted: true, updatedAt: d.updatedAt }); changed = true; continue; }
        const old = (await DB.all('trips')).filter(t => t.periodId === d.id);
        for (const t of old) if (!d.trips.find(x => x.id === t.id)) { await DB.del('trips', t.id); await DB.del('imgs', t.id); }
        for (const t of d.trips) {
          await DB.put('trips', t);
          if (t.imgSig) { const li = await DB.get('imgs', t.id); if (!li || li.sig !== t.imgSig) fetchImg(t.id); }
        }
        const { trips, ...p } = d; await DB.put('periods', p); changed = true;
      }
      if (changed) { st.last = Date.now(); emit(); onRemote(); }
    }, e => { st.state = 'sick'; st.msg = errText(e); emit(); }));
    unsub.push(col('exports').onSnapshot(async snap => {
      let changed = false;
      for (const ch of snap.docChanges()) { const d = ch.doc.data(); const l = await DB.get('exports', d.id); if (!l) { if (!d.deleted) { await DB.put('exports', Object.assign(d, { remoteOnly: true })); changed = true; } } else if (d.deleted && !l.blob) { await DB.del('exports', d.id); changed = true; } }
      if (changed) onRemote();
    }));
    unsub.push(col('meta').doc('settings').onSnapshot(async s => {
      if (!s.exists) return; const d = s.data(); const l = await DB.get('meta', 'settings');
      if (!l || (l.updatedAt || 0) < (d.updatedAt || 0)) { await DB.put('meta', Object.assign(d, { key: 'settings' })); onRemote(); }
    }));
  }
  const stopListen = () => { unsub.forEach(f => f()); unsub = []; };
  async function removePeriodLocal(id) { for (const t of (await DB.all('trips')).filter(t => t.periodId === id)) { await DB.del('trips', t.id); await DB.del('imgs', t.id); } }
  async function fetchImg(id) {
    try { const s = await withTimeout(col('imgs').doc(id).get()); if (s.exists) { const d = s.data(); await DB.put('imgs', { id, data: d.data, w: d.w, h: d.h, sig: d.sig, bytes: d.data.length }); const m = LS('cm_imgsig'); m[id] = d.sig; SV('cm_imgsig', m); onRemote(); } } catch (e) {}
  }

  // ตัวเลือก "Sync เฉพาะเดือนปัจจุบัน" (เปิด/ปิดได้ ค่าเริ่มต้นปิด): ส่งเฉพาะเดือนนี้ + เดือนที่เคยสำรองไว้แล้ว
  const ym = d => (d || '').slice(0, 7), nowYM = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); };
  const monthOnly = () => localStorage.getItem('cm_synconly') === '1';
  const setMonthOnly = v => { try { localStorage.setItem('cm_synconly', v ? '1' : '0'); } catch (e) {} };
  async function backedMonths() { const pm = LS('cm_pushed'), set = new Set([nowYM()]); for (const p of await DB.all('periods')) if (pm[p.id] === p.updatedAt && !p.deleted) { set.add(ym(p.start)); set.add(ym(p.end)); } return [...set].sort(); }
  const inScope = (p, pm) => !monthOnly() || pm[p.id] !== undefined || ym(p.start) === nowYM() || ym(p.end) === nowYM() || p.deleted;
  function schedulePush() { if (!user) return; clearTimeout(timer); timer = setTimeout(() => pushAll(), 2000); }

  async function pushAll(force, only) {
    if (!user || busy) return; busy = true; st.state = 'busy'; st.msg = 'กำลังส่ง…'; emit();
    const fails = []; const pm = force ? {} : LS('cm_pushed'); const im = force ? {} : LS('cm_imgsig');
    try {
      const periods = (await DB.all('periods')).filter(p => only ? p.id === only : inScope(p, pm)); const trips = await DB.all('trips'); const imgs = {}; (await DB.all('imgs')).forEach(i => imgs[i.id] = i);
      // นับงานทั้งหมดก่อน เพื่อแสดงเปอร์เซ็นต์ความคืบหน้า
      let total = 0, done = 0;
      for (const p of periods) { if (pm[p.id] === p.updatedAt) continue; total++; if (!p.deleted) for (const t of trips.filter(t => t.periodId === p.id)) { const i = imgs[t.id]; if (i && im[t.id] !== i.sig) total++; } }
      if (!only) for (const x of await DB.all('exports')) if (!(x.remoteOnly || x.synced)) total++;
      if (!only) { const s0 = await DB.get('meta', 'settings'); if (s0 && s0.updatedAt && pm.settings !== s0.updatedAt) total++; }
      const step = () => { done++; st.pct = total ? Math.min(100, Math.round(done * 100 / total)) : 100; st.msg = `กำลังส่ง… ${st.pct}% (${done}/${total})`; emit(); };
      st.pct = total ? 0 : 100; st.msg = total ? `กำลังส่ง… 0% (0/${total})` : 'ไม่มีข้อมูลใหม่ที่ต้องส่ง'; emit();
      for (const p of periods) {
        try {
          if (pm[p.id] === p.updatedAt) continue;
          const mine = p.deleted ? [] : trips.filter(t => t.periodId === p.id);
          for (const t of mine) { const i = imgs[t.id]; if (i && im[t.id] !== i.sig) { await withTimeout(col('imgs').doc(t.id).set(clean({ data: i.data, w: i.w, h: i.h, sig: i.sig, updatedAt: Date.now() }))); im[t.id] = i.sig; step(); } }
          await withTimeout(col('periods').doc(p.id).set(clean(Object.assign({}, p, { trips: mine }))));
          pm[p.id] = p.updatedAt; step();
        } catch (e) { fails.push(`${p.start}: ${errText(e)}`); }
      }
      if (!only) for (const x of await DB.all('exports')) { if (x.remoteOnly || x.synced) continue; try { const { blob, ...meta } = x; await withTimeout(col('exports').doc(x.id).set(clean(meta))); x.synced = true; await DB.put('exports', x); step(); } catch (e) { fails.push(errText(e)); } }
      const s = only ? null : await DB.get('meta', 'settings'); if (s && s.updatedAt && pm.settings !== s.updatedAt) { try { const { key, ...d } = s; await withTimeout(col('meta').doc('settings').set(clean(d))); pm.settings = s.updatedAt; step(); } catch (e) { fails.push(errText(e)); } }
    } catch (e) { fails.push(errText(e)); }
    SV('cm_pushed', pm); SV('cm_imgsig', im); busy = false; st.pct = null;
    if (fails.length) { st.state = 'sick'; st.msg = fails.slice(0, 3).join(' | '); } else { st.state = 'ok'; st.msg = 'ซิงก์แล้ว'; st.last = Date.now(); }
    emit();
  }
  // รายการที่สำรองบน cloud เทียบกับเครื่องนี้ (อ่านเฉพาะเอกสารสัปดาห์ ไม่โหลดรูป — ประหยัดโควตา)
  async function cloudStatus() {
    if (!user) throw new Error('ยังไม่ได้ล็อกอิน');
    const snap = await withTimeout(col('periods').get()), cloud = {}; snap.forEach(d => { cloud[d.id] = d.data(); });
    const im = LS('cm_imgsig'), trips = await DB.all('trips'), rows = [];
    for (const p of (await DB.all('periods')).filter(p => !p.deleted).sort((a, b) => (a.start || '').localeCompare(b.start || ''))) {
      const mine = trips.filter(t => t.periodId === p.id), c = cloud[p.id], need = mine.filter(t => t.imgSig);
      const imgUp = need.filter(t => im[t.id] === t.imgSig).length;
      const status = !c || c.deleted ? 'missing' : (c.updatedAt || 0) < (p.updatedAt || 0) ? 'newer' : imgUp < need.length ? 'img' : 'ok';
      rows.push({ id: p.id, start: p.start, end: p.end, no: p.no, local: mine.length, cloud: c && !c.deleted ? (c.trips || []).length : 0, imgLocal: need.length, imgUp, status });
    }
    const m = nowYM(), days = arr => new Set(arr.filter(t => ym(t.date) === m).map(t => t.date)).size;
    const month = { ym: m, local: days(trips), cloud: days(Object.values(cloud).filter(c => !c.deleted).flatMap(c => c.trips || [])), ids: rows.filter(r => ym(r.start) === m || ym(r.end) === m).map(r => r.id) };
    return { rows, cloudOnly: Object.values(cloud).filter(c => !c.deleted && !rows.find(r => r.id === c.id)).length, last: st.last, month };
  }
  async function pushMissing(ids) {                                                // ส่งเฉพาะที่ขาด: ล้างบันทึก "ส่งแล้ว" ของสัปดาห์เหล่านั้นแล้วส่งใหม่
    const pm = LS('cm_pushed'), im = LS('cm_imgsig'), trips = await DB.all('trips');
    ids.forEach(id => { delete pm[id]; trips.filter(t => t.periodId === id).forEach(t => { delete im[t.id]; }); }); SV('cm_pushed', pm); SV('cm_imgsig', im);
    return pushAll();
  }
  async function latestPeriod() { return (await DB.all('periods')).filter(p => !p.deleted).sort((a, b) => (b.start || '').localeCompare(a.start || ''))[0] || null; }
  async function pushLatest() {                                                    // ส่งขึ้น cloud เฉพาะสัปดาห์/แผนที่ล่าสุด (ฟอร์ม + รูปแผนที่ของสัปดาห์นั้น) ไม่แตะอย่างอื่น
    const p = await latestPeriod(); if (!p || !user) return null;
    const pm = LS('cm_pushed'), im = LS('cm_imgsig'); delete pm[p.id]; (await DB.all('trips')).filter(t => t.periodId === p.id).forEach(t => { delete im[t.id]; }); SV('cm_pushed', pm); SV('cm_imgsig', im);
    await pushAll(false, p.id); return p;
  }
  async function pullImgs() {                                                      // ดึงรูปที่ยังไม่มี/ไม่ตรงจาก cloud อีกครั้ง
    if (!user) return 0; let n = 0; const imgs = {}; (await DB.all('imgs')).forEach(i => imgs[i.id] = i);
    for (const t of await DB.all('trips')) if (t.imgSig && (!imgs[t.id] || imgs[t.id].sig !== t.imgSig)) { await fetchImg(t.id); n++; }
    return n;
  }
  async function localDays() { return new Set((await DB.all('trips')).map(t => t.date)).size; }
  async function markExportDeleted(id) { if (!user) return; try { await col('exports').doc(id).set({ id, deleted: true, updatedAt: Date.now() }); } catch (e) {} }

  return { cloudStatus, pushMissing, pushLatest, pullImgs, localDays, monthOnly, setMonthOnly, backedMonths, enabled, fromFile: !!fileCfg.apiKey, setConfig, signInEmail, init, signIn, signOut, schedulePush, pushAll, markExportDeleted, status: st, onChange: f => listeners.push(f), isIn: () => !!user };
})();
