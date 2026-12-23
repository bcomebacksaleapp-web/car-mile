(function () {
  'use strict';
  const APP_V = 127;                                   // ต้องตรงกับเลขเวอร์ชันใน sw.js และ ?v= ใน index.html
  const LIMIT = 30 * 1024 * 1024;
  const MAX_DAY = 5;                                              // เที่ยวสูงสุดต่อวัน
  const $ = s => document.querySelector(s);
  const el = (t, a = {}, ...kids) => { const e = document.createElement(t); for (const k in a) { if (k === 'class') e.className = a[k]; else if (k.startsWith('on')) e.addEventListener(k.slice(2), a[k]); else if (k === 'html') e.innerHTML = a[k]; else e.setAttribute(k, a[k]); } kids.flat().forEach(c => c != null && c !== false && e.append(c.nodeType ? c : document.createTextNode(c))); return e; };
  // ไอคอน SVG ชุดเดียว (sprite ใน index.html) — เส้น 1.75px ขนาดสม่ำเสมอ
  const ic = (n, cls = '') => { const NS = 'http://www.w3.org/2000/svg', s = document.createElementNS(NS, 'svg'), u = document.createElementNS(NS, 'use'); s.setAttribute('class', 'ic ' + cls); s.setAttribute('aria-hidden', 'true'); u.setAttribute('href', '#i-' + n); s.append(u); return s; };
  const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  const pad = n => String(n).padStart(2, '0');
  const iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const addDays = (s, n) => { const [y, m, d] = s.split('-').map(Number); return iso(new Date(y, m - 1, d + n)); };
  const MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const fmtD = s => { const [y, m, d] = s.split('-').map(Number); return `${d} ${MON[m - 1]} ${y}`; };
  const fmtDT = t => new Date(t).toLocaleString('th-TH-u-ca-gregory', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit', hour12: false });
  const mb = n => (n / 1048576).toFixed(n > 1048576 * 10 ? 1 : 2) + ' MB';
  const num = v => Math.round((Number(v) || 0) * 10) / 10;
  // เตือนระยะทางรวมต่อชีท: น้อยกว่า kmMin (300) หรือเกิน kmMax (480) — ปรับได้ในตั้งค่า
  // ประเภทสถานที่: ติ๊ก 🏨 โรงแรม / 🏭 โรงงาน (เก็บใน settings.placeTypes) — ใช้กรองรายการและแสดงไอคอน
  const TYPES = { hotel: 'โรงแรม', factory: 'โรงงาน', home: 'บ้าน' };
  const placeType = n => (S.settings.placeTypes || {})[n] || '';
  const placeIconEl = n => { const t = placeType(n); return t ? ic(t === 'hotel' ? 'hotel' : t === 'home' ? 'home' : 'factory', 'sm') : null; };
  const withIcon = n => { const i = placeIconEl(n); return i ? [i, ' ' + n] : [n]; };
  // จังหวัด: แสดงเป็น "ชื่อ #จังหวัด" ต่อท้ายชื่อสถานที่ (เก็บใน settings.placeProvince) — ใส่ในไฟล์ Excel ได้ (ปิดได้ในตั้งค่า)
  const PROVINCES = ["กรุงเทพมหานคร", "กระบี่", "กาญจนบุรี", "กาฬสินธุ์", "กำแพงเพชร", "ขอนแก่น", "จันทบุรี", "ฉะเชิงเทรา", "ชลบุรี", "ชัยนาท", "ชัยภูมิ", "ชุมพร", "เชียงราย", "เชียงใหม่", "ตรัง", "ตราด", "ตาก", "นครนายก", "นครปฐม", "นครพนม", "นครราชสีมา", "นครศรีธรรมราช", "นครสวรรค์", "นนทบุรี", "นราธิวาส", "น่าน", "บึงกาฬ", "บุรีรัมย์", "ปทุมธานี", "ประจวบคีรีขันธ์", "ปราจีนบุรี", "ปัตตานี", "พระนครศรีอยุธยา", "พะเยา", "พังงา", "พัทลุง", "พิจิตร", "พิษณุโลก", "เพชรบุรี", "เพชรบูรณ์", "แพร่", "ภูเก็ต", "มหาสารคาม", "มุกดาหาร", "แม่ฮ่องสอน", "ยโสธร", "ยะลา", "ร้อยเอ็ด", "ระนอง", "ระยอง", "ราชบุรี", "ลพบุรี", "ลำปาง", "ลำพูน", "เลย", "ศรีสะเกษ", "สกลนคร", "สงขลา", "สตูล", "สมุทรปราการ", "สมุทรสงคราม", "สมุทรสาคร", "สระแก้ว", "สระบุรี", "สิงห์บุรี", "สุโขทัย", "สุพรรณบุรี", "สุราษฎร์ธานี", "สุรินทร์", "หนองคาย", "หนองบัวลำภู", "อ่างทอง", "อำนาจเจริญ", "อุดรธานี", "อุตรดิตถ์", "อุทัยธานี", "อุบลราชธานี"];
  const placeProv = n => (S.settings.placeProvince || {})[n] || '';
  const placeLabel = n => withIcon(n).concat(placeProv(n) ? [' #' + placeProv(n)] : []);
  const xlName = n => n + (S.settings.provinceInExcel !== false && placeProv(n) ? ' #' + placeProv(n) : '');
  const provList = () => el('datalist', { id: 'provinces' }, PROVINCES.map(x => el('option', { value: x })));
  const guessType = n => /^home\b|\bhome \(|บ้าน|\bhouse\b/i.test(n) ? 'home' : /resort|hotel|\binn\b|residence|\bplace\b/i.test(n) ? 'hotel' : /co\.|ltd|chemical|forge|metal|yuken|\btkl\b|tkl |tfo|panasonic|\bbpc\b|sika|matsui|azbil|\bkew\b|saraya|dai ichi|ieat|kokubo|amtec|mfg|ueno|yushiro|hanwa|factory|temco/i.test(n) ? 'factory' : '';   // เดาเบื้องต้นจากชื่อ — แก้ได้ในแท็บจัดการ
  // กฎระยะทางต่อชีท: ขั้นต่ำ kmMin (ค่าเริ่มต้น 300) – สูงสุด kmMax (ค่าเริ่มต้น 480) · 0 = ไม่ใช้ด้านนั้น · ปรับได้ในตั้งค่า
  const kmLimits = () => ({ lo: S.settings.kmMin == null ? 300 : Number(S.settings.kmMin), hi: S.settings.kmMax == null ? 480 : Number(S.settings.kmMax) });
  const kmMeter = trips => {
    const { lo, hi } = kmLimits(); if (!(lo > 0) && !(hi > 0)) return null;
    if (!trips.length) return el('div', { class: 'card' }, el('div', { class: 'm-top' }, el('b', {}, ic('ruler'), ` กฎระยะทางต่อชีท ${lo > 0 ? lo : '—'}–${hi > 0 ? hi : '—'} km`), el('span', { class: 'muted' }, '0 km')),
      el('div', { class: 'meter' }, el('i', { style: 'width:0' })), el('div', { class: 'muted small' }, 'ยังไม่มีเที่ยวในสัปดาห์นี้ — เริ่มตรวจเกณฑ์เมื่อมีรายการ'));
    const t = num(sumKm(trips)), top = hi > 0 ? hi : Math.max(lo * 1.6, t), pct = x => Math.max(0, Math.min(100, Math.round(x / top * 100)));
    const level = lo > 0 && t < lo ? 'low' : hi > 0 && t > hi ? 'high' : 'ok';
    const color = level === 'ok' ? '#16a34a' : level === 'low' ? 'var(--warn)' : 'var(--bad)';
    const lines = [];
    if (lo > 0 && t < lo) lines.push(`ยังไม่ถึงขั้นต่ำ: ต้องวิ่งอีกอย่างน้อย ${num(lo - t)} km`);
    if (hi > 0 && t > hi) lines.push(`เกินสูงสุด ${num(t - hi)} km — ลดระยะทาง/ตรวจสอบรายการ`);
    if (level === 'ok') lines.push(hi > 0 ? `อยู่ในเกณฑ์ ✓ · เพิ่มได้อีก ${num(hi - t)} km ก่อนเกินสูงสุด` : 'อยู่ในเกณฑ์ ✓');
    // ระยะผิดเกณฑ์ → แนะนำการตัดรอบบิลน้ำมัน (มากไป: จุดตัดที่สะสมไม่เกินสูงสุด · น้อยไป: ยังไม่ควรตัดรอบ)
    const sorted = trips.slice().sort((a, b) => pos(a).localeCompare(pos(b))), cutOnSheet = sorted.filter(isCut);
    let advice = null;
    if (hi > 0 && t > hi) {
      let cum = 0, idx = -1, at = 0; sorted.forEach((x, i) => { cum += Number(x.km) || 0; if (cum <= hi) { idx = i; at = cum; } });
      advice = idx >= 0
        ? el('div', { class: 'advice' }, ic('scissors'), el('div', {}, `ควรตัดรอบบิลน้ำมันหลังเที่ยวที่ ${idx + 1} (${fmtD(sorted[idx].date)} ${sorted[idx].origin} → ${sorted[idx].dest}) — สะสม ${num(at)} km อยู่ในเกณฑ์ · ส่วนที่เหลือ ${num(t - at)} km ไปรอบถัดไป`),
          isCut(sorted[idx]) ? el('div', { class: 'muted small' }, 'ตัดรอบตรงนี้แล้ว') : el('button', { class: 'btn', onclick: () => cutFuel(sorted[idx]) }, ic('scissors'), 'ตัดรอบน้ำมันตรงนี้'))
        : el('div', { class: 'advice' }, 'เที่ยวแรกของชีทเกินสูงสุดอยู่แล้ว — ตรวจสอบระยะทางของเที่ยวนั้น');
    } else if (lo > 0 && t < lo) {
      advice = el('div', { class: 'advice' }, ic('info'), el('div', {}, `ยังไม่ควรตัดรอบบิลน้ำมัน: ระยะรอบนี้ยังไม่ถึง ${lo} km — วิ่งต่ออีก ${num(lo - t)} km แล้วค่อยตัดรอบ (หรือรวมกับสัปดาห์ถัดไป)` + (cutOnSheet.length ? ` · ⚠ ชีทนี้ตัดรอบไปแล้ว ${cutOnSheet.length} จุด ทำให้ระยะต่ำกว่าเกณฑ์` : '')));
    }
    return el('div', { class: 'card' }, el('div', { class: 'm-top' }, el('b', {}, ic('ruler'), ` กฎระยะทางต่อชีท ${lo > 0 ? lo : '—'}–${hi > 0 ? hi : '—'} km`), el('b', { style: `color:${color}` }, `${t} km`)),
      el('div', { class: 'meter' }, el('i', { style: `width:${pct(t)}%;background:${color}` }), lo > 0 ? el('span', { class: 'mk', style: `left:${pct(lo)}%`, title: 'ขั้นต่ำ ' + lo }) : null),
      lines.map(l => el('div', { class: level === 'ok' ? 'muted small' : 'small', style: level === 'ok' ? '' : `color:${color}` }, l)),
      advice, el('button', { class: 'lnk', onclick: () => show('settings') }, 'ตั้งค่ากฎ'));
  };
  const kmCheck = total => {
    const lo = S.settings.kmMin == null ? 300 : Number(S.settings.kmMin), hi = S.settings.kmMax == null ? 480 : Number(S.settings.kmMax), t = num(total);   // 0 = ปิดการเตือนด้านนั้น
    if (lo > 0 && t < lo) return { level: 'low', msg: `ระยะทางรวม ${t} km น้อยกว่า ${lo} km (ขาดอีก ${num(lo - t)} km)` };
    if (hi > 0 && t > hi) return { level: 'high', msg: `ระยะทางรวม ${t} km เกิน ${hi} km (เกิน ${num(t - hi)} km)` };
    return null;
  };
  const sumKm = trips => trips.reduce((s, t) => s + (Number(t.km) || 0), 0);
  const kmWarnOf = trips => trips.length ? kmCheck(sumKm(trips)) : null;
  const mapBadge = trips => { const n = trips.filter(t => !S.imgInfo[t.id]).length; return n ? el('em', { class: 'kmwarn' }, `🗺 ยังไม่มีรูปแผนที่ ${n}/${trips.length} เที่ยว (ในไฟล์ Excel จะเป็นกรอบ NO MAP IMAGE)`) : null; };
  const kmBadge = trips => { const w = kmWarnOf(trips); return w ? el('em', { class: 'kmwarn' }, '⚠ ' + w.msg) : null; };

  const S = { periods: [], trips: [], settings: { name: '', carNo: '', rate: 0, places: [] }, exports: [], imgInfo: {}, curId: null, editId: null, pendingImg: undefined, view: 'trips' };

  function toast(msg, bad, action) {
    const t = $('#toast'); t.replaceChildren(el('span', {}, msg));
    if (action) t.append(el('button', { onclick: () => { clearTimeout(toast.t); t.className = ''; action.fn(); } }, action.label));
    t.className = 'show' + (bad ? ' bad' : ''); clearTimeout(toast.t); toast.t = setTimeout(() => t.className = '', action ? 7000 : 3500);
  }

  async function load() {
    S.periods = (await DB.all('periods')).filter(p => !p.deleted).sort((a, b) => b.start.localeCompare(a.start));
    S.trips = await DB.all('trips');
    S.exports = (await DB.all('exports')).filter(x => !x.deleted).sort((a, b) => b.createdAt - a.createdAt);
    const imgs = await DB.all('imgs'); S.imgInfo = {}; imgs.forEach(i => S.imgInfo[i.id] = i);
    const st = await DB.get('meta', 'settings'); if (st) Object.assign(S.settings, st);
    if (Array.isArray(window.SEED_PLACES)) {            // เติมสถานที่จากไฟล์อ้างอิงทุกชื่อ (เพิ่มเฉพาะชื่อที่ยังไม่เคยเติม — ชื่อที่ผู้ใช้ลบแล้วไม่ถูกเติมกลับ แก้/ลบได้ในแท็บจัดการ)
      const done = new Set(S.settings.seededNames || []), fresh = window.SEED_PLACES.filter(n => !done.has(n));
      if (fresh.length) { S.settings.places = [...new Set([...(S.settings.places || []), ...fresh])]; S.settings.seededNames = [...done, ...fresh]; S.settings.placesSeeded = true; await saveSettings(); }
    }
    if (!S.settings.homeGuessed) {                        // ครั้งเดียว: ชื่อที่เป็น "บ้าน" (เช่น Home (Lat Pla Khao)) ติ้กเป็นบ้านให้ ถ้ายังไม่ได้ระบุประเภท
      const pt = S.settings.placeTypes = S.settings.placeTypes || {};
      (S.settings.places || []).forEach(n => { if (!pt[n] && guessType(n) === 'home') pt[n] = 'home'; });
      S.settings.homeGuessed = true; await saveSettings();
    }
    if (Array.isArray(window.SEED_SAME) && !S.settings.sameSeeded) {              // ครั้งแรก: กลุ่ม "ที่เดียวกัน" ที่ผู้ใช้ระบุ (ยกเลิก/แก้ได้ในแท็บจัดการ)
      for (const g of window.SEED_SAME) for (const n of g.slice(1)) if (!sameMap()[coreKeyOf(n)] && canonKey(n) !== canonKey(g[0])) sameMap()[coreKeyOf(n)] = canonKey(g[0]);
      S.settings.sameSeeded = true; libIdx = null; await rekeyAll(); await saveSettings();
    }
    if (Array.isArray(window.SEED_DIFFERENT) && !S.settings.diffSeeded) {          // ครั้งแรก: คู่ชื่อที่ผู้ใช้ยืนยันว่า "คนละที่/คนละสาขา" — ไม่เสนอให้เป็นที่เดียวกัน
      const ig = new Set(S.settings.sameIgnored || []);
      window.SEED_DIFFERENT.forEach(([a, b]) => { ig.add(normName(a) + '>' + normName(b)); ig.add(normName(b) + '>' + normName(a)); });
      S.settings.sameIgnored = [...ig]; S.settings.diffSeeded = true; await saveSettings();
    }
    if (!S.settings.typesGuessed) {                       // ครั้งแรก: เดาประเภท (โรงแรม/โรงงาน) จากชื่อ ให้ผู้ใช้ติ๊กแก้ภายหลัง
      const pt = S.settings.placeTypes = S.settings.placeTypes || {};
      (S.settings.places || []).forEach(n => { const g = guessType(n); if (g && !pt[n]) pt[n] = g; });
      S.settings.typesGuessed = true; await saveSettings();
    }
    if (!S.settings.rateMigrated) { S.settings.rate = Number(S.settings.rate) === 5 ? 0 : Number(S.settings.rate) || 0; S.settings.rateMigrated = true; }   // รถบริษัท: ค่าเดิม 5 เป็นแค่ค่าตั้งต้น ไม่ได้ตั้งเอง
    if (!S.settings.routeCacheBuilt) {                    // ครั้งแรก: จำเส้นทาง/รูปที่ผู้ใช้เคยคีย์เองไว้ใน cache (เที่ยวใหม่สุดชนะ)
      for (const t of S.trips.slice().sort((a, b) => a.date.localeCompare(b.date) || (a.order || 0) - (b.order || 0))) await rememberRoute(t.origin, t.dest, t.km, t.toll, S.imgInfo[t.id] || null);
      S.settings.routeCacheBuilt = true; await saveSettings();
    }
    if (!S.periods.find(p => p.id === S.curId)) S.curId = S.periods[0] && S.periods[0].id;
  }
  const cur = () => S.periods.find(p => p.id === S.curId);
  const tripsOf = id => S.trips.filter(t => t.periodId === id).sort((a, b) => a.date.localeCompare(b.date) || (a.order || 0) - (b.order || 0));
  async function touch(p) { p.updatedAt = Date.now(); await DB.put('periods', p); Sync.schedulePush(); }
  async function saveSettings() { S.settings.updatedAt = Date.now(); await DB.put('meta', Object.assign({ key: 'settings' }, S.settings)); Sync.schedulePush(); }

  // ---------- image handling ----------
  async function compress(file) {
    const bmp = await createImageBitmap(file); let side = 1600, q = 0.85, data, w, h;
    // ทุกรูปแผนที่ใช้สัดส่วนเดียวกัน (สัดส่วนภาพหน้าจอ iPhone 868:1886) — เติมขอบขาวถ้าสัดส่วนต่าง จะได้ขนาดเท่ากันทุกรูปใน Excel
    const AR = 868 / 1886; let bw = bmp.width, bh = bmp.height, ox = 0, oy = 0;
    if (bw / bh > AR) { bh = Math.round(bw / AR); oy = Math.round((bh - bmp.height) / 2); } else { bw = Math.round(bh * AR); ox = Math.round((bw - bmp.width) / 2); }
    for (let i = 0; i < 8; i++) {
      const sc = Math.min(1, side / Math.max(bw, bh)); w = Math.round(bw * sc); h = Math.round(bh * sc);
      const c = document.createElement('canvas'); c.width = w; c.height = h; const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, w, h); x.drawImage(bmp, ox * sc, oy * sc, bmp.width * sc, bmp.height * sc);
      data = c.toDataURL('image/jpeg', q); if (data.length <= 900000) break; q = Math.max(0.5, q - 0.1); side = Math.round(side * 0.8);
    }
    return { data, w, h, sig: data.length + ':' + data.slice(-48), bytes: data.length };
  }

  // ---------- read the Google Maps screenshot (OCR, runs in the browser) ----------
  let ocrP;
  function ocrWorker() {
    if (!ocrP) ocrP = new Promise((res, rej) => {
      const s = document.createElement('script'); s.src = 'https://cdnjs.cloudflare.com/ajax/libs/tesseract.js/5.1.0/tesseract.min.js';
      s.onload = () => Tesseract.createWorker('eng+tha').then(res, rej); s.onerror = () => rej(new Error('โหลดตัวอ่านภาพไม่ได้ (ต้องต่อเน็ต)'));
      document.head.append(s);
    }).catch(e => { ocrP = null; throw e; });
    return ocrP;
  }
  // โหลดรูปเป็น Blob: ใช้ fetch ก่อน ถ้าเบราว์เซอร์/เซอร์วิสเวอร์เกอร์ปฏิเสธ (Failed to fetch) ให้โหลดผ่านแท็ก <img> แล้วแปลงด้วย canvas แทน (รูปในโฟลเดอร์เดียวกัน)
  // โฟลเดอร์ map-library ที่ผู้ใช้เลือกเอง (File System Access) — ใช้เป็นแหล่งรูปสำรองเมื่อโหลดผ่านเซิร์ฟเวอร์ไม่ได้
  let libDir = null;
  async function libDirGet(ask) {
    if (!libDir) { try { const r = await DB.get('meta', 'libdir'); libDir = r && r.handle || null; } catch (e) {} }
    if (!libDir) return null;
    try { let p = await libDir.queryPermission({ mode: 'read' }); if (p !== 'granted' && ask) p = await libDir.requestPermission({ mode: 'read' }); return p === 'granted' ? libDir : null; } catch (e) { return null; }
  }
  async function scanLibDir(ask) {                                                       // อ่านรายชื่อรูปในโฟลเดอร์ที่กำหนด (ชื่อไฟล์แบบ "2026-11-23 ต้นทาง to ปลายทาง.jpg") เพิ่มเข้าคลัง
    const dir = await libDirGet(ask); if (!dir) return -1; let n = 0; const have = new Set((window.MAP_LIBRARY = window.MAP_LIBRARY || []).map(e => e.file));
    for await (const [name, h] of dir.entries()) {
      if (h.kind !== 'file' || have.has(name)) continue; const m = name.match(/^(\d{4}-\d{2}-\d{2})\s+(.+?)\s+to\s+(.+)\.(?:jpe?g|png|webp)$/i); if (!m) continue;
      window.MAP_LIBRARY.push({ file: name, date: m[1], origin: m[2], dest: m[3] }); n++;
    }
    libIdx = null; return n;
  }
  async function clearLibDir() { libDir = null; try { await DB.del('meta', 'libdir'); } catch (e) {} toast('กลับไปใช้โฟลเดอร์ map-library ของแอป'); rSettings(); }
  async function pickLibDir() {
    if (!window.showDirectoryPicker) return toast('เบราว์เซอร์นี้เลือกโฟลเดอร์ไม่ได้ — ใช้ Chrome หรือ Edge', true);
    try {
      libDir = await showDirectoryPicker({ mode: 'read' }); await DB.put('meta', { key: 'libdir', handle: libDir }); const added = await scanLibDir(false);
      autoTried.clear(); await load(); const n = await autoPull(S.trips); render(); if (S.view === 'settings') rSettings(); toast(`ตั้งโฟลเดอร์แผนที่เก่า "${libDir.name}" แล้ว` + (added > 0 ? ` · พบรูปใหม่ ${added} รูป` : '') + (n ? ` · ดึงรูปให้ ${n} เที่ยว` : ''));
    } catch (e) { if (e && e.name !== 'AbortError') toast('ตั้งโฟลเดอร์ไม่ได้: ' + e.message, true); }
  }
  async function fetchBlob(url) {
    if (url.startsWith('map-library/')) { try { const dir = await libDirGet(false); if (dir) { const b = await (await dir.getFileHandle(decodeURIComponent(url.slice(12)))).getFile(); if (b.size) return b; } } catch (e) {} }   // โฟลเดอร์ที่ผู้ใช้กำหนดเองมาก่อน
    try { const r = await fetch(url); if (r.ok) { const b = await r.blob(); if (b.size) return b; } } catch (e) {}
    if (url.startsWith('map-library/')) { try { const dir = await libDirGet(true); if (dir) { const b = await (await dir.getFileHandle(decodeURIComponent(url.slice(12)))).getFile(); if (b.size) return b; } } catch (e) {} }   // สำรอง: โฟลเดอร์ที่ผู้ใช้เลือกเอง
    return new Promise((res, rej) => {
      const im = new Image(); im.onload = () => { const c = document.createElement('canvas'); c.width = im.naturalWidth; c.height = im.naturalHeight; c.getContext('2d').drawImage(im, 0, 0); c.toBlob(b => b ? res(b) : rej(new Error('แปลงรูปไม่ได้')), 'image/jpeg', 0.92); };
      im.onerror = () => rej(new Error('โหลดรูปไม่ได้')); im.src = url;
    });
  }
  const ocrErr = e => /fetch|network|load|script/i.test(String(e && e.message)) ? 'อ่านภาพไม่ได้ — ต้องต่อเน็ตเพื่อโหลดตัวอ่านภาพ (ลองใหม่เมื่อมีเน็ต)' : String(e && e.message || e);
  const normName = s => (s || '').toLowerCase().replace(/[^a-z0-9฀-๿]/g, '');
  function matchPlace(raw) {                                  // alias (learned) → known place (fuzzy) → raw text
    const al = (S.settings.aliases || {})[normName(raw)]; if (al) return al;
    const n = normName(raw); if (n.length < 3) return raw;
    const hit = placesList().find(p => { const q = normName(p); return q === n || (q.length >= 4 && n.length >= 4 && (q.includes(n) || n.includes(q))); });
    return hit || raw;
  }
  async function readMap(file) {
    const bmp = await createImageBitmap(file); const W = await ocrWorker();
    const grab = async (y0, y1, x0, x1) => {
      const w = Math.round(bmp.width * (x1 - x0)), h = Math.round(bmp.height * (y1 - y0)), k = Math.min(2, 1400 / w);
      const c = document.createElement('canvas'); c.width = Math.round(w * k); c.height = Math.round(h * k); const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
      x.drawImage(bmp, bmp.width * x0, bmp.height * y0, w, h, 0, 0, c.width, c.height);
      return (await W.recognize(c)).data.text;
    };
    await W.setParameters({ tessedit_pageseg_mode: '7' });          // one text line per crop (origin / destination boxes)
    const clean = t => t.replace(/\n/g, ' ').replace(/^[^A-Za-z0-9฀-๿]+/, '').replace(/[\s…]+$/, '').trim();
    const info = { origin: clean(await grab(0.079, 0.118, 0.125, 0.86)), dest: clean(await grab(0.127, 0.168, 0.125, 0.86)) };
    info.origin = info.origin.replace(/([฀-๿])\s+(?=[฀-๿])/g, '$1'); info.dest = info.dest.replace(/([฀-๿])\s+(?=[฀-๿])/g, '$1');   // OCR ใส่ช่องว่างระหว่างอักษรไทย
    const bot = await grab(0.818, 0.852, 0.165, 0.80);                                  // "Arrive 00:43, 16 Nov 2026"
    await W.setParameters({ tessedit_char_whitelist: '0123456789.,kmKM ' });
    const kmTxt = await grab(0.849, 0.882, 0.165, 0.50);                                 // "113 km" / "6.6 km"
    await W.setParameters({ tessedit_char_whitelist: '' });
    const km = kmTxt.match(/(\d{1,4}(?:[.,]\d{1,2})?)\s*km/i); if (km) info.km = Number(km[1].replace(',', '.'));
    const dm = bot.match(/(\d{1,2})\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*(20\d\d)/i);
    if (dm) info.date = `${dm[3]}-${pad(MON.findIndex(m => m.toLowerCase() === dm[2].toLowerCase()) + 1)}-${pad(Number(dm[1]))}`;
    return info;
  }

  // ---------- navigation ----------
  function show(v) { S.view = v; document.querySelectorAll('nav button').forEach(b => b.classList.toggle('on', b.dataset.v === v)); document.querySelectorAll('main > section').forEach(s => s.hidden = s.id !== 'v-' + v); render(); }
  function render() { ({ trips: rTrips, manage: rManage, export: rExport, history: rHistory, settings: rSettings })[S.view](); }

  // ---------- trips ----------
  // combo box: คลิก/แตะช่อง หรือกด ▾ เพื่อดูรายการที่เคยใช้ พิมพ์เพื่อกรอง/เพิ่มชื่อใหม่ได้
  function combo(input, getItems) {
    input.removeAttribute('list'); input.setAttribute('autocomplete', 'off');
    const menu = el('div', { class: 'menu', hidden: '' }); let picking = false, typeF = '', curFilter = '';
    const close = () => { menu.hidden = true; };
    const render = filter => {
      curFilter = filter; menu.replaceChildren(); const q = normName(filter); let n = 0;
      if (Object.values(S.settings.placeTypes || {}).some(Boolean)) menu.append(el('div', { class: 'chips' }, [['', 'ทั้งหมด'], ['hotel', TYPES.hotel], ['factory', TYPES.factory], ['home', TYPES.home]].map(([t, l]) => el('button', { type: 'button', class: 'chip' + (typeF === t ? ' on' : ''), onpointerdown: e => { e.preventDefault(); typeF = t; render(curFilter); } }, l))));
      getItems().forEach(it => {
        if (q && !normName(it.v).includes(q)) return; if (typeF && placeType(it.v) !== typeF) return; n++;
        menu.append(el('div', { class: 'opt' + (it.hot ? ' hot' : ''), onpointerdown: e => { e.preventDefault(); picking = true; input.value = it.v; close(); input.dispatchEvent(new Event('input', { bubbles: true })); picking = false; } }, el('span', {}, placeLabel(it.v)), it.hint ? el('small', {}, it.hint) : null));
      });
      if (!n && !String(filter || '').trim()) menu.append(el('div', { class: 'opt none' }, 'ยังไม่มีสถานที่ในรายการ — เพิ่มด้านล่างได้เลย'));
      const typed = String(filter || '').trim();                                   // ＋ เพิ่มสถานที่ใหม่ (บันทึกลงรายการสถานที่ ใช้ซ้ำได้ทุกช่อง)
      if (!typed || !getItems().some(it => normName(it.v) === normName(typed))) {
        menu.append(el('div', { class: 'opt add', onpointerdown: async e => {
          e.preventDefault(); close();
          const name = typed || (prompt('ชื่อสถานที่ใหม่') || '').trim(); if (!name) return;
          S.settings.places = [...new Set([...(S.settings.places || []), name])]; await saveSettings();
          picking = true; input.value = name; input.dispatchEvent(new Event('input', { bubbles: true })); picking = false; toast(`เพิ่มสถานที่ "${name}" แล้ว`);
        } }, el('span', {}, typed ? `＋ เพิ่ม "${typed}" เป็นสถานที่ใหม่` : '＋ เพิ่มสถานที่ใหม่…')));
      }
    };
    const open = filter => { render(filter || ''); menu.hidden = false; };
    const btn = el('button', { type: 'button', class: 'cbtn', 'aria-label': 'เลือกจากรายการ', onpointerdown: e => { e.preventDefault(); if (menu.hidden) { input.focus(); open(''); } else close(); } }, ic('chev'));
    input.addEventListener('focus', () => open(''));
    input.addEventListener('input', () => { if (!picking) open(input.value); });
    input.addEventListener('blur', () => setTimeout(close, 150));
    return el('div', { class: 'combo' }, input, btn, menu);
  }
  function placeStats() {                                       // ชื่อสถานที่เรียงตามความถี่ที่ใช้
    const c = {}; (S.settings.places || []).forEach(p => c[p] = c[p] || 0);
    S.trips.forEach(t => { c[t.origin] = (c[t.origin] || 0) + 1; c[t.dest] = (c[t.dest] || 0) + 1; });
    return Object.entries(c).filter(([k]) => k).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
  }
  function placesList() { const s = new Set(S.settings.places || []); S.trips.forEach(t => { s.add(t.origin); s.add(t.dest); }); return [...s].filter(Boolean).sort(); }
  function statsRow(list) {
    const km = list.reduce((s, t) => s + (Number(t.km) || 0), 0), withMap = list.filter(t => S.imgInfo[t.id]).length;
    const stat = (label, value, cls = '') => el('div', { class: 'stat ' + cls }, el('small', {}, label), el('b', {}, value));
    return el('div', { class: 'card stats' }, stat('ระยะทางรวม (A)', num(km) + ' km'),
      Number(S.settings.rate) > 0 ? stat(`ค่าระยะทาง ×${S.settings.rate}`, Math.round(km * S.settings.rate).toLocaleString() + ' ฿') : null,
      stat('จำนวนเที่ยว', `${list.length}/${CarMileXlsx.MAX_ROWS}`), stat('รูปแผนที่', `${withMap}/${list.length}`, list.length && withMap < list.length ? 'warn' : ''));
  }
  function rTrips() {
    const root = $('#v-trips'); root.replaceChildren();
    const p = cur();
    const sel = el('select', { 'aria-label': 'เลือกสัปดาห์', onchange: async e => { S.curId = e.target.value; S.editId = null; S.addNew = false; S.addDay = null; S.pendingImg = undefined; await autoPull(tripsOf(S.curId)); rTrips(); } }, S.periods.map(x => el('option', { value: x.id, ...(x.id === S.curId ? { selected: '' } : {}) }, `${kmWarnOf(tripsOf(x.id)) ? '⚠ ' : ''}${CarMileXlsx.periodName(x)}  ·  Map ${x.no}`)));
    root.append(el('div', { class: 'pagehead' }, S.periods.length ? sel : el('b', {}, 'ยังไม่มีสัปดาห์'), el('button', { class: 'btn', onclick: newPeriod }, ic('plus'), 'สัปดาห์ใหม่')));
    if (!p) { root.append(el('div', { class: 'card empty' }, el('div', { class: 'empty-ic' }, ic('route')), el('b', {}, 'เริ่มจากสร้างสัปดาห์แรก'), el('p', {}, 'หนึ่งสัปดาห์ = หนึ่งชีทฟอร์ม + หนึ่งชีทแผนที่ ในไฟล์ Excel'), el('button', { class: 'btn primary', onclick: newPeriod }, ic('plus'), 'สร้างสัปดาห์แรก'))); return; }
    const list = tripsOf(p.id);
    root.append(el('div', { class: 'row small sheetmeta' }, el('span', {}, `${fmtD(p.start)} – ${fmtD(p.end)}`), el('button', { class: 'lnk', onclick: () => editPeriod(p) }, 'แก้ช่วงวันที่'), el('button', { class: 'lnk danger', onclick: () => delPeriod(p) }, 'ลบสัปดาห์นี้')));
    const top = el('div', { class: 'sp-top' });
    const meter = kmMeter(list); if (meter) top.append(meter);
    const fa = fuelAlert(); if (fa) top.append(fa);
    if (list.length) top.append(statsRow(list));
    const noMap = list.filter(t => !S.imgInfo[t.id]).length;
    if (noMap) top.append(el('div', { class: 'row small' }, el('span', { class: 'muted' }, `${noMap} เที่ยวยังไม่มีรูปแผนที่`), el('button', { class: 'lnk', onclick: () => pullOldMaps(list.filter(t => !S.imgInfo[t.id])) }, 'ดึงรูปแผนที่เก่า'), el('button', { class: 'lnk', onclick: pickLibDir }, 'เลือกโฟลเดอร์ map-library'), el('button', { class: 'lnk', onclick: () => diagnoseMaps(list.filter(t => !S.imgInfo[t.id])) }, 'ตรวจสอบสาเหตุ')));
    const box = el('div', { class: 'sp-list' });
    if (!list.length) box.append(el('div', { class: 'card empty' }, el('div', { class: 'empty-ic' }, ic('map')), el('b', {}, 'ยังไม่มีเที่ยวในสัปดาห์นี้'), el('p', {}, 'แนบภาพแผนที่ Google ในฟอร์ม แอปจะอ่านต้นทาง ปลายทาง ระยะทางและวันที่ให้ หรือกรอกเองก็ได้')));
    let lastDate = '';
    const skipDays = Object.keys(p.skip || {}).filter(d => !list.some(t => t.date === d)).sort();
    const skipRow = d => el('div', { class: 'skiprow' }, el('span', {}, `${fmtD(d)} · ข้ามวัน (${p.skip[d]})`), el('button', { class: 'lnk', onclick: async () => { delete p.skip[d]; await touch(p); await load(); rTrips(); } }, 'ยกเลิกการข้าม'));
    list.forEach(t => {
      while (skipDays.length && skipDays[0] < t.date) box.append(skipRow(skipDays.shift()));
      if (t.date !== lastDate) {
        lastDate = t.date; const n = list.filter(x => x.date === t.date).length, nm = list.filter(x => x.date === t.date && S.imgInfo[x.id]).length;
        box.append(el('div', { class: 'day' }, el('span', {}, `${fmtD(t.date)} · ${n}/${MAX_DAY} เที่ยว · รูปแผนที่ ${nm}/${n}` + (nm < n ? ' ⚠' : '')), n < MAX_DAY ? el('button', { class: 'plus', 'aria-label': 'เพิ่มเที่ยวในวันนี้', title: 'เพิ่มเที่ยวในวันนี้', onclick: () => { S.addDay = t.date; S.editId = null; S.addNew = true; S.pendingImg = undefined; rTrips(); window.scrollTo({ top: 0, behavior: 'smooth' }); } }, ic('plus')) : el('span', { class: 'warn small' }, 'ครบ')));
      }
      const im = S.imgInfo[t.id];
      box.append(el('div', { class: 'trip' + (S.editId === t.id ? ' sel' : ''), tabindex: '0', role: 'button', 'aria-label': `แก้ไขเที่ยว ${t.origin} ไป ${t.dest}`, onkeydown: e => { if (e.key === 'Enter' && e.target === e.currentTarget) e.currentTarget.click(); }, onclick: () => { S.editId = t.id; S.pendingImg = undefined; rTrips(); window.scrollTo({ top: 0, behavior: 'smooth' }); } },
        el('div', { class: 'tr-main' }, el('b', {}, placeLabel(t.origin)), ' → ', el('b', {}, placeLabel(t.dest)), el('button', { type: 'button', class: 'trx', 'aria-label': 'ลบเที่ยวนี้', title: 'ลบเที่ยวนี้', onclick: e => { e.stopPropagation(); deleteTrip(t, p); } }, ic('x', 'sm'))),
        el('div', { class: 'tr-sub' }, el('span', {}, `${num(t.km)} km`), el('button', { class: 'cut' + (isCut(t) ? ' on' : ''), title: 'ตัดรอบน้ำมันหลังเที่ยวนี้', onclick: e => { e.stopPropagation(); cutFuel(t); } }, ic('scissors', 'sm'), isCut(t) ? 'ตัดรอบแล้ว' : 'ตัดรอบน้ำมัน')),
        im ? el('img', { class: 'thumb', src: im.data, alt: 'แผนที่', title: 'คลิกเพื่อขยาย', onclick: e => { e.stopPropagation(); showBig(im.data, `${t.origin} → ${t.dest}`); } }) : el('span', { class: 'nomap', title: 'ยังไม่มีรูปแผนที่ และไม่พบรูปเก่าของเส้นทางนี้ — แนบเองได้ตอนแก้ไข' }, 'ไม่มีรูป')));
    });
    skipDays.forEach(d => box.append(skipRow(d)));
    root.append(el('div', { class: 'split' }, top, el('div', { class: 'sp-form' }, tripForm(p)), box));
  }

  // ---------- วันที่ในกรอบเวลาของชีท: เริ่มที่วันแรก + ไปวันถัดไปเรื่อย ๆ จนครบ · ข้ามวันได้ (วันหยุด/ลาป่วย) ----------
  const WD = ['อา', 'จ', 'อ', 'พ', 'พฤ', 'ศ', 'ส'], SKIP_REASONS = ['วันหยุด', 'ลาป่วย', 'ลากิจ', 'เข้า BPC', 'อื่น ๆ'];
  function dayDates(p) { const out = []; let d = p.start; while (d <= p.end && out.length < 31) { out.push(d); d = addDays(d, 1); } return out; }
  function firstOpenDay(p, list) { const skip = p.skip || {}; return dayDates(p).find(d => !skip[d] && !list.some(t => t.date === d)) || null; }   // วันแรกที่ยังไม่มีเที่ยวและไม่ได้ข้าม
  function stepDay(p, d) { const skip = p.skip || {}; let x = addDays(d, 1); while (x <= p.end) { if (!skip[x]) return x; x = addDays(x, 1); } return null; }   // "+ วันถัดไป"
  function advanceDay(p, d) {                                                         // บันทึกครบ 2 เที่ยวแล้ว → ไปวันถัดไปที่ยังว่างให้เอง
    const L = tripsOf(p.id); if (L.filter(t => t.date === d).length < 2) return d;
    const skip = p.skip || {}; let x = addDays(d, 1); while (x <= p.end) { if (!skip[x] && !L.some(t => t.date === x)) return x; x = addDays(x, 1); } return d;
  }
  const copyOn = () => { if (S.copyPrev === undefined) S.copyPrev = lsGet('cm_copyprev') === '1'; return !!S.copyPrev; };
  function dayPanel(p, list, curDate, rerender, compact) {
    const skip = p.skip || {}, dates = dayDates(p), done = dates.filter(d => list.some(t => t.date === d)).length, skipped = dates.filter(d => skip[d]).length;
    const pick = d => { S.addNew = false; S.addDay = d; const first = list.filter(t => t.date === d).sort((a, b) => (a.order || 0) - (b.order || 0))[0]; S.editId = first && d === curDate ? null : (first ? first.id : null); S.pendingImg = undefined; rerender(); };   // เลือกวันที่มีเที่ยวแล้ว → ฟอร์มซ้ายแสดงเที่ยวแรกของวันนั้น (ตรงกับรายการขวา) ใช้ ◀ ▶ เลื่อนดูเที่ยวอื่น ＋ ที่หัววันเพื่อเพิ่ม
    const strip = el('div', { class: 'daystrip', role: 'group', 'aria-label': 'วันที่ในสัปดาห์นี้' }, dates.map(d => {
      const n = list.filter(t => t.date === d).length, [y, m, dd] = d.split('-').map(Number), wd = WD[new Date(y, m - 1, dd).getDay()];
      return el('button', { type: 'button', 'data-d': d, class: 'daychip' + (d === curDate ? ' on' : '') + (skip[d] ? ' skip' : ''), title: skip[d] ? `ข้ามวันนี้: ${skip[d]}` : `${fmtD(d)} · ${n} เที่ยว`, onclick: () => pick(d) },
        el('b', {}, String(dd)), el('small', {}, wd), n ? el('i', {}, String(n)) : skip[d] ? el('i', { class: 'dc-skip' }, '–') : null);
    }));
    const isSkip = !!skip[curDate], hasTrips = list.some(t => t.date === curDate), nxt = stepDay(p, curDate);
    const reason = el('select', { 'aria-label': 'เหตุผลที่ข้ามวัน' }, SKIP_REASONS.map(r => el('option', { value: r, ...(skip[curDate] === r ? { selected: '' } : {}) }, r)));
    const setSkip = async (on, why) => {
      if (on && hasTrips) { toast('วันนี้มีเที่ยวบันทึกอยู่แล้ว — ลบเที่ยวก่อนถึงจะตั้งเป็นวันข้ามได้', true); return rerender(); }
      p.skip = Object.assign({}, p.skip); if (on) p.skip[curDate] = why; else delete p.skip[curDate];
      await touch(p); S.addDay = on ? (stepDay(p, curDate) || curDate) : curDate; await load(); rerender();
    };
    const box = el('input', { type: 'checkbox', ...(isSkip ? { checked: '' } : {}), onchange: e => setSkip(e.target.checked, reason.value) });
    reason.addEventListener('change', () => { if (box.checked) setSkip(true, reason.value); });
    const panel = el('div', { class: 'daypanel' },
      el('div', { class: 'm-top' }, el('b', {}, 'เลือกวันที่'), el('span', { class: 'muted small' }, `บันทึกแล้ว ${done}/${dates.length} วัน` + (skipped ? ` · ข้าม ${skipped} วัน` : ''))),
      strip,
      el('div', { class: 'row small' }, el('label', { class: 'chk' }, el('input', { type: 'checkbox', ...(copyOn() ? { checked: '' } : {}), onchange: e => { S.copyPrev = e.target.checked; lsSet('cm_copyprev', S.copyPrev ? '1' : null); rerender(); } }), ' คัดลอกสถานที่ของวันก่อนหน้า (ต้นทาง/ปลายทาง/ระยะทาง/รูป)')),
      el('div', { class: 'row small' }, el('label', { class: 'chk' }, box, ` ข้ามวันที่ ${fmtD(curDate)} (วันหยุด/ลา/เข้า BPC)`), isSkip ? reason : null,
        nxt ? el('button', { type: 'button', class: 'btn', onclick: () => pick(nxt) }, ic('plus', 'sm'), `วันถัดไป (${fmtD(nxt)})`) : el('span', { class: 'muted small' }, 'ครบกรอบเวลาของสัปดาห์นี้แล้ว')));
    if (compact) panel.querySelectorAll('.row').forEach(r => r.remove());          // ตอนแก้ไขเที่ยว: แสดงแถบวันที่อย่างเดียว (กดเลือกวันอื่น = ออกจากโหมดแก้ไขไปวันนั้น)
    return panel;
  }

  // ฟอร์มเพิ่มเที่ยว: ค่าเริ่มต้น 2 ช่อง (ไป/กลับ) แต่ละช่อง = 1 เที่ยว + 1 รูปแผนที่ · กด "＋" เพื่อเพิ่มช่องที่ 3, 4, 5 (สูงสุด MAX_DAY ต่อวัน)
  async function deleteTrip(t, p) {                                                       // ลบเที่ยว (ใช้ร่วมกันทั้งปุ่ม × ในรายการและปุ่ม "ลบ" ในฟอร์ม) + เลิกทำได้
    const gone = Object.assign({}, t), goneImg = await DB.get('imgs', t.id);
    await DB.del('trips', t.id); await DB.del('imgs', t.id); await touch(p); if (S.editId === t.id) S.editId = null; S.pendingImg = undefined; S.skipCopy = true; S.addNew = true; await load(); rTrips();   // skipCopy: หลังลบ ไม่เติมเที่ยวจากวันก่อนหน้าให้ใหม่ (ไม่งั้นกด บันทึกทั้งหมด แล้วเที่ยวที่ลบกลับมา)
    toast('ลบเที่ยวแล้ว', false, { label: 'เลิกทำ', fn: async () => { await DB.put('trips', gone); if (goneImg) await DB.put('imgs', goneImg); await touch(p); await load(); rTrips(); } });
  }
  function tripForm(p) {
    const list = tripsOf(p.id);
    if (!S.editId && !S.addNew) {                                                    // วันที่มีเที่ยวครบแล้ว (2+) → ฟอร์มซ้ายแสดงเที่ยวแรกของวันนั้น ให้ตรงกับรายการขวา (กด ＋ หรือ ▶ ที่เที่ยวสุดท้ายเพื่อเพิ่มใหม่)
      const last0 = list[list.length - 1], d0 = S.addDay && S.addDay >= p.start && S.addDay <= p.end ? S.addDay : (firstOpenDay(p, list) || (last0 ? last0.date : p.start));
      const first0 = list.filter(t => t.date === d0).sort((a, b) => (a.order || 0) - (b.order || 0));
      if (first0.length >= 2) S.editId = first0[0].id;
    }
    const edit = S.trips.find(t => t.id === S.editId);
    const last = list[list.length - 1];
    const dayList = S.addDay ? list.filter(t => t.date === S.addDay) : [];
    const base = dayList.length ? dayList[dayList.length - 1] : last;             // เที่ยวถัดไป: ต้นทาง = ปลายทางของเที่ยวก่อนหน้า
    const date = el('input', { type: 'date', value: edit ? edit.date : (S.addDay && S.addDay >= p.start && S.addDay <= p.end ? S.addDay : (firstOpenDay(p, list) || (last ? last.date : p.start))), min: p.start, max: p.end });
    const existing = () => list.filter(t => t.date === date.value && (!edit || t.id !== edit.id)).length;
    const legs = []; let active = null;
    const legBox = el('div', {}), dayInfo = el('div', { class: 'small' });
    const addBtn = el('button', { type: 'button', class: 'btn wide', onclick: () => { if (edit) { if (existing() + 1 >= MAX_DAY) return; S.editId = null; S.addNew = true; S.skipCopy = true; S.addDay = edit.date; S.pendingImg = undefined; rTrips(); return; } if (existing() + legs.length >= MAX_DAY) return; addLeg({}); } });   // โหมดแก้ไข: ปุ่มนี้ = เพิ่มเที่ยวใหม่ของวันเดียวกัน

    const navBox = () => {                                                          // ลูกศรซ้าย/ขวา: เลื่อนดู/แก้ไขเที่ยวต่างๆ "ของวันที่เลือก" (ไม่ใช่ทั้งสัปดาห์)
      const day = edit ? edit.date : date.value, seq = list.filter(t => t.date === day).sort((a, b) => (a.order || 0) - (b.order || 0)), i = edit ? seq.findIndex(t => t.id === edit.id) : seq.length;
      const go = t => () => { S.editId = t ? t.id : null; S.addNew = !t; if (!t) S.addDay = day; S.pendingImg = undefined; rTrips(); };
      return el('span', { class: 'navbtns' },
        el('button', { type: 'button', class: 'btn', 'aria-label': 'เที่ยวก่อนหน้าของวันนี้', title: 'เที่ยวก่อนหน้าของวันนี้', ...(i <= 0 ? { disabled: '' } : {}), onclick: go(seq[i - 1]) }, '◀'),
        el('span', { class: 'muted small' }, edit ? `${i + 1}/${seq.length}` : `ใหม่ · ${seq.length}`),
        el('button', { type: 'button', class: 'btn', 'aria-label': 'เที่ยวถัดไปของวันนี้', title: edit && i === seq.length - 1 ? 'เพิ่มเที่ยวใหม่ของวันนี้' : 'เที่ยวถัดไปของวันนี้', ...(!edit ? { disabled: '' } : {}), onclick: go(seq[i + 1]) }, '▶'));
    };
    function makeLeg(init) {
      const L = { img: undefined, ocr: null, editTrip: init.id ? init : null, touched: false, setting: false };
      const f = { o: el('input', { value: init.origin || '', placeholder: 'Origin' }), d: el('input', { value: init.dest || '', placeholder: 'Destination' }),
        km: el('input', { type: 'number', step: '0.1', min: '0', inputmode: 'decimal', value: init.km || '', placeholder: '0' }),
        toll: { value: '' } };                                                              // ตัดค่าทางด่วนออกแล้ว (ไม่มีช่องกรอก)
      L.f = f;
      const status = el('div', { class: 'muted small' }), preview = el('div', { class: 'mapprev' }), file = el('input', { type: 'file', accept: 'image/*', hidden: '' });
      const title = el('b', {}), nav = navBox();
      const curImg = () => L.img === null ? null : (L.img || (L.editTrip && S.imgInfo[L.editTrip.id]) || null);
      const showPrev = () => { preview.replaceChildren(); const im = curImg(); if (im) { const ttl = `${f.o.value.trim() || 'แผนที่'} → ${f.d.value.trim() || ''}`; preview.append(el('div', { class: 'zoomwrap' }, el('img', { src: im.data, alt: 'แผนที่', title: 'คลิกเพื่อขยาย', onclick: () => showBig(im.data, ttl) }), el('button', { type: 'button', class: 'zoombtn', title: 'ขยายดูแผนที่', 'aria-label': 'ขยายดูแผนที่', onclick: () => showBig(im.data, ttl) }, ic('zoom'))), el('div', {}, el('button', { type: 'button', class: 'lnk danger', onclick: () => { L.img = null; showPrev(); } }, 'เอารูปออก'))); } };
      L.hasImg = () => !!curImg();
      L.valid = () => !!(f.o.value.trim() && f.d.value.trim());
      L.any = () => !!(f.o.value.trim() || f.d.value.trim() || f.km.value || L.img);
      const kmHint = el('span', { class: 'muted small' });
      const refreshKmHint = () => {
        const o = f.o.value.trim(), d = f.d.value.trim(), fx = o && d ? [routeMemGet(o, d), routeMemGet(d, o)].find(x => x && x.fixed) : null;
        kmHint.textContent = fx ? `บันทึกไว้แล้ว: ${num(fx.km)} km` + (Number(f.km.value) && Number(f.km.value) !== Number(fx.km) ? ' (ต่างจากช่องนี้ — กดบันทึกเพื่ออัปเดต)' : '') : '';
      };
      const saveKm = async () => {
        const o = f.o.value.trim(), d = f.d.value.trim(), km = Number(f.km.value);
        if (!o || !d) return toast('เลือกต้นทางและปลายทางก่อน', true); if (!(km > 0)) return toast('กรอกระยะทางก่อน', true);
        await rememberRoute(o, d, km, 0, null, true); await saveSettings(); refreshKmHint();
        const k1 = routeKeyOf(o, d), same = t => routeKeyOf(t.origin, t.dest) === k1 && Number(t.km) !== km;   // เฉพาะทิศทางเดียวกัน (ขากลับเป็นคนละเส้นทาง ระยะทางไม่เท่ากัน)
        const diff = S.trips.filter(same).length;                                   // เที่ยวที่บันทึกไว้แล้วของเส้นทางนี้ (ทุกสัปดาห์) ที่ระยะทางยังไม่ตรง
        if (diff && confirm(`ปรับระยะทางของเที่ยวที่บันทึกไว้แล้ว ${diff} รายการ (ต้นทาง→ปลายทางเดียวกัน ทุกสัปดาห์) ให้เป็น ${num(km)} km ด้วยไหม?`)) {
          await updateTrips(same, { km }); if (edit) { rTrips(); return toast(`บันทึกแล้ว และปรับ ${diff} รายการเป็น ${num(km)} km`); }
        }
        toast(`บันทึกแล้ว: ${o} → ${d} = ${num(km)} km — คราวหน้าเลือกสถานที่แล้วระยะทางขึ้นเอง`);
      };
      L.refreshKmHint = refreshKmHint; f.km.addEventListener('input', refreshKmHint);
      const fill = () => {                                                         // ดึงข้อมูลเก่า: km / ทางด่วน / รูป ของเส้นทางเดิม (หรือขากลับ)
        if (L.editTrip) return; const o = f.o.value.trim(), d = f.d.value.trim(); if (!o || !d) return;
        const find = (a, b) => S.trips.filter(t => t.origin === a && t.dest === b).sort((x, y) => (y.updatedAt || 0) - (x.updatedAt || 0))[0];
        const exact = find(o, d), m = exact || find(d, o);
        if (m) {
          f.km.value = m.km || '';
          if (exact && L.img === undefined && S.imgInfo[m.id]) { L.img = S.imgInfo[m.id]; showPrev(); }
        } else { const mem = routeMemGet(o, d) || routeMemGet(d, o); if (mem) { f.km.value = mem.km || ''; } }
        const fx = [routeMemGet(o, d), routeMemGet(d, o)].find(x => x && x.fixed); if (fx) f.km.value = fx.km || '';   // ระยะทางที่ผู้ใช้บันทึกไว้เอง มาก่อนทุกอย่าง
        refreshKmHint();
        if (L.img === undefined) resolveRouteImg(o, d).then(r => {                      // เลือกชื่อแล้ว แผนที่ขึ้นเอง
          if (!r) { if (L.img === undefined && f.o.value.trim() === o && f.d.value.trim() === d) whyNoMap(o, d).then(w => { status.textContent = 'ไม่มีรูปแผนที่เก่า: ' + w; }); return; }
          if (L.img !== undefined || f.o.value.trim() !== o || f.d.value.trim() !== d) return;
          L.img = r.img; showPrev(); status.textContent = r.source === 'library' ? `ใช้รูปแผนที่เก่า (${fmtD(r.entry.date)}) จากไฟล์อ้างอิง — เปลี่ยนได้` : 'ใช้รูปแผนที่เดิมของเส้นทางนี้ที่เคยแนบ — เปลี่ยนได้';
        });
      };
      L.set = (o, d) => { L.setting = true; f.o.value = o; f.d.value = d; L.setting = false; fill(); };
      const onType = () => { if (!L.setting) L.touched = true; fill(); if (legs[0] === L) syncReturn(); };
      f.o.addEventListener('input', onType); f.d.addEventListener('input', onType);
      [f.o, f.d, f.km].forEach(i => i.addEventListener('focus', () => { active = L; }));
      const cOrigin = combo(f.o, () => placeStats().map(([v, n]) => ({ v, hint: n ? `ใช้ ${n} ครั้ง` : '' })));
      const lastKm = (a, b) => { const m = S.trips.filter(t => t.origin === a && t.dest === b).sort((x, y) => (y.updatedAt || 0) - (x.updatedAt || 0))[0]; return m ? m.km : null; };
      const cDest = combo(f.d, () => {
        const o = f.o.value.trim(); const from = [...new Set(S.trips.filter(t => t.origin === o).map(t => t.dest))];
        const rest = placeStats().map(([v]) => v).filter(v => v !== o && !from.includes(v));
        return from.map(v => ({ v, hot: true, hint: lastKm(o, v) != null ? `${lastKm(o, v)} km` : '' })).concat(rest.map(v => ({ v, hint: lastKm(v, o) != null ? `${lastKm(v, o)} km (ขากลับ)` : '' })));
      });
      L.setFile = async fl => {                                                   // แนบภาพ → อ่านข้อมูลจากแผนที่ (OCR)
        active = L;
        try { L.img = await compress(fl); showPrev(); } catch (e) { return toast('อ่านรูปไม่ได้', true); }
        if (L.editTrip) return;
        status.textContent = '⏳ กำลังอ่านข้อมูลจากแผนที่… (ครั้งแรกอาจนาน ต้องโหลดตัวอ่านภาพ)';
        try {
          const i = await readMap(fl); L.ocr = i; const got = []; let warn = '';
          L.setting = true;
          if (i.origin) { f.o.value = matchPlace(i.origin); got.push('ต้นทาง'); }
          if (i.dest) { f.d.value = matchPlace(i.dest); got.push('ปลายทาง'); }
          L.setting = false; L.touched = true;
          if (i.km) { f.km.value = i.km; got.push('ระยะทาง ' + i.km + ' km'); }
          if (i.date && i.date >= p.start && i.date <= p.end) { date.value = i.date; updDay(); got.push('วันที่ ' + fmtD(i.date)); }
          else if (i.date) warn = ' · วันที่ในแผนที่ (' + fmtD(i.date) + ') อยู่นอกสัปดาห์นี้ ไม่ได้เปลี่ยนวันที่';
          status.textContent = got.length ? '✅ อ่านจากแผนที่: ' + got.join(', ') + warn + ' — ตรวจทานก่อนบันทึก' : '⚠ อ่านข้อมูลจากภาพนี้ไม่ได้ กรอกเอง';
          if (legs[0] === L) syncReturn();
        } catch (e) { L.setting = false; status.textContent = '⚠ ' + ocrErr(e) + ' — กรอกเอง'; }
      };
      file.addEventListener('change', () => file.files[0] && L.setFile(file.files[0]));
      const rm = el('button', { type: 'button', class: 'lnk danger', onclick: () => { legs.splice(legs.indexOf(L), 1); renderLegs(); } }, [ic('x', 'sm'), 'เอาช่องนี้ออก']);
      const pull = async () => {
        const o = f.o.value.trim(), d = f.d.value.trim(); if (!o || !d) return toast('เลือกต้นทางและปลายทางก่อน', true);
        const r = await resolveRouteImg(o, d); if (!r) return toast(await whyNoMap(o, d), true);
        L.img = r.img; showPrev(); status.textContent = r.source === 'library' ? `ดึงรูปแผนที่เก่า (${fmtD(r.entry.date)}) แล้ว` : 'ดึงรูปแผนที่เดิมของเส้นทางนี้แล้ว'; if (L.editTrip) status.textContent += ' — กด "บันทึกการแก้ไข" เพื่อใช้';
      };
      L.pull = pull;
      const pickLib = () => libPicker(async e => {                                  // เลือกรูปจากคลัง map-library เอง → จำไว้ว่า ต้นทาง→ปลายทางนี้ ใช้รูปนี้ (ครั้งหน้าขึ้นเอง)
        try {
          const b = await fetchBlob('map-library/' + encodeURIComponent(e.file)); L.img = Object.assign(await compress(b), { src: 'user' }); showPrev();
          if (!f.o.value.trim() && !f.d.value.trim()) { L.setting = true; f.o.value = e.origin; f.d.value = e.dest; L.setting = false; L.touched = true; }
          const o = f.o.value.trim(), d = f.d.value.trim();
          if (o && d) { await rememberRoute(o, d, f.km.value, 0, L.img); await saveSettings(); status.textContent = `เลือกรูปจากคลัง (${fmtD(e.date)}) แล้ว และจำไว้: ${o} → ${d} จะใช้รูปนี้ครั้งหน้า`; }
          else status.textContent = 'เลือกรูปจากคลังแล้ว — เลือกต้นทาง/ปลายทางแล้วกดบันทึกเพื่อจำรูปนี้';
          if (L.editTrip) status.textContent += ' — กด "บันทึกการแก้ไข" เพื่อใช้';
        } catch (err) { toast('โหลดรูปไม่ได้: ' + err.message, true); }
      });
      L.card = el('div', { class: 'leg' }, el('div', { class: 'm-top' }, el('span', { class: 'legtitle' }, title, nav), rm),
        !L.editTrip && el('div', { class: 'row' }, el('button', { type: 'button', class: 'btn primary', onclick: () => file.click() }, [ic('map'), 'เริ่มจากแผนที่ Google']), el('button', { type: 'button', class: 'btn', onclick: pull }, ic('download'), 'ดึงรูปเก่า'), el('button', { type: 'button', class: 'btn', onclick: pickLib }, ic('map'), 'เลือกจากคลัง'), el('span', { class: 'muted small' }, 'แนบภาพ → อ่านต้นทาง ปลายทาง กม. วันที่ อัตโนมัติ · หรือเลือกชื่อแล้วรูปขึ้นเอง')),
        L.editTrip && el('div', { class: 'row' }, el('button', { type: 'button', class: 'btn', onclick: () => file.click() }, [ic('map'), 'เปลี่ยนรูปแผนที่']), el('button', { type: 'button', class: 'btn', onclick: pull }, ic('download'), 'ดึงรูปเก่า'), el('button', { type: 'button', class: 'btn', onclick: pickLib }, ic('map'), 'เลือกจากคลัง')),
        status, el('div', { class: 'lbl' }, 'ต้นทาง (Origin)', cOrigin), el('div', { class: 'lbl' }, 'ปลายทาง (Destination)', cDest),
        el('label', {}, 'ระยะทาง (km)', f.km), el('div', { class: 'row small' }, el('button', { type: 'button', class: 'btn', onclick: saveKm }, ic('check', 'sm'), 'บันทึกระยะทางไว้ใช้คราวหน้า'), kmHint), preview, file);
      L.refresh = (n, total) => { nav.hidden = n > 1 && !L.editTrip; const k = existing() + n; title.textContent = L.editTrip ? 'แก้ไขเที่ยว' : `เที่ยวที่ ${k} / รูปแผนที่ที่ ${k}`; rm.hidden = !!L.editTrip || n <= 2 && total <= 2 && false || (n <= 1); };
      showPrev();
      if (L.editTrip && !curImg()) resolveRouteImg(L.editTrip.origin, L.editTrip.dest).then(r => { if (r && L.img === undefined) { L.img = r.img; showPrev(); status.textContent = 'พบรูปแผนที่เก่าของเส้นทางนี้ — กด "บันทึกการแก้ไข" เพื่อใช้'; } else if (!r) whyNoMap(L.editTrip.origin, L.editTrip.dest).then(w => { status.textContent = 'ยังไม่มีรูป: ' + w; }); });
      return L;
    }
    function syncReturn() {                                                      // ช่อง 2 = ขากลับของช่อง 1 (ถ้ายังไม่แก้เอง)
      const a = legs[0], b = legs[1]; if (!a || !b || b.touched || b.editTrip) return;
      b.set(a.f.d.value.trim(), a.f.o.value.trim());
    }
    function updDay() {                                                              // นับเฉพาะช่องที่กรอกต้นทาง+ปลายทางแล้ว (ช่องว่างไม่นับเป็นเที่ยวที่จะเพิ่ม) ให้ตรงกับรายการด้านขวา
      const ex = existing(), n = legs.length, add = edit ? 1 : legs.filter(l => l.valid()).length;
      dayInfo.textContent = `วันนี้บันทึกแล้ว ${ex} เที่ยว · กำลังเพิ่ม ${edit ? 0 : add} เที่ยว (รวม ${ex + add}/${MAX_DAY})` + (ex + add > MAX_DAY ? ' — เกินที่กำหนด ลดช่องหรือเลือกวันอื่น' : '');
      dayInfo.className = 'small ' + (ex + add > MAX_DAY ? 'warn' : 'muted');
      if (edit) { const tot = ex + 1, r = MAX_DAY - tot; addBtn.hidden = false; addBtn.disabled = r <= 0; addBtn.replaceChildren(r > 0 ? ic('plus') : '', r > 0 ? `เพิ่มเที่ยวใหม่ของวันนี้ (มี ${tot}/${MAX_DAY})` : `ครบ ${MAX_DAY} เที่ยวต่อวันแล้ว`); return; }
      addBtn.hidden = false; const room = MAX_DAY - ex - n;
      addBtn.disabled = room <= 0; addBtn.replaceChildren(room > 0 ? ic('plus') : '', room > 0 ? `เพิ่มเที่ยว/รูปที่ ${ex + n + 1} (สูงสุด ${MAX_DAY} ต่อวัน)` : `ครบ ${MAX_DAY} เที่ยวต่อวันแล้ว`);
    }
    legBox.addEventListener('input', () => updDay()); legBox.addEventListener('change', () => setTimeout(updDay, 0));
    function renderLegs() { legBox.replaceChildren(...legs.map(l => l.card)); legs.forEach((l, i) => l.refresh(i + 1, legs.length)); updDay(); }
    function addLeg(init) { const L = makeLeg(init); legs.push(L); if (legs.length === 2 && !edit && !init.copied) { const a = legs[0]; L.set(a.f.d.value.trim(), a.f.o.value.trim()); } renderLegs(); return L; }

    let prevDay = addDays(date.value, -1); while (prevDay >= p.start && (p.skip || {})[prevDay]) prevDay = addDays(prevDay, -1);   // วันต่อวันเท่านั้น: วันก่อนหน้าจริง (ข้ามวันหยุด/ลา)
    if (prevDay < p.start) prevDay = null;
    const skipCopy = S.skipCopy; S.skipCopy = false;
    const prevTrips = !edit && !skipCopy && copyOn() && prevDay && !existing() ? S.trips.filter(t => t.date === prevDay).sort((a, b) => (a.order || 0) - (b.order || 0)) : [];
    if (prevTrips.length) {                                                          // ติ๊กคัดลอก: เติมเที่ยวของวันก่อนหน้าให้ (ระยะทาง/รูปขึ้นเองจากเส้นทาง)
      const room = Math.max(1, MAX_DAY - existing());
      prevTrips.slice(0, room).forEach(t => { const L = addLeg({ copied: true }); L.set(t.origin, t.dest); });
      toast(`คัดลอกสถานที่ของ ${fmtD(prevDay)} มา ${Math.min(prevTrips.length, room)} เที่ยว — ตรวจแล้วกดบันทึก`);
    } else if (edit) addLeg(edit);
    else {
      const slots = Math.max(1, Math.min(2 - existing(), MAX_DAY - existing()));   // ค่าเริ่มต้นให้รวมวันละ 2 เที่ยว (วันที่มีเที่ยวแล้ว เหลือช่องว่างแค่ที่ขาด; ต้องการเพิ่มกด ＋)
      const dayLast = list.filter(t => t.date === date.value).sort((a, b) => (a.order || 0) - (b.order || 0)).pop();
      if (dayLast) addLeg({ origin: dayLast.dest });                              // วันที่มีเที่ยวแล้ว: เที่ยวใหม่ต่อจากเที่ยวสุดท้าย (ต้นทาง = ปลายทางเดิม ปลายทางให้เลือกเอง)
      else addLeg(skipCopy || existing() >= 2 ? {} : { origin: base ? base.dest : '', dest: base ? base.origin : '' });   // หลังลบ หรือวันที่มี 2 เที่ยวแล้ว: ช่องว่างจริง ไม่เสนอเที่ยวกลับจากเที่ยวสุดท้าย (ไม่งั้นดูเหมือนเที่ยวที่ลบกลับมา)
      if (slots >= 2 && !dayLast) addLeg({});
    }
    date.addEventListener('change', () => { legs.forEach((l, i) => l.refresh(i + 1, legs.length)); updDay(); S.addDay = date.value; document.querySelectorAll('#v-trips .daychip').forEach(c => c.classList.toggle('on', c.dataset.d === date.value)); });
    updDay();
    window.onpaste = e => { const it = [...(e.clipboardData || {}).items || []].find(i => i.type.startsWith('image/')); if (!it || S.view !== 'trips') return; const t = active || legs.find(l => !l.hasImg()) || legs[0]; if (t) t.setFile(it.getAsFile()); };

    const save = async () => {
      if (!date.value) return toast('เลือกวันที่', true);
      const rows = legs.filter(l => l.valid());
      if (!rows.length && !edit && existing() > 0 && !legs.some(l => l.any())) {        // ฟอร์มว่าง แต่วันนี้มีเที่ยวบันทึกไว้แล้ว (ด้านขวา) = ไม่มีอะไรต้องเพิ่ม ไม่ใช่ข้อผิดพลาด
        S.addDay = advanceDay(p, date.value); S.pendingImg = undefined; toast(`วันนี้บันทึกไว้แล้ว ${existing()} เที่ยว — ไม่มีเที่ยวใหม่ที่ต้องเพิ่ม`); return rTrips();
      }
      if (!rows.length && !edit && !legs.some(l => l.any())) return toast('วันนี้ยังไม่มีเที่ยว และไม่ได้กรอกอะไร — ไม่มีอะไรให้บันทึก (ถ้าไม่ได้เดินทางให้ติ๊ก "ข้ามวัน" หรือเลือกวันถัดไปด้านบน)');   // ฟอร์มว่างเปล่า (เช่น ลบเที่ยวของวันออกหมดแล้ว) ไม่ใช่ข้อผิดพลาด
      if (!rows.length) return toast('กรอกต้นทางและปลายทางอย่างน้อย 1 เที่ยว', true);
      if (legs.some(l => !l.valid() && l.any())) return toast('มีช่องที่กรอกไม่ครบ (ต้องมีต้นทางและปลายทาง) — กรอกให้ครบหรือเอาช่องนั้นออก', true);
      if (existing() + rows.length > MAX_DAY) return toast(`1 วันบันทึกได้สูงสุด ${MAX_DAY} เที่ยว`, true);
      if (!edit && list.length + rows.length > CarMileXlsx.MAX_ROWS) return toast(`ฟอร์มรองรับ ${CarMileXlsx.MAX_ROWS} แถว — สร้างสัปดาห์ใหม่`, true);
      const t0 = Date.now();
      const trips = rows.map((l, k) => { const t = l.editTrip ? Object.assign({}, l.editTrip) : { id: uid(), periodId: p.id, order: t0 + k };
        return Object.assign(t, { date: date.value, origin: l.f.o.value.trim(), dest: l.f.d.value.trim(), km: Number(l.f.km.value) || 0, toll: 0, updatedAt: Date.now() }); });
      const ids = new Set(trips.map(t => t.id));
      const hit = verifyFuel(S.trips.filter(x => !ids.has(x.id)).concat(trips)).filter(i => i.ids.some(id => ids.has(id)));       // ตรวจน้ำมันกับระยะทางก่อนบันทึก
      if (hit.length && !confirm('⛽ ยอดน้ำมันไม่สัมพันธ์กับระยะทาง:\n\n' + hit.map(h => '• ' + h.text).join('\n') + '\n\nยืนยันบันทึกต่อหรือไม่?')) return;
      const { hi } = kmLimits(), afterKm = num(sumKm(list.filter(x => !ids.has(x.id)).concat(trips)));       // กฎระยะทาง: ไม่ให้ชีทเกินเกณฑ์สูงสุดโดยไม่ยืนยัน
      if (hi > 0 && afterKm > hi && !confirm(`📏 กฎระยะทางต่อชีท: บันทึกแล้วชีทนี้จะมีระยะรวม ${afterKm} km เกินเกณฑ์สูงสุด ${hi} km (เกิน ${num(afterKm - hi)} km)\n\nยืนยันบันทึกต่อหรือไม่?`)) return;
      const noImg = rows.filter(l => !l.hasImg()).length;
      if (noImg && !confirm(`🗺 ${noImg} เที่ยวยังไม่ได้แนบรูปแผนที่\nแต่ละเที่ยวควรมีรูปแผนที่ 1 รูป (จำนวนรูปเท่ากับจำนวนเที่ยว)\n\nบันทึกโดยยังไม่แนบรูปหรือไม่?`)) return;
      for (let k = 0; k < rows.length; k++) {
        const l = rows[k], t = trips[k];
        if (l.ocr) {                                                              // จำชื่อที่แก้ไว้ — ครั้งหน้าแผนที่ชื่อเดิมจะแปลงเป็นชื่อในฟอร์มให้เอง
          const al = S.settings.aliases = S.settings.aliases || {};
          [[l.ocr.origin, t.origin], [l.ocr.dest, t.dest]].forEach(([raw, v]) => { if (raw && normName(raw).length >= 3 && raw !== v) al[normName(raw)] = v; });
        }
        if (l.img === null) { await DB.del('imgs', t.id); t.imgSig = ''; t.mapSrc = null; }
        else if (l.img) { await DB.put('imgs', Object.assign({ id: t.id }, l.img)); t.imgSig = l.img.sig; t.mapSrc = mapSrcOf(l.img, routeKeyOf(t.origin, t.dest)); }
        await DB.put('trips', t);
        await rememberRoute(t.origin, t.dest, t.km, t.toll, l.img || null);
      }
      await saveSettings();
      await touch(p);
      S.editId = null; S.addNew = false; S.pendingImg = undefined; await load(); if (!edit) S.addDay = advanceDay(p, date.value); rTrips();
      toast(edit ? 'แก้ไขแล้ว' : `บันทึก ${rows.length} เที่ยวแล้ว`);
    };
    const del = () => deleteTrip(edit, p);                                         // ปุ่มลบซ้าย/ขวาใช้ฟังก์ชันเดียวกัน
    return el('div', { class: 'card' },
      el('h3', {}, edit ? 'แก้ไขรายการ' : 'เพิ่มรายการเดินทาง (ค่าเริ่มต้น 2 เที่ยว/รูป)'),
      dayPanel(p, list, edit ? edit.date : date.value, rTrips, !!edit),
      el('label', {}, 'วันที่', date), dayInfo, legBox, addBtn,
      el('div', { class: 'row' }, el('button', { type: 'button', class: 'btn primary', onclick: save }, edit ? 'บันทึกการแก้ไข' : 'บันทึกทั้งหมด'),
        edit && el('button', { type: 'button', class: 'btn', onclick: () => { S.editId = null; S.pendingImg = undefined; rTrips(); } }, 'ยกเลิก'), edit && el('button', { type: 'button', class: 'btn danger', onclick: del }, 'ลบ')));
  }

  function periodDialog(p) {
    const lastEnd = S.periods[0] ? S.periods[0].end : null;
    const start = el('input', { type: 'date', value: p ? p.start : (lastEnd ? addDays(lastEnd, 1) : iso(new Date())) });
    const end = el('input', { type: 'date', value: p ? p.end : addDays(start.value, 6) });
    start.addEventListener('change', () => { if (!p) end.value = addDays(start.value, 6); });
    return new Promise(res => {
      const dlg = el('dialog', {}, el('h3', {}, p ? 'แก้ช่วงวันที่' : 'สัปดาห์ใหม่'), el('label', {}, 'เริ่ม', start), el('label', {}, 'สิ้นสุด', end),
        el('div', { class: 'row' }, el('button', { class: 'btn primary', onclick: () => { if (end.value < start.value) return toast('วันสิ้นสุดต้องไม่ก่อนวันเริ่ม', true); dlg.close(); res({ start: start.value, end: end.value }); } }, 'ตกลง'), el('button', { class: 'btn', onclick: () => { dlg.close(); res(null); } }, 'ยกเลิก')));
      dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); dlg.showModal();
    });
  }
  async function newPeriod() { const r = await periodDialog(); if (!r) return; const no = Math.max(0, ...(await DB.all('periods')).map(p => p.no || 0)) + 1; const p = { id: uid(), start: r.start, end: r.end, no }; await touch(p); S.curId = p.id; await load(); rTrips(); }
  async function editPeriod(p) { const r = await periodDialog(p); if (!r) return; Object.assign(p, r); await touch(p); await load(); rTrips(); }
  async function delPeriod(p) { if (!confirm(`ลบสัปดาห์ ${CarMileXlsx.periodName(p)} พร้อมรายการทั้งหมด?`)) return; for (const t of tripsOf(p.id)) { await DB.del('trips', t.id); await DB.del('imgs', t.id); } await DB.put('periods', { id: p.id, deleted: true, updatedAt: Date.now() }); Sync.schedulePush(); await load(); rTrips(); }

  // ---------- manager: สถานที่ / เส้นทาง / ระยะทาง / รูป + วิเคราะห์ความถี่ ----------
  const MG = { tab: 'places', sort: 'freq-desc', q: '', type: '', vf: 'pending', vlimit: 20, df: '' };
  const SORTS = { 'freq-desc': 'ไปบ่อยสุด → น้อยสุด', 'freq-asc': 'ไปน้อยสุด → บ่อยสุด', recent: 'ใช้ล่าสุดก่อน', km: 'ระยะทางรวมมากสุด', name: 'ชื่อ ก-ฮ / A-Z' };
  function analyse() {
    const places = {}, routes = {}; const P = n => places[n] = places[n] || { name: n, to: 0, from: 0, km: 0, last: '' };
    (S.settings.places || []).forEach(n => P(n));
    S.trips.slice().sort((a, b) => a.date.localeCompare(b.date) || (a.order || 0) - (b.order || 0)).forEach(t => {
      const a = P(t.origin), b = P(t.dest); a.from++; b.to++; b.km += Number(t.km) || 0; a.last = b.last = t.date;
      const k = t.origin + '\u0001' + t.dest; const r = routes[k] = routes[k] || { origin: t.origin, dest: t.dest, n: 0, km: 0, last: '', kmSet: new Set() };
      r.n++; r.km += Number(t.km) || 0; r.last = t.date; r.kmSet.add(num(t.km)); r.toll = t.toll; r.latestKm = t.km; r.ids = (r.ids || []).concat(t.id);
      if (S.imgInfo[t.id]) r.img = S.imgInfo[t.id];
    });
    return { places: Object.values(places), routes: Object.values(routes) };
  }
  function sortRows(rows, cnt, kmOf, nameOf) {
    const s = MG.sort; const by = {
      'freq-desc': (a, b) => cnt(b) - cnt(a) || nameOf(a).localeCompare(nameOf(b)), 'freq-asc': (a, b) => cnt(a) - cnt(b) || nameOf(a).localeCompare(nameOf(b)),
      recent: (a, b) => (b.last || '').localeCompare(a.last || ''), km: (a, b) => kmOf(b) - kmOf(a), name: (a, b) => nameOf(a).localeCompare(nameOf(b)) };
    return rows.sort(by[s]);
  }
  async function updateTrips(pred, patch, img) {                 // แก้หลายรายการ (ทุกสัปดาห์) แล้วให้ซิงก์
    const hit = S.trips.filter(pred), pids = new Set();
    for (const t of hit) {
      Object.assign(t, patch, { updatedAt: Date.now() });
      if (img === null) { await DB.del('imgs', t.id); t.imgSig = ''; } else if (img) { await DB.put('imgs', Object.assign({ id: t.id }, img)); t.imgSig = img.sig; }
      await DB.put('trips', t); pids.add(t.periodId);
    }
    for (const id of pids) { const p = await DB.get('periods', id); if (p && !p.deleted) await touch(p); }
    await load(); return hit.length;
  }
  async function applyRename(old, nn) {                          // เปลี่ยน/รวมชื่อสถานที่ในทุกรายการ ทุกสัปดาห์ (ไม่มีหน้าต่างถาม)
    const pids = new Set();
    for (const t of S.trips) { let ch = false; if (t.origin === old) { t.origin = nn; ch = true; } if (t.dest === old) { t.dest = nn; ch = true; } if (ch) { t.updatedAt = Date.now(); await DB.put('trips', t); pids.add(t.periodId); } }
    for (const id of pids) { const p = await DB.get('periods', id); if (p && !p.deleted) await touch(p); }
    const st = S.settings; st.places = [...new Set((st.places || []).map(x => x === old ? nn : x))];
    if (st.placeTypes && st.placeTypes[old]) { st.placeTypes[nn] = st.placeTypes[nn] || st.placeTypes[old]; delete st.placeTypes[old]; }
    if (st.placeProvince && st.placeProvince[old]) { st.placeProvince[nn] = st.placeProvince[nn] || st.placeProvince[old]; delete st.placeProvince[old]; }
    Object.keys(st.aliases || {}).forEach(k => { if (st.aliases[k] === old) st.aliases[k] = nn; });
    st.aliases = st.aliases || {}; st.aliases[normName(old)] = nn;     // ครั้งหน้าชื่อเดิมจากแผนที่/พิมพ์ จะแปลงเป็นชื่อที่เลือกให้เอง
  }
  async function renamePlace(old) {
    const nn = (prompt('เปลี่ยนชื่อสถานที่ (ใช้กับทุกรายการในทุกสัปดาห์)', old) || '').trim(); if (!nn || nn === old) return;
    const exists = placesList().includes(nn); const n = S.trips.filter(t => t.origin === old || t.dest === old).length;
    if (!confirm(exists ? `มีชื่อ "${nn}" อยู่แล้ว — รวมเป็นชื่อเดียว (${n} รายการ)?` : `เปลี่ยน "${old}" → "${nn}" ใน ${n} รายการ?`)) return;
    await applyRename(old, nn); await saveSettings(); await load(); rManage(); toast('เปลี่ยนชื่อแล้ว');
  }
  // ---- ตรวจชื่อซ้ำ: ชื่อที่ต่างกันแค่คำทั่วไป (Resort/Hotel/Co., Ltd./Thailand…) ตัวพิมพ์ หรือสะกดผิดเล็กน้อย ----
  const DUP_STOP = new Set(['co', 'ltd', 'limited', 'thailand', 'company', 'the', 'of', 'ir', 'hotel', 'resort', 'inn', 'residence', 'place', 'metal', 'metals', 'tech', 'mfg', 'corp', 'corporation']);
  const coreWords = n => { const w = String(n).toLowerCase().replace(/[^a-z0-9\u0e00-\u0e7f]+/g, ' ').split(' ').filter(Boolean); const k = w.filter(x => !DUP_STOP.has(x)); return k.length ? k : w; };
  const lev = (a, b) => { const d = Array.from({ length: a.length + 1 }, (_, i) => [i]); for (let j = 1; j <= b.length; j++) d[0][j] = j; for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); return d[a.length][b.length]; };
  const sameCore = (x, y) => {
    const a = coreWords(x), b = coreWords(y);
    if ([...a].sort().join(' ') === [...b].sort().join(' ')) return true;
    const ja = a.join(''), jb = b.join(''); if (ja.length < 5 || jb.length < 5) return false; const d = lev(ja, jb); return d <= 1 || (d <= 2 && ja.slice(0, 2) === jb.slice(0, 2));
  };
  function dupGroups(stats) {
    const names = stats.map(r => r.name), parent = names.map((_, i) => i), find = i => parent[i] === i ? i : (parent[i] = find(parent[i]));
    for (let i = 0; i < names.length; i++) for (let j = i + 1; j < names.length; j++) if (sameCore(names[i], names[j])) parent[find(j)] = find(i);
    const g = {}; names.forEach((n, i) => (g[find(i)] = g[find(i)] || []).push(stats[i]));
    const ignored = new Set(S.settings.dupIgnored || []);
    return Object.values(g).filter(m => m.length > 1).map(m => m.sort((a, b) => (b.to + b.from) - (a.to + a.from) || b.name.length - a.name.length))
      .filter(m => !ignored.has(m.map(x => x.name).sort().join('|')));
  }
  function dupCards(stats) {
    return dupGroups(stats).map(m => {
      const key = m.map(x => x.name).sort().join('|'), gname = 'dup_' + key.length + '_' + m[0].name.length;
      const radios = m.map((x, i) => el('label', { class: 'dupopt' }, el('input', { type: 'radio', name: gname, value: x.name, ...(i === 0 ? { checked: '' } : {}) }), ' ', withIcon(x.name), ' ', el('small', { class: 'muted' }, `ใช้ ${x.to + x.from} ครั้ง`)));
      return el('div', { class: 'card mrow' }, el('div', { class: 'm-top' }, el('b', {}, ic('merge'), ' ชื่ออาจซ้ำกัน — เลือกเป็นชื่อเดียว')),
        el('div', {}, radios),
        el('div', { class: 'row' },
          el('button', { class: 'btn primary', onclick: async e => {
            const pick = e.target.closest('.card').querySelector('input[type=radio]:checked'); if (!pick) return; const target = pick.value, others = m.map(x => x.name).filter(n => n !== target);
            const n = S.trips.filter(t => others.includes(t.origin) || others.includes(t.dest)).length;
            if (!confirm(`รวม ${others.map(o => '"' + o + '"').join(', ')} เป็น "${target}" (${n} รายการเดินทาง ในทุกสัปดาห์)?`)) return;
            for (const o of others) await applyRename(o, target);
            await saveSettings(); await load(); rManage(); toast(`รวมเป็น "${target}" แล้ว`);
          } }, '✔ รวมเป็นชื่อที่เลือก'),
          el('button', { class: 'btn', onclick: async () => { S.settings.dupIgnored = [...(S.settings.dupIgnored || []), key]; await saveSettings(); rManage(); } }, 'ไม่ใช่ชื่อซ้ำ (ข้าม)')));
    });
  }
  // ---------- น้ำมัน: บันทึกการเติม + เตือนใกล้ถึงรอบเติม (นับ km จากรายการเดินทางหลังเติมครั้งล่าสุด) ----------
  const isCut = t => (S.settings.fuel || []).some(f => f.afterTripId === t.id);
  const pos = t => t.date + '|' + String(t.order || 0).padStart(16, '0');                 // ตำแหน่งของเที่ยวในลำดับเวลา
  const fillB = f => { const t = f.afterTripId && S.trips.find(x => x.id === f.afterTripId); return t ? pos(t) : f.date + '|~'; };   // ตัดรอบหลังเที่ยวที่ผู้ใช้เลือก หรือหลังวันที่เติม
  const fuelList = () => (S.settings.fuel || []).slice().sort((a, b) => fillB(a).localeCompare(fillB(b)));
  const tripsBetween = (a, b) => S.trips.filter(t => (!a || pos(t) > fillB(a)) && (!b || pos(t) <= fillB(b)));
  const kmBetween = (a, b) => sumKm(tripsBetween(a, b));
  // รถบริษัท: เคลมตามจริง (ยอดเติม) ไม่คิด km ละบาท — ตรวจว่า "ยอดน้ำมัน" สัมพันธ์กับ "ระยะทางที่วิ่ง" จริง กันข้อมูลทำเผื่อ
  //  • ฿/km ของรอบที่ปิดแล้ว ต้องอยู่ในช่วงปกติ (ค่ากลางจากประวัติ หรือที่ตั้งเอง ± ความคลาดเคลื่อน)
  //  • รอบปัจจุบัน: วิ่งสะสมต้องไม่เกินระยะเต็มถัง (ไม่งั้นแปลว่ามีการเติมที่ไม่ได้บันทึก หรือระยะไม่ตรงจริง)
  function ppkInfo() {
    const L = fuelList(), pks = [];
    for (let i = 1; i < L.length; i++) { const km = kmBetween(L[i - 1], L[i]); if (km > 0) pks.push(L[i].amount / km); }
    const manual = Number(S.settings.ppk) || 0, tol = (S.settings.fuelTol == null ? 30 : Number(S.settings.fuelTol)) / 100;
    const s = pks.slice().sort((a, b) => a - b), mid = s.length ? (s.length % 2 ? s[(s.length - 1) / 2] : (s[s.length / 2 - 1] + s[s.length / 2]) / 2) : 0;
    const center = manual || (pks.length >= 3 ? mid : 0);
    return { center, lo: center * (1 - tol), hi: center * (1 + tol), manual: !!manual, n: pks.length, tol: Math.round(tol * 100) };
  }
  function verifyFuel(trips) {
    const L = fuelList(); if (!L.length || S.settings.verifyFuel === false) return [];
    const inRange = (a, b) => trips.filter(t => (!a || pos(t) > fillB(a)) && (!b || pos(t) <= fillB(b)));
    const info = ppkInfo(), st = fuelStatus(), fullKnown = st && (st.manual || st.auto) ? st.full : 0, issues = [];
    for (let i = 1; i < L.length; i++) {
      const tr = inRange(L[i - 1], L[i]), km = sumKm(tr); if (!km || !info.center) continue;
      const pk = L[i].amount / km;
      if (pk > info.hi || pk < info.lo) issues.push({ kind: 'closed', ids: tr.map(t => t.id), text: `รอบน้ำมัน ${fmtD(L[i - 1].date)} → ${fmtD(L[i].date)}: เติม ${L[i].amount.toLocaleString()} ฿ / วิ่ง ${num(km)} km = ${pk.toFixed(2)} ฿/km ${pk > info.hi ? 'สูง' : 'ต่ำ'}กว่าช่วงปกติ ${info.lo.toFixed(2)}–${info.hi.toFixed(2)} ฿/km (ยอดน้ำมันไม่สัมพันธ์กับระยะทาง)` });
    }
    const last = L[L.length - 1], tr = inRange(last), km = sumKm(tr);
    if (fullKnown && km > fullKnown) issues.push({ kind: 'open', ids: tr.map(t => t.id), text: `รอบปัจจุบัน (หลังเติม ${fmtD(last.date)}): วิ่งสะสม ${num(km)} km เกินระยะเต็มถัง ~${fullKnown} km — น่าจะมีการเติมที่ยังไม่บันทึก หรือระยะทางไม่ตรงความจริง` });
    return issues;
  }
  const fuelBadge = (trips, issues) => { const ids = new Set(trips.map(t => t.id)), hit = issues.filter(i => i.ids.some(id => ids.has(id))); return hit.length ? el('em', { class: 'kmwarn' }, '⛽ น้ำมันไม่สัมพันธ์กับระยะทาง: ' + hit.map(h => h.text).join(' | ')) : null; };
  async function cutFuel(t) {                                                              // ปุ่ม ✂ ตัดรอบน้ำมันเอง หลังเที่ยวนี้
    const st = S.settings, ex = (st.fuel || []).find(f => f.afterTripId === t.id);
    if (ex) { if (!confirm('ยกเลิกการตัดรอบน้ำมันตรงนี้?')) return; st.fuel = st.fuel.filter(f => f.id !== ex.id); await saveSettings(); return rTrips(); }
    const v = prompt(`ตัดรอบน้ำมันหลังเที่ยว ${t.origin} → ${t.dest} (${fmtD(t.date)})\nยอดเติมน้ำมันรอบนี้ (฿):`, st.fuelAmount || 1400); if (v === null) return;
    const a = Math.round(Number(v)); if (!(a > 0)) return toast('กรอกยอดเงิน', true);
    st.fuel = (st.fuel || []).concat({ id: uid(), date: t.date, amount: a, liters: 0, dte: 0, afterTripId: t.id }); st.fuelAmount = a;
    await saveSettings(); rTrips(); toast('ตัดรอบน้ำมันแล้ว');
  }
  // รถบอก "ระยะที่วิ่งได้" (DTE) — ปกติเติมตอนเหลือ 80-100 km. แอปประมาณ DTE = ระยะเต็มถัง - km ที่วิ่งหลังเติม/ตัดรอบล่าสุด
  function fuelStatus() {
    const L = fuelList(); if (!L.length) return null;
    const fulls = []; for (let i = 1; i < L.length; i++) { const gap = kmBetween(L[i - 1], L[i]); if (gap > 0) fulls.push(gap + (Number(L[i].dte) || 90)); }   // ไม่ได้กรอก = ใช้ 90 (กลาง 80-100)
    const auto = fulls.length ? Math.round(fulls.reduce((s, x) => s + x, 0) / fulls.length) : 0;
    const manual = Number(S.settings.fuelFull) || 0, full = manual || auto || 500;
    const trig = S.settings.fuelTrig == null ? 100 : Number(S.settings.fuelTrig), warn = S.settings.fuelWarn == null ? 50 : Number(S.settings.fuelWarn);
    const last = L[L.length - 1], since = kmBetween(last), dte = full - since;
    return { last, since, full, auto, manual, n: fulls.length, dte, trig, level: dte <= trig ? 'due' : dte <= trig + warn ? 'soon' : null };
  }
  function fuelAlert() {
    const s = fuelStatus(); if (!s || !s.level) return null;
    const cost = (S.settings.fuelAmount || 1400).toLocaleString();
    return el('div', { class: 'alert ' + (s.level === 'due' ? 'high' : 'low'), role: 'alert' },
      el('b', {}, ic('fuel'), s.level === 'due' ? 'ถึงเวลาเติมน้ำมัน' : 'ใกล้ถึงเวลาเติมน้ำมัน'),
      el('div', {}, `รถน่าจะเหลือวิ่งได้ ~${Math.max(0, num(s.dte))} km (ปกติเติมตอนเหลือ 80–100 km) · วิ่งมา ${num(s.since)} km หลังเติม ${fmtD(s.last.date)} · เติมครั้งละประมาณ ${cost} ฿`),
      el('button', { class: 'lnk', onclick: () => { MG.tab = 'fuel'; show('manage'); } }, 'บันทึกการเติมน้ำมัน'));
  }
  function rFuel(root) {
    const st = S.settings, stat = fuelStatus();
    const date = el('input', { type: 'date', value: iso(new Date()) }), amt = el('input', { type: 'number', inputmode: 'numeric', step: '50', min: '0', value: st.fuelAmount || 1400 }), dteIn = el('input', { type: 'number', inputmode: 'numeric', min: '0', placeholder: '80–100' }), lit = el('input', { type: 'number', inputmode: 'decimal', step: '0.1', min: '0', placeholder: 'ไม่บังคับ' });
    const recent = S.trips.slice().sort((a, b) => pos(b).localeCompare(pos(a))).slice(0, 40);
    const cut = el('select', { onchange: e => { const t = S.trips.find(x => x.id === e.target.value); if (t) date.value = t.date; } }, el('option', { value: '' }, 'ตามวันที่เติม (นับเที่ยวหลังวันนี้เป็นรอบใหม่)'), recent.map(t => el('option', { value: t.id }, `${fmtD(t.date)} · ${t.origin} → ${t.dest}`)));
    root.append(el('div', { class: 'card' }, el('h3', {}, ic('fuel'), ' บันทึกการเติม / ตัดรอบน้ำมัน'),
      el('div', { class: 'two' }, el('label', {}, 'วันที่เติม', date), el('label', {}, 'ยอดเงินตามใบเสร็จ (฿)', amt)),
      el('label', {}, '✂ ตัดรอบหลังเที่ยว (เลือกเองได้ ไม่บังคับ)', cut),
      el('div', { class: 'two' }, el('label', {}, 'รถบอกเหลือวิ่งได้ (km) ก่อนเติม', dteIn), el('label', {}, 'จำนวนลิตร', lit)),
      el('p', { class: 'muted small' }, 'ถ้าเติมวันเดียวกับที่มีหลายเที่ยว เลือก "ตัดรอบหลังเที่ยว" เพื่อบอกว่าเที่ยวไหนคือเที่ยวสุดท้ายของรอบเดิม (กด ✂ ที่รายการเที่ยวในหน้าบันทึกก็ได้) · ช่อง "รถบอกเหลือ" ไม่กรอก = ใช้ 90 km'),
      el('button', { class: 'btn primary wide', onclick: async () => {
        const a = Number(amt.value); if (!date.value || !(a > 0)) return toast('กรอกวันที่และยอดเงิน', true);
        st.fuel = (st.fuel || []).concat({ id: uid(), date: date.value, amount: Math.round(a), liters: Number(lit.value) || 0, dte: Number(dteIn.value) || 0, afterTripId: cut.value || '' }); st.fuelAmount = Math.round(a);
        await saveSettings(); rManage(); toast('บันทึกแล้ว — เริ่มนับรอบใหม่ (ถือว่าเติมเต็มถัง)');
      } }, 'บันทึกการเติม / ตัดรอบ')));
    if (stat) {
      const pct = Math.max(0, Math.min(100, Math.round(stat.dte / stat.full * 100)));
      root.append(el('div', { class: 'card' }, el('h3', {}, 'ระยะที่รถน่าจะวิ่งได้ตอนนี้ (ประมาณ)'),
        el('div', { class: 'bar' }, el('i', { style: `width:${pct}%;${stat.level === 'due' ? 'background:var(--bad)' : stat.level ? 'background:var(--warn)' : ''}` })),
        el('div', {}, el('b', {}, `~${Math.max(0, num(stat.dte))} km`), ` จากเต็มถัง ~${stat.full} km · วิ่งแล้ว ${num(stat.since)} km ตั้งแต่เติม ${fmtD(stat.last.date)}`),
        el('div', { class: stat.level ? 'warn' : 'muted small' }, stat.dte <= stat.trig ? `ถึงช่วงเติมแล้ว (เหลือ ≤ ${stat.trig} km)` : `อีกประมาณ ${num(stat.dte - stat.trig)} km จะถึงช่วงเติม (เหลือ ${stat.trig} km)`),
        el('div', { class: 'muted small' }, stat.manual ? 'ระยะเต็มถังตั้งเอง' : stat.n ? `ระยะเต็มถังเฉลี่ยจากประวัติ ${stat.n} รอบ` : 'ยังไม่มีประวัติพอ ใช้ค่าตั้งต้น 500 km — บันทึกการเติมอีกครั้งเพื่อให้แอปเรียนรู้')));
    } else root.append(el('p', { class: 'muted pad' }, 'ยังไม่มีบันทึก — บันทึกการเติมครั้งแรก แล้วแอปจะประมาณระยะที่วิ่งได้จากรายการเดินทางหลังจุดนั้น'));
    // รถบริษัท เคลมตามจริง: เทียบยอดเติมกับระยะทางที่วิ่งในแต่ละรอบ (฿/km)
    const info = ppkInfo(), all = fuelList();
    const rows = all.map((f, i) => { const prev = i ? all[i - 1] : null, tr = prev ? tripsBetween(prev, f) : [], km = sumKm(tr); const pk = km > 0 ? f.amount / km : 0; return { f, prev, km, pk, valid: !!prev && km > 0, out: !!info.center && km > 0 && !!prev && (pk > info.hi || pk < info.lo) }; });
    const ok = rows.filter(r => r.valid), tf = ok.reduce((s, r) => s + r.f.amount, 0), tk = ok.reduce((s, r) => s + r.km, 0);
    if (ok.length) root.append(el('div', { class: 'card' }, el('h3', {}, 'ยอดเติมน้ำมัน เทียบ ระยะทาง (เคลมตามจริง)'),
      el('div', { class: 'sum' }, el('div', {}, el('small', {}, `ยอดเติมรวม (${ok.length} รอบ)`), el('b', {}, tf.toLocaleString() + ' ฿')), el('div', {}, el('small', {}, 'ระยะทางรวม'), el('b', {}, num(tk) + ' km')), el('div', {}, el('small', {}, 'เฉลี่ย'), el('b', {}, (tk ? tf / tk : 0).toFixed(2) + ' ฿/km'))),
      el('div', { class: rows.some(r => r.out) ? 'warn small' : 'muted small' }, info.center ? `ช่วงปกติ ${info.lo.toFixed(2)}–${info.hi.toFixed(2)} ฿/km (${info.manual ? 'ตั้งเอง' : 'ค่ากลางจากประวัติ ' + info.n + ' รอบ'} ±${info.tol}%)` + (rows.some(r => r.out) ? ' — มีรอบที่อยู่นอกช่วง ตรวจสอบข้อมูล' : ' — ทุกรอบอยู่ในช่วง') : 'ยังไม่พอจะเทียบ: ต้องมีอย่างน้อย 3 รอบ หรือตั้ง ฿/km ปกติเอง (ด้านล่าง)')));
    const numIn = (k, def, ph) => el('input', { type: 'number', min: '0', step: 'any', inputmode: 'decimal', placeholder: ph || '', value: st[k] == null ? def : st[k], onchange: e => { st[k] = e.target.value === '' ? (def === '' ? 0 : def) : Math.max(0, Number(e.target.value)); saveSettings().then(rManage); } });
    root.append(el('div', { class: 'card' }, el('h3', {}, 'ตั้งค่าเตือน / ตรวจสอบ'),
      el('div', { class: 'two' }, el('label', {}, 'เตือนเมื่อเหลือวิ่งได้ ≤ (km)', numIn('fuelTrig', 100)), el('label', {}, 'เตือนล่วงหน้า (km)', numIn('fuelWarn', 50))),
      el('label', {}, 'ระยะเต็มถัง (km) — ว่าง = คำนวณจากประวัติ', numIn('fuelFull', '', 'อัตโนมัติ')),
      el('div', { class: 'two' }, el('label', {}, 'ค่าน้ำมันปกติ (฿/km) — ว่าง = จากประวัติ', numIn('ppk', '', 'อัตโนมัติ')), el('label', {}, 'ยอมคลาดเคลื่อน ± (%)', numIn('fuelTol', 30))),
      el('label', { class: 'chk' }, el('input', { type: 'checkbox', ...(st.verifyFuel === false ? {} : { checked: '' }), onchange: e => { st.verifyFuel = e.target.checked; saveSettings(); } }), ' ตรวจสอบยอดน้ำมันกับระยะทาง (ตอนเพิ่มเที่ยว และตอน Export) — ผิดปกติแล้วต้องกดยืนยันข้าม'),
      el('p', { class: 'muted small' }, 'รถบริษัทเคลมตามจริง: แอปตรวจว่ายอดเติมสัมพันธ์กับระยะทางที่วิ่งในรอบนั้น และไม่วิ่งเกินระยะเต็มถังโดยไม่มีการเติม — กันข้อมูลทำเผื่อหรือไม่ตรงความจริง')));
    rows.slice().reverse().forEach(r => {
      const f = r.f, cutT = f.afterTripId && S.trips.find(x => x.id === f.afterTripId);
      root.append(el('div', { class: 'card mrow' }, el('div', { class: 'm-top' }, el('b', {}, fmtD(f.date)), el('b', {}, f.amount.toLocaleString() + ' ฿')),
        r.prev ? el('div', { class: r.out ? 'warn small' : 'small' }, `${r.out ? '⚠ ' : ''}วิ่ง ${num(r.km)} km จากรอบก่อน` + (r.km ? ` · ${r.pk.toFixed(2)} ฿/km` : '') + (r.out ? ' (นอกช่วงปกติ)' : '') + (f.dte ? ` · รถบอกเหลือ ${f.dte} km` : '') + (f.liters ? ` · ${f.liters} ลิตร` : '')) : el('div', { class: 'muted small' }, 'เติม/ตัดรอบครั้งแรกที่บันทึก (เริ่มนับจากตรงนี้)'),
        r.prev && r.km > 0 && kmCheck(r.km) ? el('div', { class: 'warn small' }, '📏 ระยะรอบบิลนี้ ' + kmCheck(r.km).msg.replace('ระยะทางรวม ', '') + ' — ตัดรอบบิลให้อยู่ในเกณฑ์') : null,
        cutT ? el('div', { class: 'muted small' }, `✂ ตัดรอบหลังเที่ยว: ${fmtD(cutT.date)} ${cutT.origin} → ${cutT.dest}`) : null,
        el('button', { class: 'lnk danger', onclick: async () => { if (!confirm('ลบรายการนี้?')) return; st.fuel = (st.fuel || []).filter(x => x.id !== f.id); await saveSettings(); rManage(); } }, 'ลบ')));
    });
  }
  function rManage() {
    const root = $('#v-manage'); root.replaceChildren();
    const A = analyse(); const q = normName(MG.q);
    const seg = el('div', { class: 'seg' }, [['places', 'pin', 'สถานที่'], ['routes', 'route', 'เส้นทาง'], ['dist', 'ruler', 'ระยะทาง'], ['verify', 'check', 'ตรวจแผนที่'], ['fuel', 'fuel', 'น้ำมัน']].map(([k, i, l]) => el('button', { class: MG.tab === k ? 'on' : '', onclick: () => { MG.tab = k; rManage(); } }, ic(i, 'sm'), l)));
    const sort = el('select', { onchange: e => { MG.sort = e.target.value; rManage(); } }, Object.entries(SORTS).map(([k, l]) => el('option', { value: k, ...(MG.sort === k ? { selected: '' } : {}) }, l)));
    const search = el('input', { type: 'search', placeholder: 'ค้นหา…', value: MG.q, oninput: e => { MG.q = e.target.value; clearTimeout(rManage.t); rManage.t = setTimeout(() => { rManage(); const i = $('#v-manage input[type=search]'); i.focus(); i.setSelectionRange(i.value.length, i.value.length); }, 250); } });
    if (MG.tab === 'fuel') { root.append(seg); return rFuel(root); }
    if (MG.tab === 'verify') { root.append(seg); return rVerify(root); }
    if (MG.tab === 'dist') { root.append(seg); return rDist(root); }
    root.append(seg, el('div', { class: 'row' }, el('label', { class: 'grow' }, 'เรียงลำดับ', sort), el('label', { class: 'grow' }, 'ค้นหา', search)));
    const topP = A.places.slice().sort((a, b) => b.to - a.to)[0], topR = A.routes.slice().sort((a, b) => b.n - a.n)[0];
    root.append(el('div', { class: 'card small' }, `ทั้งหมด ${A.places.length} สถานที่ · ${A.routes.length} เส้นทาง · ${S.trips.length} เที่ยว`,
      topP && topP.to ? el('div', {}, `ไปบ่อยสุด: ${topP.name} (${topP.to} ครั้ง)`) : null, topR ? el('div', {}, `เส้นทางที่ใช้บ่อยสุด: ${topR.origin} → ${topR.dest} (${topR.n} ครั้ง, ${num(topR.km)} km รวม)`) : null));
    if (MG.tab === 'places') {
      const typeOk = r => !MG.type || (MG.type === 'none' ? !placeType(r.name) : placeType(r.name) === MG.type);
      const rows = sortRows(A.places.filter(r => (!q || normName(r.name).includes(q)) && typeOk(r)), r => r.to, r => r.km, r => r.name); const max = Math.max(1, ...rows.map(r => r.to));
      const cnt = t => A.places.filter(r => t === 'none' ? !placeType(r.name) : placeType(r.name) === t).length;
      root.append(el('div', { class: 'chips solo' }, [['', `ทั้งหมด (${A.places.length})`], ['hotel', `${TYPES.hotel} (${cnt('hotel')})`], ['factory', `${TYPES.factory} (${cnt('factory')})`], ['home', `${TYPES.home} (${cnt('home')})`], ['none', `ไม่ระบุ (${cnt('none')})`]].map(([t, l]) => el('button', { class: 'chip' + (MG.type === t ? ' on' : ''), onclick: () => { MG.type = t; rManage(); } }, l))));
      root.append(provList());
      root.append(el('div', { class: 'row' }, el('button', { class: 'btn', onclick: groupDialog }, ic('merge', 'sm'), 'จัดกลุ่มสถานที่ที่เป็นที่เดียวกัน…')));
      const add = el('input', { placeholder: 'เพิ่มชื่อสถานที่ใหม่' }), addType = el('select', {}, el('option', { value: '' }, 'ไม่ระบุประเภท'), el('option', { value: 'hotel' }, TYPES.hotel), el('option', { value: 'factory' }, TYPES.factory), el('option', { value: 'home' }, TYPES.home));
      root.append(el('div', { class: 'row' }, add, addType, el('button', { class: 'btn', onclick: async () => { const v = add.value.trim(); if (!v) return; S.settings.places = [...new Set([...(S.settings.places || []), v])]; if (addType.value) (S.settings.placeTypes = S.settings.placeTypes || {})[v] = addType.value; await saveSettings(); rManage(); } }, '+ เพิ่ม')));
      if (!MG.type && !q) { dupCards(A.places).forEach(c => root.append(c)); sameCards(A.places).forEach(c => root.append(c)); }      // การ์ดชื่อซ้ำแสดงเฉพาะตอนไม่ได้กรอง/ค้นหา
      rows.forEach(r => root.append(el('div', { class: 'card mrow' },
        el('div', { class: 'm-top' }, el('b', {}, placeLabel(r.name)), el('span', { class: 'muted small' }, r.last ? 'ล่าสุด ' + fmtD(r.last) : 'ยังไม่เคยใช้')),
        el('div', { class: 'row' }, ['hotel', 'factory', 'home'].map(t => el('label', { class: 'chk tick' }, el('input', { type: 'checkbox', ...(placeType(r.name) === t ? { checked: '' } : {}), onchange: async e => { const pt = S.settings.placeTypes = S.settings.placeTypes || {}; if (e.target.checked) pt[r.name] = t; else delete pt[r.name]; await saveSettings(); rManage(); } }), ' ' + TYPES[t]))),
        el('input', { list: 'provinces', placeholder: 'จังหวัด → แสดงเป็น “#จังหวัด” ต่อท้ายชื่อ', value: placeProv(r.name), onchange: async e => { const pv = S.settings.placeProvince = S.settings.placeProvince || {}; const v = e.target.value.trim().replace(/^#/, ''); if (v) pv[r.name] = v; else delete pv[r.name]; await saveSettings(); rManage(); } }),
        el('div', { class: 'bar' }, el('i', { style: `width:${Math.round(r.to / max * 100)}%` })),
        el('div', { class: 'muted small' }, `ไปถึง ${r.to} ครั้ง · ออกจากที่นี่ ${r.from} ครั้ง · ระยะรวมที่ไปถึง ${num(r.km)} km`),
        el('div', { class: 'row' }, el('button', { class: 'btn', onclick: () => renamePlace(r.name) }, '✏ เปลี่ยนชื่อ'), sameBtn(r.name), (r.to + r.from) === 0 ? el('button', { class: 'btn danger', onclick: async () => { if (!confirm('ลบ "' + r.name + '" ออกจากรายการ?')) return; S.settings.places = (S.settings.places || []).filter(x => x !== r.name); await saveSettings(); rManage(); } }, 'ลบ') : el('span', { class: 'muted small' }, 'ลบไม่ได้ — ยังถูกใช้ในรายการเดินทาง')))));
      if (!rows.length) root.append(el('p', { class: 'muted pad' }, 'ไม่พบสถานที่'));
    } else {
      root.append(el('div', { class: 'row' }, el('button', { class: 'btn', onclick: () => pullOldMaps(S.trips.filter(t => !S.imgInfo[t.id])) }, ic('download'), 'ดึงรูปแผนที่เก่าให้ทุกเที่ยวที่ยังไม่มีรูป'), el('span', { class: 'muted small' }, `คลังแผนที่เก่า ${(window.MAP_LIBRARY || []).length} เส้นทาง · ใช้เฉพาะเส้นทางที่ตรงชื่อ`)));
      const rows = sortRows(A.routes.filter(r => !q || normName(r.origin + r.dest).includes(q)), r => r.n, r => r.km, r => r.origin + r.dest); const max = Math.max(1, ...rows.map(r => r.n));
      rows.forEach(r => {
        const pred = t => t.origin === r.origin && t.dest === r.dest;
        const km = el('input', { type: 'number', step: '0.1', min: '0', inputmode: 'decimal', value: r.latestKm });
        const file = el('input', { type: 'file', accept: 'image/*', hidden: '' });
        file.addEventListener('change', async () => { if (!file.files[0]) return; try { const im = await compress(file.files[0]); if (!confirm(`ใช้รูปนี้กับทุกรายการของเส้นทางนี้ (${r.n} รายการ)?`)) return; await updateTrips(pred, {}, im); rManage(); toast('เปลี่ยนรูปแล้ว'); } catch (e) { toast('อ่านรูปไม่ได้', true); } });
        root.append(el('div', { class: 'card mrow' },
          el('div', { class: 'm-top' }, el('b', {}, `${r.origin} → ${r.dest}`), el('span', { class: 'muted small' }, 'ล่าสุด ' + fmtD(r.last))),
          el('div', { class: 'bar' }, el('i', { style: `width:${Math.round(r.n / max * 100)}%` })),
          el('div', { class: 'muted small' }, `ใช้ ${r.n} ครั้ง · ระยะรวม ${num(r.km)} km` + (r.kmSet.size > 1 ? ` · ระยะทางในรายการไม่เท่ากัน (${[...r.kmSet].join(', ')})` : '')),
          el('label', {}, 'ระยะทาง (km)', km),
          el('div', { class: 'row' }, r.img ? el('img', { class: 'thumb2', src: r.img.data, alt: 'map' }) : el('span', { class: 'muted small' }, 'ยังไม่มีรูปแผนที่'),
            el('button', { class: 'btn', onclick: () => file.click() }, '🗺 เปลี่ยนรูป'), r.img ? el('button', { class: 'btn danger', onclick: async () => { if (!confirm(`เอารูปออกจาก ${r.n} รายการ?`)) return; await updateTrips(pred, {}, null); rManage(); } }, 'เอารูปออก') : null, file),
          el('button', { class: 'btn primary wide', onclick: async () => { if (!confirm(`ปรับระยะทางของ ${r.n} รายการ (ทุกสัปดาห์) ให้เป็น ${Number(km.value) || 0} km ?`)) return; await updateTrips(pred, { km: Number(km.value) || 0 }); await rememberRoute(r.origin, r.dest, km.value, 0, null, true); await saveSettings(); rManage(); toast('ปรับแล้ว'); } }, `💾 ใช้กับทุกรายการของเส้นทางนี้ (${r.n})`)));
      });
      if (!rows.length) root.append(el('p', { class: 'muted pad' }, 'ไม่พบเส้นทาง'));
    }
  }

  // ---------- export ----------
  function plan(scopeAll) {
    const ps = (scopeAll ? S.periods.slice() : S.periods.filter(p => p.id === S.curId)).filter(p => tripsOf(p.id).length).sort((a, b) => a.start.localeCompare(b.start));
    return ps.map(p => { const trips = tripsOf(p.id); const imgBytes = trips.reduce((s, t) => s + Math.round(((S.imgInfo[t.id] || {}).bytes || 0) * 0.75), 0); return { id: p.id, start: p.start, end: p.end, no: p.no, trips, size: imgBytes + 40 * 1024 }; });
  }
  function rExport() {
    const root = $('#v-export'); root.replaceChildren();
    const all = localStorage.getItem('cm_scope') !== 'one';
    root.append(el('div', { class: 'card' }, el('h3', {}, 'ส่งออกเป็น .xlsx'),
      el('label', { class: 'chk' }, el('input', { type: 'checkbox', ...(all ? { checked: '' } : {}), onchange: e => { localStorage.setItem('cm_scope', e.target.checked ? 'all' : 'one'); rExport(); } }), ' รวมทุกสัปดาห์ในไฟล์เดียว (สะสม — เก่าสุดอยู่หน้าแรก)'),
      el('p', { class: 'muted small' }, 'ถ้าไฟล์เกิน 30 MB ระบบจะไม่ลบทีละแท็ป แต่ลบแท็ปที่เก่าที่สุดทีเดียวเป็นก้อน 5 แท็ป (1 แท็ป = ฟอร์ม + Map ของ 1 สัปดาห์) แล้วตรวจขนาดอีกครั้ง'),
      el('h4', {}, 'รูปแบบไฟล์'),
      el('div', { class: 'chips solo' }, [['B', 'Type B · ฟอร์มต้นฉบับ'], ['A', 'Type A · แบบเดิม']].map(([v, l]) => el('button', { class: 'chip' + (xType() === v ? ' on' : ''), onclick: () => { localStorage.setItem('cm_xtype', v); rExport(); } }, l))),
      xType() === 'B' ? origFormRow() : null,
      xType() === 'B'
        ? el('p', { class: 'small' }, '📝 Type B — กรอกลงไฟล์ต้นฉบับของเจ้าของโดยตรง: รหัสล็อกชีตเดิม สูตร หมายเหตุ และการตั้งค่าพิมพ์คงเดิม กรอกเฉพาะช่องที่ต้นฉบับเปิดให้แก้ ช่องที่ล็อกไว้ (เช่น ชื่อ/ทะเบียนรถ) คงค่าตามไฟล์ · ไฟล์ที่แนบเก็บเฉพาะในเครื่องนี้ ต้องแนบครั้งเดียวต่อเครื่อง')
        : el('p', { class: 'muted small' }, 'Type A — แบบเดิมของแอป: ชีตไม่ล็อก ไม่มีสูตร AB43 สเกลพิมพ์ 96% / Map 80% (หน้า PDF จะต่างจากไฟล์ต้นฉบับ)')));
    const fIssues = verifyFuel(S.trips); const ps = plan(all); let total =ps.reduce((s, p) => s + p.size, 0), drop = 0;
    while (total > LIMIT * 0.95 && ps.length - drop > 5) { for (let k = 0; k < 5; k++) { total -= ps[drop].size; drop++; } }   // ตรงกับ doExport: ลบเป็นก้อน 5 แท็ป
    const box = el('div', { class: 'card' }, el('h3', {}, `แท็ปที่จะอยู่ในไฟล์ (${ps.length - drop})`));
    if (!ps.length) box.append(el('p', { class: 'muted' }, 'ยังไม่มีรายการเดินทาง'));
    ps.forEach((p, i) => box.append(el('div', { class: 'sheetrow' + (i < drop ? ' dropped' : '') }, el('label', { class: 'chk', title: 'ติ๊กเพื่อเลือกแท็ปสำหรับ Preview PDF' }, el('input', { type: 'checkbox', checked: '', onchange: e => { if (e.target.checked) sel.add(p.id); else sel.delete(p.id); } }), ' ', CarMileXlsx.periodName(p)), el('span', { class: 'muted' }, `Map ${p.no} · ${p.trips.length} แถว · ~${mb(p.size)}`), i < drop && el('em', {}, 'จะถูกลบ'), kmBadge(p.trips), mapBadge(p.trips), fuelBadge(p.trips, fIssues))));
    box.append(el('div', { class: 'sum' }, el('div', {}, el('small', {}, 'ขนาดโดยประมาณ'), el('b', {}, mb(total))), el('div', {}, el('small', {}, 'ลิมิต'), el('b', {}, '30 MB'))));
    const prog = el('p', { class: 'muted small', id: 'prog' }), sel = new Set(ps.map(p => p.id));   // แท็ปที่ติ๊กไว้สำหรับ Preview PDF
    box.append(el('button', { class: 'btn primary wide', ...(ps.length ? {} : { disabled: '' }), onclick: e => doExport(all, e.target, prog) }, '⬇ Export .xlsx'), el('button', { class: 'btn wide', ...(ps.length ? {} : { disabled: '' }), onclick: () => sel.size ? previewPdf(all, false, sel) : toast('ติ๊กเลือกแท็ปที่ต้องการดูก่อน', true) }, ic('zoom'), 'Preview PDF แท็ปที่เลือก (ติ๊กที่รายการด้านบน · พิมพ์/บันทึกเป็น PDF)'), el('button', { class: 'btn wide', ...(ps.length ? {} : { disabled: '' }), onclick: () => previewPdf(all, true) }, ic('download'), 'Export PDF แท็ปล่าสุด (ฟอร์ม + Map)'), prog);
    root.append(box);
    if (!S.settings.name) root.append(el('p', { class: 'warn' }, '⚠ ยังไม่ได้ตั้งชื่อผู้ขอ/เลขทะเบียน — ไปที่แท็บตั้งค่า'));
  }

  const xType = () => localStorage.getItem('cm_xtype') === 'A' ? 'A' : 'B';      // Type B = ฟอร์มต้นฉบับ (ค่าเริ่มต้น), Type A = แบบเดิมของแอป
  const DROP_BLOCK = 5, canDrop = ps => ps.length > DROP_BLOCK;      // ไม่ลบทีละแท็ป: เมื่อไฟล์เกิน 30 MB ลบเก่าสุดทีเดียวเป็นก้อน 5 แท็ป (1 แท็ป = ฟอร์ม + Map ของ 1 สัปดาห์) และต้องเหลือแท็ปอย่างน้อย 1
  const origForm = () => DB.get('meta', 'origform');                              // ไฟล์ต้นฉบับของเจ้าของ เก็บเฉพาะในเครื่องนี้ ไม่ซิงก์ ไม่ขึ้นเว็บ
  function origFormRow() {
    const info = el('span', { class: 'small muted' }, '⏳'), inp = el('input', { type: 'file', accept: '.xlsx', hidden: '' });
    inp.addEventListener('change', async () => {
      const f = inp.files[0]; if (!f) return;
      try { const bytes = new Uint8Array(await f.arrayBuffer()); await CarMileXlsxOriginal.check(bytes); await DB.put('meta', { key: 'origform', name: f.name, bytes }); toast('แนบไฟล์ต้นฉบับแล้ว'); rExport(); }
      catch (e) { toast(e.message || String(e), true); }
    });
    origForm().then(r => { info.textContent = r ? `ใช้ไฟล์: ${r.name}` : '⚠ ยังไม่ได้แนบไฟล์ต้นฉบับ — แนบก่อน Export Type B'; info.className = 'small ' + (r ? 'muted' : 'warn'); });
    return el('div', { class: 'row' }, el('button', { class: 'btn', onclick: () => inp.click() }, '📎 แนบ/เปลี่ยนไฟล์ต้นฉบับ (.xlsx)'), info, inp);
  }
  async function doExport(all, btn, prog) {
    const orig = xType() === 'B' ? await origForm() : null;
    if (xType() === 'B' && !orig) return toast('แนบไฟล์ต้นฉบับของเจ้าของก่อน (ปุ่ม 📎 ด้านบน)', true);
    btn.disabled = true;
    try {
      let ps = plan(all); const dropped = [];
      let total = ps.reduce((s, p) => s + p.size, 0);
      while (total > LIMIT * 0.95 && canDrop(ps)) { for (let k = 0; k < DROP_BLOCK; k++) { total -= ps[0].size; dropped.push(CarMileXlsx.periodName(ps[0])); ps.shift(); } }
      const bad = ps.filter(p => kmWarnOf(p.trips));
      if (bad.length && !confirm(`มี ${bad.length} ชีทที่ระยะทางรวมผิดเกณฑ์:\n` + bad.slice(0, 8).map(p => `• ${CarMileXlsx.periodName(p)}: ${kmWarnOf(p.trips).msg}`).join('\n') + (bad.length > 8 ? `\n…และอีก ${bad.length - 8} ชีท` : '') + '\n\nExport ต่อหรือไม่?')) { prog.textContent = 'ยกเลิกการ Export — ตรวจสอบระยะทางก่อน'; btn.disabled = false; return; }
      const fIss = verifyFuel(S.trips), ids = new Set(ps.flatMap(p => p.trips.map(t => t.id))), fHit = fIss.filter(i => i.ids.some(id => ids.has(id)));
      if (fHit.length && !confirm('⛽ ยอดน้ำมันไม่สัมพันธ์กับระยะทาง (ตรวจสอบก่อนส่งออก):\n\n' + fHit.slice(0, 8).map(h => '• ' + h.text).join('\n') + (fHit.length > 8 ? `\n…และอีก ${fHit.length - 8} รายการ` : '') + '\n\nExport ต่อหรือไม่?')) { prog.textContent = 'ยกเลิกการ Export — น้ำมันไม่สัมพันธ์กับระยะทาง ตรวจสอบข้อมูลก่อน'; btn.disabled = false; return; }
      const noMap = ps.flatMap(p => p.trips.filter(t => !S.imgInfo[t.id]).map(t => ({ p, t })));
      if (noMap.length && !confirm(`🗺 มี ${noMap.length} เที่ยวที่ยังไม่มีรูปแผนที่ (จำนวนรูปต้องเท่ากับจำนวนเที่ยว):\n` + noMap.slice(0, 8).map(x => `• ${CarMileXlsx.periodName(x.p)} · ${fmtD(x.t.date)} ${x.t.origin} → ${x.t.dest}`).join('\n') + (noMap.length > 8 ? `\n…และอีก ${noMap.length - 8} เที่ยว` : '') + '\n\nเที่ยวเหล่านี้จะเป็นกรอบ "NO MAP IMAGE" ในไฟล์ Export ต่อหรือไม่?')) { prog.textContent = 'ยกเลิกการ Export — ยังขาดรูปแผนที่'; btn.disabled = false; return; }
      const imgs = {}; for (const p of ps) for (const t of p.trips) if (S.imgInfo[t.id]) imgs[t.id] = S.imgInfo[t.id];
      ps = ps.map(p => Object.assign({}, p, { trips: p.trips.map(t => Object.assign({}, t, { origin: xlName(t.origin), dest: xlName(t.dest), toll: 0 })) }));   // "ชื่อ #จังหวัด" ในไฟล์ Excel
      let buf;
      for (;;) {
        prog.textContent = `กำลังสร้างไฟล์… ${ps.length} แท็ป`; await new Promise(r => setTimeout(r, 30));
        buf = xType() === 'B'
          ? await CarMileXlsxOriginal.build({ templateBytes: orig.bytes, periods: ps, imgs, settings: S.settings, appDate: iso(new Date()), periodName: CarMileXlsx.periodName, phImgs: CarMileXlsx.PH_IMG })
          : await CarMileXlsx.build({ templateB64: window.TEMPLATE_B64, periods: ps, imgs, settings: S.settings, appDate: iso(new Date()) });
        if (buf.byteLength <= LIMIT || !canDrop(ps)) break;
        for (let k = 0; k < DROP_BLOCK; k++) { dropped.push(CarMileXlsx.periodName(ps[0])); ps.shift(); }
      }
      if (buf.byteLength > LIMIT) toast(`มี ${ps.length} แท็ป (ลบเป็นก้อนละ ${DROP_BLOCK} แท็ป และต้องเหลืออย่างน้อย 1 แท็ป จึงยังไม่ลบ) แต่ไฟล์ยังเกิน 30 MB — ลดจำนวนรูปแผนที่ หรือ Export แยกเป็นช่วง`, true);
      const now = new Date(); const name = `Car Mile Form_${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}.xlsx`;
      const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const rec = { id: uid(), name, createdAt: now.getTime(), size: blob.size, sheets: ps.map(p => CarMileXlsx.periodName(p)), dropped, blob };
      await DB.put('exports', rec); Sync.schedulePush(); download(rec);
      prog.textContent = `เสร็จแล้ว: ${name} (${mb(blob.size)})` + (dropped.length ? ` · ลบแท็ปเก่า: ${dropped.join(', ')}` : '');
      await load(); toast('Export เสร็จแล้ว');
    } catch (e) { console.error(e); prog.textContent = 'ผิดพลาด: ' + e.message; toast('Export ไม่สำเร็จ', true); }
    btn.disabled = false;
  }
  async function download(rec) {                                                         // iPhone: เปิดแผ่นแชร์ (บันทึกลง Files / ส่งเข้า Excel) เพราะดาวน์โหลดตรงในไอคอน Home Screen มักไม่ทำงาน
    try { const f = new File([rec.blob], rec.name, { type: rec.blob.type }); if (/iPhone|iPad/.test(navigator.userAgent) && navigator.canShare && navigator.canShare({ files: [f] })) { await navigator.share({ files: [f] }); return; } } catch (e) { if (e && e.name === 'AbortError') return; }
    const a = el('a', { href: URL.createObjectURL(rec.blob), download: rec.name }); document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
  }

  // ---------- history ----------
  function rHistory() {
    const root = $('#v-history'); root.replaceChildren();
    root.append(el('h3', { class: 'pad' }, `รายการที่ Export แล้ว (${S.exports.length})`));
    if (!S.exports.length) root.append(el('div', { class: 'card empty' }, el('div', { class: 'empty-ic' }, ic('download')), el('b', {}, 'ยังไม่เคย Export'), el('p', {}, 'ไฟล์ที่ export แล้วจะอยู่ที่นี่ พร้อมวันที่และเวลา')));
    S.exports.forEach(x => root.append(el('div', { class: 'card hist' },
      el('div', { class: 'h-top' }, el('b', {}, fmtDT(x.createdAt)), el('span', { class: 'muted' }, mb(x.size))),
      el('div', { class: 'h-name' }, x.name),
      el('div', { class: 'muted small' }, `${x.sheets.length} แท็ป: ${x.sheets[0] || ''}${x.sheets.length > 1 ? ' … ' + x.sheets[x.sheets.length - 1] : ''}`),
      x.dropped && x.dropped.length ? el('div', { class: 'warn small' }, 'ลบแท็ปเก่าเพราะเกิน 30MB: ' + x.dropped.join(', ')) : null,
      el('div', { class: 'row' }, x.blob ? el('button', { class: 'btn', onclick: () => download(x) }, '⬇ ดาวน์โหลดอีกครั้ง') : el('span', { class: 'muted small' }, 'ไฟล์อยู่ในเครื่องอื่น'),
        el('button', { class: 'btn danger', onclick: async () => { if (!confirm('ลบรายการนี้?')) return; await DB.del('exports', x.id); Sync.markExportDeleted(x.id); await load(); rHistory(); } }, 'ลบ')))));
  }

  // ---------- settings ----------
  async function cloudDialog() {                                                           // รายการที่สำรองบน cloud เทียบกับเครื่องนี้ + ส่งเฉพาะที่ขาด
    const dlg = el('dialog', { class: 'pairdlg' }, el('div', { class: 'm-top' }, el('b', {}, 'สำรองบน cloud'), el('button', { class: 'btn', onclick: () => dlg.close() }, ic('x', 'sm'), 'ปิด')));
    const body = el('div', {}, el('p', { class: 'muted small' }, '⏳ กำลังอ่านจาก cloud…')); dlg.append(body);
    dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); dlg.showModal();
    try {
      const r = await Sync.cloudStatus(), label = { ok: '✅ ครบ', img: '🖼 รูปยังไม่ขึ้น', newer: '✏️ มีแก้ใหม่', missing: '⬆ ยังไม่ขึ้น' }, todo = r.rows.filter(x => x.status !== 'ok');
      body.replaceChildren(el('div', { class: 'small muted' }, `ในเครื่อง ${r.rows.length} สัปดาห์ · ขึ้น cloud ครบ ${r.rows.length - todo.length}` + (r.cloudOnly ? ` · มีบน cloud แต่ไม่มีในเครื่อง ${r.cloudOnly}` : '')),
        ...r.rows.map(x => el('div', { class: 'sheetrow' }, el('span', {}, `Map ${x.no} · ${fmtD(x.start)} – ${fmtD(x.end)}`), el('span', { class: 'muted' }, `เที่ยว ${x.cloud}/${x.local} · รูป ${x.imgUp}/${x.imgLocal}`), el('b', {}, label[x.status]))),
        el('div', { class: 'row' }, el('button', { class: 'btn primary', ...(todo.length ? {} : { disabled: '' }), onclick: async () => { dlg.close(); await Sync.pushMissing(todo.map(x => x.id)); } }, `ส่งเฉพาะที่ขาด (${todo.length})`)));
    } catch (e) { body.replaceChildren(el('p', { class: 'warn' }, 'อ่านจาก cloud ไม่ได้: ' + (e && e.message || e))); }
  }
  async function syncDialog() {                                                            // สถานะซิงก์ (แบบ Check-in): บัญชี · ติดต่อ cloud ล่าสุด · Working/Sick · เฉพาะเดือนนี้ · ส่งใหม่ · ดึงรูป
    const dlg = el('dialog', { class: 'pairdlg' }); dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg);
    const mname = x => new Date(x + '-01T00:00').toLocaleString('th-TH-u-ca-gregory', { month: 'long', year: 'numeric' });
    const draw = async () => {
      const stt = Sync.status, days = await Sync.localDays(), months = await Sync.backedMonths(), mo = Sync.monthOnly();
      const word = stt.state === 'ok' ? 'Working' : stt.state === 'sick' ? 'Sick' : stt.state === 'busy' ? 'กำลังส่ง…' : 'ยังไม่ล็อกอิน';
      const monthBtn = el('button', { class: 'btn block' }, '⏳ กำลังเช็กเดือนนี้…'); let mInfo = null;
      dlg.replaceChildren(el('h3', {}, 'สถานะซิงก์'),
        el('p', {}, 'บัญชี: ' + (stt.email || '—')), el('p', {}, 'ติดต่อ cloud ล่าสุด: ' + (stt.last ? fmtDT(stt.last) : '—')), el('p', {}, `ข้อมูลในเครื่อง: ${days} วัน`),
        el('p', { class: 'syncword ' + stt.state }, el('span', { class: 'dot ' + stt.state }), ' ', word), stt.state === 'sick' ? el('p', { class: 'warn small' }, stt.msg) : null,
        stt.state === 'busy' && stt.pct != null ? el('div', { class: 'progress' }, el('div', { class: 'bar', style: `transform:scaleX(${stt.pct / 100})` }), el('span', {}, stt.pct + '%')) : null,
        el('label', { class: 'chk' }, el('input', { type: 'checkbox', ...(mo ? { checked: '' } : {}), onchange: e => { Sync.setMonthOnly(e.target.checked); draw(); } }),
          el('span', {}, el('b', {}, ' Sync เฉพาะเดือนปัจจุบัน'), el('br'), el('small', { class: 'muted' }, 'ซิงก์อัตโนมัติเฉพาะเดือนนี้และเดือนที่สำรองไว้แล้ว (' + months.map(mname).join(', ') + ')'))),
        monthBtn,
        el('button', { class: 'btn block primary', onclick: async e => { e.target.textContent = '⏳ กำลังส่ง…'; const p = await Sync.pushLatest(); toast(p ? `ส่ง Map ล่าสุดขึ้น cloud แล้ว (${fmtD(p.start)} – ${fmtD(p.end)})` : 'ยังไม่มีสัปดาห์ให้ส่ง', !p); draw(); } }, 'ส่ง cloud เฉพาะ Map ล่าสุด'),
        el('button', { class: 'btn block', onclick: async () => { if (!mInfo) return; await Sync.pushMissing(mInfo.ids); toast('ส่งเดือนนี้ใหม่แล้ว'); draw(); } }, 'บังคับส่งใหม่ทั้งเดือน'),
        el('button', { class: 'btn block', onclick: () => { dlg.close(); cloudDialog(); } }, 'ดูรายการที่สำรองบน cloud แล้ว'),
        el('button', { class: 'btn block', onclick: async e => { e.target.textContent = '⏳ กำลังดึงรูป…'; const n = await Sync.pullImgs(); toast(n ? `ดึงรูปจาก cloud ${n} รูป` : 'รูปครบแล้ว'); await load(); draw(); } }, 'ดึงรูปจาก cloud อีกครั้ง'),
        el('button', { class: 'btn block', onclick: () => { dlg.close(); Sync.signOut(); } }, 'ออกจากระบบ'),
        el('button', { class: 'btn block', onclick: () => dlg.close() }, 'ปิด'));
      try { const r = await Sync.cloudStatus(); mInfo = r.month; const ok = r.month.cloud >= r.month.local; monthBtn.textContent = ok ? `✓ เดือน ${mname(r.month.ym)} อยู่บน cloud ครบแล้ว (${r.month.cloud} วัน)` : `⬆ เดือน ${mname(r.month.ym)} ขึ้น cloud ${r.month.cloud}/${r.month.local} วัน — กดเพื่อส่งที่ขาด`; if (!ok) monthBtn.onclick = async () => { await Sync.pushMissing(r.month.ids); draw(); }; }
      catch (e) { monthBtn.textContent = 'เช็กสถานะเดือนนี้ไม่ได้: ' + (e && e.message || e); }
    };
    dlg.showModal(); draw();
  }
  async function cacheLibAll() {                                                         // โหลดรูปคลังทั้งหมดเก็บในแคชของเบราว์เซอร์ ครั้งเดียว ต่อไปเปิดดู/เลือก/ดึงรูปได้เร็วแม้เน็ตช้า
    const info = document.getElementById('libcacheinfo'), btn = document.getElementById('libcachebtn'); if (!('caches' in window)) return toast('เบราว์เซอร์นี้เก็บแคชไม่ได้', true);
    const c = await caches.open('carmile-maplib'), list = window.MAP_LIBRARY || []; let done = 0, fail = 0; if (btn) btn.disabled = true;
    const queue = list.slice(), worker = async () => { while (queue.length) { const e = queue.shift(); for (const pre of ['map-library/thumbs/', 'map-library/']) { const u = new URL(pre + encodeURIComponent(e.file), location.href).href; try { if (!(await c.match(u))) { const r = await fetch(u); if (r.ok) await c.put(u, r); else if (pre.length > 14) fail++; } } catch (x) { if (pre.length > 14) fail++; } } done++; if (info) info.textContent = `${done}/${list.length}` + (fail ? ` · ไม่สำเร็จ ${fail}` : ''); } };
    await Promise.all([worker(), worker(), worker(), worker()]); if (btn) btn.disabled = false;
    toast(fail ? `เก็บรูปในเครื่องแล้ว ${list.length - fail}/${list.length} (ไม่สำเร็จ ${fail} — กดซ้ำได้)` : `เก็บรูปคลัง ${list.length} รูปไว้ในเครื่องแล้ว`, !!fail);
  }
  function rSettings() {
    const root = $('#v-settings'); root.replaceChildren();
    const s = S.settings;
    const inp = (k, label, extra = {}) => el('label', {}, label, el('input', Object.assign({ value: s[k] || '', onchange: e => { s[k] = e.target.type === 'number' ? Number(e.target.value) || 0 : e.target.value.trim(); saveSettings(); } }, extra)));
    const places = el('textarea', { rows: '4', placeholder: 'หนึ่งสถานที่ต่อบรรทัด', onchange: e => { s.places = e.target.value.split('\n').map(x => x.trim()).filter(Boolean); saveSettings(); } }); places.value = (s.places || []).join('\n');
    const uiNow = lsGet('cm_ui') === 'modern' ? 'modern' : 'classic', modeNow = lsGet('cm_theme') || '';
    const chipRow = (cur, opts, fn) => el('div', { class: 'chips solo' }, opts.map(([v, l]) => el('button', { class: 'chip' + (cur === v ? ' on' : ''), onclick: () => { fn(v); rSettings(); } }, l)));
    root.append(el('div', { class: 'card' }, el('h3', {}, 'หน้าตาแอป'),
      el('div', { class: 'small muted' }, 'รูปแบบ'), chipRow(uiNow, [['classic', 'ดั้งเดิม'], ['modern', 'ทันสมัย']], v => { lsSet('cm_ui', v); applyUI(v); }),
      el('div', { class: 'small muted' }, 'ธีมสี (ใช้กับรูปแบบดั้งเดิม)'), chipRow(lsGet('cm_skin') || '', [['', 'เริ่มต้น (เขียว)'], ['checkin', 'Check-in (กรมท่า)'], ['aqua', 'Aqua']], v => { lsSet('cm_skin', v || null); applySkin(v || null); }),
      el('div', { class: 'small muted' }, 'โหมดสี'), chipRow(modeNow, [['', 'ตามระบบ'], ['light', 'สว่าง'], ['dark', 'มืด']], v => { lsSet('cm_theme', v || null); applyTheme(v || null); }),
      el('p', { class: 'muted small' }, 'ค่าเริ่มต้นคือรูปแบบดั้งเดิม · เลือกแล้วจำไว้ในเบราว์เซอร์นี้ · ปุ่มดวงอาทิตย์/พระจันทร์ที่แถบบนสลับสว่าง/มืดได้ทันที')));
    root.append(el('div', { class: 'card' }, el('h3', {}, 'ข้อมูลในฟอร์ม'), inp('name', 'Applicant Name'), inp('carNo', 'Car no'), inp('rate', 'อัตรา ฿/km (รถส่วนตัว) — รถบริษัทเคลมตามจริง: ใส่ 0', { type: 'number', step: '0.5' }), el('div', { class: 'two' },
      el('label', {}, 'เตือนถ้าระยะรวมชีท น้อยกว่า (km)', el('input', { type: 'number', min: '0', inputmode: 'numeric', value: s.kmMin == null ? 300 : s.kmMin, onchange: e => { s.kmMin = e.target.value === '' ? 300 : Math.max(0, Number(e.target.value)); saveSettings(); } })),
      el('label', {}, 'เตือนถ้าเกิน (km)', el('input', { type: 'number', min: '0', inputmode: 'numeric', value: s.kmMax == null ? 480 : s.kmMax, onchange: e => { s.kmMax = e.target.value === '' ? 480 : Math.max(0, Number(e.target.value)); saveSettings(); } }))),
    el('p', { class: 'muted small' }, 'ปรับเกณฑ์เตือนระยะทางรวมต่อชีทได้ทุกเมื่อ · ใส่ 0 = ไม่เตือนด้านนั้น · ค่าตั้งต้น 300 / 480 km'),
    el('label', { class: 'chk' }, el('input', { type: 'checkbox', ...(s.provinceInExcel === false ? {} : { checked: '' }), onchange: e => { s.provinceInExcel = e.target.checked; saveSettings(); } }), ' ใส่ "#จังหวัด" ต่อท้ายชื่อสถานที่ในไฟล์ Excel (ถ้าตั้งจังหวัดไว้)'),
    el('label', {}, 'สถานที่ที่ใช้บ่อย', places),
    el('button', { class: 'btn primary block', onclick: async () => { document.activeElement && document.activeElement.blur && document.activeElement.blur(); s.places = places.value.split(String.fromCharCode(10)).map(x => x.trim()).filter(Boolean); await saveSettings(); toast('บันทึกข้อมูลในฟอร์มแล้ว'); } }, 'บันทึก')));
    const libCard = el('div', { class: 'card' }, el('h3', {}, 'โฟลเดอร์แผนที่เก่า (map-library)'), el('p', { class: 'small', id: 'libdirinfo' }, '⏳'),
      el('div', { class: 'row' }, el('button', { class: 'btn primary', onclick: pickLibDir }, ic('folder', 'sm'), 'เลือก/เปลี่ยนโฟลเดอร์'), el('button', { class: 'btn', onclick: async () => { const n = await scanLibDir(true); toast(n < 0 ? 'ยังไม่ได้อนุญาตโฟลเดอร์' : `อ่านโฟลเดอร์แล้ว พบรูปใหม่ ${n} รูป`, n < 0); rSettings(); } }, 'อ่านโฟลเดอร์ใหม่'), el('button', { class: 'btn', onclick: clearLibDir }, 'ใช้ค่าเริ่มต้น')),
      el('div', { class: 'row' }, el('button', { class: 'btn', id: 'libcachebtn', onclick: cacheLibAll }, '⬇ ดาวน์โหลดรูปคลังไว้ในเครื่อง (ใช้ตอนเน็ตช้า)'), el('span', { class: 'muted small', id: 'libcacheinfo' }, '')),
      el('p', { class: 'muted small' }, 'เลือกโฟลเดอร์ไหนก็ได้ที่เก็บรูป Google Maps ตั้งชื่อไฟล์เป็น "2026-11-23 ต้นทาง to ปลายทาง.jpg" แอปจะดึงรูปจากที่นั่นก่อน ถ้าไม่เลือกใช้โฟลเดอร์ map-library ในโฟลเดอร์แอป (ใช้ Chrome/Edge)'));
    root.append(libCard);
    libDirGet(false).then(async d => { const h = libDir || (await DB.get('meta', 'libdir') || {}).handle, i = document.getElementById('libdirinfo'); if (i) i.textContent = h ? `ใช้โฟลเดอร์: ${h.name}` + (d ? '' : ' (ต้องอนุญาตอีกครั้ง — กด "อ่านโฟลเดอร์ใหม่")') : `ใช้ค่าเริ่มต้น: map-library ในโฟลเดอร์แอป (${(window.MAP_LIBRARY || []).length} รูป)`; });
    const sy = el('div', { class: 'card' }, el('h3', {}, 'ซิงก์ PC ↔ iPhone (Firebase)'));
    const stt = Sync.status;
    if (!Sync.enabled) {
      const paste = el('textarea', { rows: '4', placeholder: 'วาง Firebase config ทั้งก้อน (apiKey, authDomain, projectId, appId)', spellcheck: 'false' });
      const g = k => { const m = paste.value.split(new RegExp(k + '\\s*[:=]'))[1]; return m ? (m.match(/[A-Za-z0-9_:.\-]+/) || [''])[0] : ''; };
      sy.append(el('p', { class: 'muted small' }, 'ยังไม่ได้ตั้งค่า — วาง config จาก Firebase (Project settings → Your apps) ทั้งก้อน'), paste,
        el('div', { class: 'row' }, el('button', { class: 'btn primary', onclick: () => { const c = { apiKey: g('apiKey'), authDomain: g('authDomain'), projectId: g('projectId'), appId: g('appId') }; if (!c.apiKey || !c.projectId) return toast('ไม่พบ apiKey / projectId ในข้อความที่วาง', true); if (!c.authDomain) c.authDomain = c.projectId + '.firebaseapp.com'; Sync.setConfig(c); location.reload(); } }, 'บันทึก')));
    }
    else {
      sy.append(el('p', {}, el('span', { class: 'dot ' + stt.state }), ' ', stt.state === 'sick' ? 'Sick' : stt.state === 'busy' ? 'กำลังส่ง…' : stt.state === 'ok' ? 'Working' : 'ยังไม่ล็อกอิน', stt.email ? ` · ${stt.email}` : ''), el('p', { class: 'muted small' }, stt.msg + (stt.last ? ' · ล่าสุด ' + fmtDT(stt.last) : '')));
      if (stt.state === 'busy' && stt.pct != null) sy.append(el('div', { class: 'progress', role: 'progressbar', 'aria-valuenow': String(stt.pct), 'aria-valuemin': '0', 'aria-valuemax': '100' }, el('div', { class: 'bar', style: `transform:scaleX(${stt.pct / 100})` }), el('span', {}, stt.pct + '%')));
      if (Sync.isIn()) sy.append(el('div', { class: 'row' }, el('button', { class: 'btn', onclick: () => Sync.pushAll(true) }, 'ส่งทั้งหมดขึ้น cloud ตอนนี้'), el('button', { class: 'btn primary', onclick: syncDialog }, 'สถานะซิงก์'), el('button', { class: 'btn', onclick: async () => { const p = await Sync.pushLatest(); toast(p ? `ส่ง Map ล่าสุดขึ้น cloud แล้ว (${fmtD(p.start)} – ${fmtD(p.end)})` : 'ยังไม่มีสัปดาห์ให้ส่ง', !p); rSettings(); } }, 'ส่ง cloud เฉพาะ Map ล่าสุด'), el('button', { class: 'btn', onclick: cloudDialog }, 'ดูรายการที่สำรองบน cloud'), el('button', { class: 'btn', onclick: () => Sync.signOut() }, 'ออกจากระบบ')));
      else {
        const em = el('input', { type: 'email', placeholder: 'อีเมล', autocomplete: 'username' }), pw = el('input', { type: 'password', placeholder: 'รหัสผ่าน', autocomplete: 'current-password' });
        sy.append(el('label', {}, 'อีเมล', em), el('label', {}, 'รหัสผ่าน', pw),
          el('div', { class: 'row' }, el('button', { class: 'btn primary', onclick: () => Sync.signInEmail(em.value.trim(), pw.value) }, 'ล็อกอิน'), el('button', { class: 'btn', onclick: () => Sync.signInEmail(em.value.trim(), pw.value, true) }, 'สร้างบัญชี'), el('button', { class: 'btn', onclick: () => Sync.signIn() }, 'ล็อกอิน Google')),
          el('p', { class: 'muted small' }, 'ล็อกอินด้วยอีเมลต้องเปิด Email/Password ใน Firebase → Authentication → Sign-in method · รหัสผ่านส่งให้ Firebase โดยตรง ไม่ถูกเก็บในแอป · ต้องเป็นอีเมลเดียวกับที่ตั้งใน Firestore Rules'));
      }
      if (!Sync.fromFile) sy.append(el('div', { class: 'row' }, el('button', { class: 'btn danger', onclick: () => { if (!confirm('ล้าง Firebase config ที่กรอกไว้ในเครื่องนี้? (ข้อมูลในแอปไม่หาย)')) return; Sync.setConfig(null); location.reload(); } }, 'ล้าง/เปลี่ยน config')));
    }
    root.append(sy);
    const about = el('div', { class: 'card' }, el('h3', {}, 'เกี่ยวกับแอป (About)'), el('p', {}, el('b', {}, 'Car Mile'), ` เวอร์ชัน ${APP_V}`));
    const row = (k, v) => about.append(el('div', { class: 'sheetrow' }, el('span', { class: 'muted' }, k), el('b', {}, v)));
    row('คลังแผนที่', `${(window.MAP_LIBRARY || []).length} รูป`); row('โหมดการใช้งาน', (window.matchMedia('(display-mode: standalone)').matches || navigator.standalone) ? 'แอปบน Home Screen' : 'เบราว์เซอร์'); row('แหล่งที่เปิด', location.host || 'ไฟล์ในเครื่อง');
    if ('caches' in window) caches.keys().then(k => { const c = k.find(x => x.startsWith('carmile-')); if (c) row('แคชแอป', c); }).catch(() => {});
    about.append(el('div', { class: 'row' }, el('button', { class: 'btn', onclick: async () => { try { const rs = await navigator.serviceWorker.getRegistrations(); await Promise.all(rs.map(r => r.update())); } catch (e) {} location.reload(); } }, 'เช็กอัปเดต / โหลดใหม่')), el('p', { class: 'muted small' }, 'ข้อมูลเก็บในเบราว์เซอร์เครื่องนี้ (IndexedDB) ไม่หายเมื่ออัปเดตแอป'));
    root.append(about);
  }

  // ---------- รูปแผนที่ประจำเส้นทาง: (1) ที่ผู้ใช้เคยแนบ/คีย์เอง (cache) → (2) คลังแผนที่เก่าจากไฟล์อ้างอิง (map-library/) ----------
  const sameMap = () => (S.settings.sameAs = S.settings.sameAs || {});                 // ชื่อ → คีย์ของสถานที่ที่ "เป็นที่เดียวกัน" (เช่น TKL Ayutthaya = TKL)
  const coreKeyOf = n => coreWords(n).join('');
  const canonKey = n => sameMap()[coreKeyOf(n)] || coreKeyOf(n);
  const routeKeyOf = (o, d) => canonKey(o) + '|' + canonKey(d);           // ไม่สนตัวพิมพ์/Co., Ltd./Resort/Hotel ฯลฯ
  let libIdx = null, libSig = '';
  function libFor(o, d) {
    const sig = (window.MAP_LIBRARY || []).length + '|' + JSON.stringify(sameMap()); if (sig !== libSig) { libIdx = null; libSig = sig; }   // คลังหรือ "ที่เดียวกัน" เปลี่ยน (เช่น ซิงก์ค่าตั้งจากเครื่องอื่น) → สร้างดัชนีใหม่
    if (!libIdx) { libIdx = {}; (window.MAP_LIBRARY || []).slice().sort((a, b) => String(a.date).localeCompare(String(b.date))).forEach(e => { libIdx[routeKeyOf(e.origin, e.dest)] = e; }); }
    return libIdx[routeKeyOf(o, d)] || null;
  }
  const routeMemGet = (o, d) => (S.settings.routeMem || {})[routeKeyOf(o, d)] || null;
  async function rememberRoute(o, d, km, toll, img, fixed) {                                   // จำค่า/รูปที่ผู้ใช้คีย์เอง ไว้ใช้ซ้ำแม้ลบเที่ยวไปแล้ว
    const key = routeKeyOf(o, d), mem = (S.settings.routeMem = S.settings.routeMem || {}), old = mem[key];
    if (fixed) mem[key] = { km: Number(km) || 0, toll: 0, fixed: true, o, d };                        // ผู้ใช้กด "บันทึกระยะทางไว้ใช้คราวหน้า"
    else if (!(old && old.fixed)) mem[key] = { km: Number(km) || 0, toll: 0, o, d };                    // ระยะทางที่บันทึกไว้เองไม่ถูกทับด้วยเที่ยวใหม่
    if (img && img.data) {
      await DB.put('imgs', { id: 'route:' + key, data: img.data, w: img.w, h: img.h, sig: img.sig, bytes: img.bytes, src: img.src || 'user', origin: o, dest: d });
      if (!isLibSrc(img.src)) { const pr = (S.settings.mapPairs = S.settings.mapPairs || {}); if (!pr[key] || pr[key].status !== 'verified') pr[key] = Object.assign({}, pr[key], { status: 'verified', at: Date.now() }); }   // คีย์เอง = ยืนยันแล้ว
    }
  }
  async function resolveRouteImg(o, d, noRev) {
    const key = routeKeyOf(o, d), c = await DB.get('imgs', 'route:' + key);
    if (c && c.data) return { img: { data: c.data, w: c.w, h: c.h, sig: c.sig, bytes: c.bytes, src: c.src || 'user' }, source: 'cache' };
    const e = libFor(o, d);
    if (e && ((S.settings.mapPairs || {})[key] || {}).status !== 'rejected') {                 // ผู้ใช้ปฏิเสธคู่นี้แล้ว = ไม่ใช้
      try { const blob = await fetchBlob('map-library/' + encodeURIComponent(e.file)); if (blob.size) return { img: Object.assign(await compress(blob), { src: 'library:' + e.file }), source: 'library', entry: e }; } catch (err) {}
    }
    return noRev ? null : resolveRouteImg(d, o, true);                                          // ไม่มีรูปทิศนี้ → ใช้รูปของทิศกลับ (เส้นทางเดียวกัน)
  }
  // ---- "เป็นที่เดียวกัน": ชื่อต่างกันแต่เป็นที่เดียวกัน ใช้แผนที่/ระยะทาง/คู่ที่ตรวจร่วมกัน โดยไม่ต้องเปลี่ยนชื่อในเที่ยว ----
  async function rekeyAll() {                                                          // คำนวณคีย์ของค่าที่บันทึกไว้ใหม่ หลังเปลี่ยนการจับกลุ่ม
    const nm = {};
    for (const [k, v] of Object.entries(S.settings.routeMem || {})) { const nk = v.o && v.d ? routeKeyOf(v.o, v.d) : k; if (!nm[nk] || v.fixed) nm[nk] = v; }
    S.settings.routeMem = nm;
    for (const i of await DB.all('imgs')) {
      if (!String(i.id).startsWith('route:') || !i.origin || !i.dest) continue;
      const nk = 'route:' + routeKeyOf(i.origin, i.dest); if (nk === i.id) continue;
      await DB.del('imgs', i.id); if (!(await DB.get('imgs', nk))) await DB.put('imgs', Object.assign({}, i, { id: nk }));
    }
  }
  async function setSame(a, b) {                                                       // a เป็นที่เดียวกับ b
    const old = canonKey(a), tk = canonKey(b), m = sameMap(); if (old === tk) return;
    Object.keys(m).forEach(k => { if (m[k] === old) m[k] = tk; }); m[coreKeyOf(a)] = tk;
    libIdx = null; await rekeyAll(); await saveSettings(); autoTried.clear(); await load(); await autoPull(S.trips);
  }
  async function unsetSame(a) { delete sameMap()[coreKeyOf(a)]; libIdx = null; await rekeyAll(); await saveSettings(); autoTried.clear(); await load(); }
  function sameTarget(n) {
    const tk = sameMap()[coreKeyOf(n)]; if (!tk) return null;
    return placesList().find(x => normName(x) !== normName(n) && !sameMap()[coreKeyOf(x)] && canonKey(x) === tk) || placesList().find(x => normName(x) !== normName(n) && canonKey(x) === tk) || tk;
  }
  function sameDialog(a) {
    const inp = el('input', { placeholder: 'เลือกสถานที่ที่เป็นที่เดียวกัน…' }), msg = el('div', { class: 'small warn' });
    const dlg = el('dialog', { class: 'pairdlg' }, el('h3', {}, ic('merge'), ` "${a}" เป็นที่เดียวกับ…`),
      el('div', { class: 'muted small' }, 'แผนที่ ระยะทางที่บันทึกไว้ และการจับคู่ จะใช้ร่วมกัน ชื่อในเที่ยวไม่เปลี่ยน'),
      el('div', { class: 'lbl' }, 'สถานที่', combo(inp, () => placeStats().filter(([v]) => normName(v) !== normName(a)).map(([v, n]) => ({ v, hint: n ? `ใช้ ${n} ครั้ง` : '' })))), msg,
      el('div', { class: 'row' }, el('button', { class: 'btn primary', onclick: async () => { const b = inp.value.trim(); if (!b || normName(b) === normName(a)) { msg.textContent = 'เลือกสถานที่อื่นที่ไม่ใช่ชื่อเดียวกัน'; return; } await setSame(a, b); dlg.close(); rManage(); toast(`"${a}" เป็นที่เดียวกับ "${b}" แล้ว`); } }, ic('check', 'sm'), 'บันทึก'), el('button', { class: 'btn', onclick: () => dlg.close() }, 'ยกเลิก')));
    dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); dlg.showModal();
  }
  const sameBtn = n => { const tg = sameTarget(n); return tg ? el('span', { class: 'row small', style: 'margin:0' }, el('span', { class: 'tag st-ok' }, `เป็นที่เดียวกับ ${tg}`), el('button', { class: 'lnk', onclick: async () => { await unsetSame(n); rManage(); } }, 'ยกเลิก')) : el('button', { class: 'btn', onclick: () => sameDialog(n) }, ic('merge', 'sm'), 'เป็นที่เดียวกับ…'); };
  function sameSuggestions(stats) {                                                    // ชื่อที่เป็นส่วนหนึ่งของอีกชื่อ เช่น TKL / TKL Ayutthaya
    const ign = new Set(S.settings.sameIgnored || []), out = [];
    stats.forEach(a => stats.forEach(b => {
      if (a.name === b.name || sameMap()[coreKeyOf(b.name)] || canonKey(a.name) === canonKey(b.name)) return;
      const wa = coreWords(a.name), wb = coreWords(b.name); if (wa.length >= wb.length || !wa.every((w, i) => wb[i] === w)) return;
      const key = normName(a.name) + '>' + normName(b.name); if (!ign.has(key)) out.push({ a, b, key });
    }));
    return out.slice(0, 12);
  }
  function sameCards(stats) {
    const sug = sameSuggestions(stats); if (!sug.length) return [];
    return [el('div', { class: 'card mrow' }, el('div', { class: 'm-top' }, el('b', {}, ic('merge'), ' ชื่อคล้ายกัน — เป็นที่เดียวกันหรือไม่?')), el('div', { class: 'muted small' }, 'ถ้าเป็นที่เดียวกัน แผนที่และระยะทางจะใช้ร่วมกัน (เช่น TKL กับ TKL Ayutthaya) ถ้าเป็นคนละสาขา กด "ไม่ใช่"'),
      sug.map(x => el('div', { class: 'row' }, el('span', { class: 'grow' }, placeLabel(x.b.name), ' ≈ ', placeLabel(x.a.name)),
        el('button', { class: 'btn primary', onclick: async () => { await setSame(x.b.name, x.a.name); rManage(); toast(`"${x.b.name}" เป็นที่เดียวกับ "${x.a.name}" แล้ว`); } }, 'เป็นที่เดียวกัน'),
        el('button', { class: 'btn', onclick: async () => { S.settings.sameIgnored = [...(S.settings.sameIgnored || []), x.key]; await saveSettings(); rManage(); } }, 'ไม่ใช่'))))];
  }
  function groupDialog() {
    let q = ''; const picked = new Set(), list = el('div', { class: 'grouplist' }), main = el('select', { 'aria-label': 'ชื่อหลัก' }), msg = el('div', { class: 'small warn' });
    const fillMain = () => { main.replaceChildren(...[...picked].map(v => el('option', { value: v }, v))); };
    const draw = () => {
      list.replaceChildren(); const nq = normName(q);
      placeStats().filter(([v]) => !nq || normName(v).includes(nq) || picked.has(v)).slice(0, 80).forEach(([v, n]) => list.append(el('label', { class: 'chk tick' }, el('input', { type: 'checkbox', ...(picked.has(v) ? { checked: '' } : {}), onchange: e => { if (e.target.checked) picked.add(v); else picked.delete(v); fillMain(); } }), ' ', placeLabel(v), el('small', { class: 'muted' }, n ? `  ใช้ ${n} ครั้ง` : ''))));
    };
    const dlg = el('dialog', { class: 'pairdlg' }, el('h3', {}, ic('merge'), ' จัดกลุ่มสถานที่ที่เป็นที่เดียวกัน'),
      el('div', { class: 'muted small' }, 'ติ๊กชื่อทั้งหมดที่เป็นที่เดียวกัน (เช่น TKL, TKL Ayutthaya, Thai Kitahara Ltd.) แล้วเลือกชื่อหลัก — แผนที่/ระยะทางจะใช้ร่วมกัน ชื่อในเที่ยวไม่เปลี่ยน'),
      el('input', { type: 'search', placeholder: 'ค้นหาชื่อ…', oninput: e => { q = e.target.value; draw(); } }), list,
      el('label', {}, 'ชื่อหลัก', main), msg,
      el('div', { class: 'row' }, el('button', { class: 'btn primary', onclick: async () => {
        if (picked.size < 2) { msg.textContent = 'ติ๊กอย่างน้อย 2 ชื่อ'; return; }
        const target = main.value; for (const n of picked) if (n !== target) await setSame(n, target);
        dlg.close(); rManage(); toast(`จัดกลุ่มแล้ว: ${picked.size} ชื่อ เป็นที่เดียวกับ "${target}"`);
      } }, ic('check', 'sm'), 'บันทึกกลุ่ม'), el('button', { class: 'btn', onclick: () => dlg.close() }, 'ยกเลิก')));
    dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); draw(); dlg.showModal();
  }
  async function diagnoseMaps(trips) {                                                  // ตรวจสอบสาเหตุที่ดึงรูปเก่าไม่ได้ ทีละเที่ยว
    const dlg = el('dialog', { class: 'bigmap' }, el('div', { class: 'm-top' }, el('b', {}, 'ตรวจสอบการดึงรูปแผนที่'), el('button', { class: 'btn', onclick: () => dlg.close() }, ic('x', 'sm'), 'ปิด')));
    const body = el('div', { class: 'diag' }, el('p', { class: 'muted small' }, '⏳ กำลังตรวจ…')); dlg.append(body);
    dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); dlg.showModal();
    let ver = '?'; try { ver = (await caches.keys()).join(', ') || '(ไม่มี service worker cache)'; } catch (e) {}
    const lines = [el('div', { class: 'small muted' }, `เปิดผ่าน: ${location.origin} · คลังแผนที่เก่า: ${(window.MAP_LIBRARY || []).length} รูป · cache: ${ver}`), el('div', { class: 'small muted' }, `ที่เดียวกัน: ${JSON.stringify(S.settings.sameAs || {})}`)];
    for (const t of trips) {
      const key = routeKeyOf(t.origin, t.dest), e = libFor(t.origin, t.dest), pr = (S.settings.mapPairs || {})[key], cache = await DB.get('imgs', 'route:' + key);
      let net = 'ไม่ต้องโหลด (ไม่มีในคลัง)', ok = false;
      if (cache && cache.data) { net = 'มีรูปที่คุณเคยแนบ/เก็บไว้ในเครื่องแล้ว'; ok = true; }
      else if (e) {
        const url = 'map-library/' + encodeURIComponent(e.file);
        try { const r = await fetch(url); if (r.ok) { net = `โหลดไฟล์ได้ (HTTP ${r.status}, ${Math.round((await r.blob()).size / 1024)} KB)`; ok = true; } else net = `โหลดไฟล์ไม่ได้: HTTP ${r.status}`; }
        catch (err) { net = 'fetch ล้มเหลว (' + err.message + ')'; try { await fetchBlob(url); net += ' → โหลดผ่านรูปภาพบนหน้า (img) ได้ ใช้งานได้'; ok = true; } catch (e2) { net += ' → โหลดผ่านรูปภาพบนหน้า (img) ก็ไม่ได้'; } }
      }
      const status = pr && pr.status ? ({ rejected: 'ถูกกด "ไม่ถูกต้อง"', verified: 'ยืนยันแล้ว', auto: 'รอตรวจ' })[pr.status] : 'ยังไม่ตรวจ';
      const verdict = !e && !(cache && cache.data) ? '✗ ไม่มีรูปของเส้นทางนี้ในคลัง' : pr && pr.status === 'rejected' ? '✗ ถูกปฏิเสธ — แท็บ ตรวจแผนที่ → ย้อนกลับเป็นรอตรวจ' : ok ? '✓ ดึงได้ — กด "ดึงรูปแผนที่เก่า"' : '✗ โหลดไฟล์รูปไม่ได้';
      lines.push(el('div', { class: 'card' }, el('b', {}, `${t.origin} → ${t.dest}`), el('div', { class: 'small' }, verdict),
        el('div', { class: 'small muted' }, e ? `คลัง: ${e.origin} → ${e.dest} (${fmtD(e.date)}) · สถานะคู่: ${status}` : 'คลัง: ไม่พบเส้นทางนี้'), el('div', { class: 'small muted' }, net), el('div', { class: 'small muted' }, `คีย์: ${key}`)));
    }
    if (!trips.length) lines.push(el('p', { class: 'muted' }, 'ทุกเที่ยวในสัปดาห์นี้มีรูปแล้ว'));
    body.replaceChildren(...lines);
  }
  async function whyNoMap(o, d) {                                                       // บอกเหตุผลที่ดึงรูปเก่าไม่ได้
    const key = routeKeyOf(o, d);
    if (!libFor(o, d)) return 'เส้นทางนี้ไม่มีในคลังแผนที่เก่า (แนบรูปเองหรือจับคู่เองได้)';
    if (((S.settings.mapPairs || {})[key] || {}).status === 'rejected') return 'คู่นี้ถูกกด "ไม่ถูกต้อง" ไว้ในแท็บ ตรวจแผนที่ — กด "ย้อนกลับเป็นรอตรวจ" เพื่อใช้ใหม่';
    return 'โหลดไฟล์ในโฟลเดอร์ map-library ไม่ได้ (เปิดแอปผ่าน http://localhost แล้วหรือยัง? ลอง Ctrl+F5)';
  }
  async function pullCore(trips) {                                                      // ใส่รูปเก่าให้เที่ยวที่ยังไม่มีรูป (ไม่มี toast/ไม่วาดหน้าใหม่) คืนจำนวนที่ได้
    const memo = {}, pids = new Set(); let ok = 0; pullCore.why = {};
    for (const t of trips) {
      const key = routeKeyOf(t.origin, t.dest); if (!(key in memo)) memo[key] = await resolveRouteImg(t.origin, t.dest);
      const r = memo[key]; if (!r) { const w = await whyNoMap(t.origin, t.dest) + ` [${fmtD(t.date)} ${t.origin} → ${t.dest}]`; pullCore.why[w] = (pullCore.why[w] || 0) + 1; continue; }
      await DB.put('imgs', Object.assign({ id: t.id }, r.img)); t.imgSig = r.img.sig; t.mapSrc = mapSrcOf(r.img, key); t.updatedAt = Date.now(); await DB.put('trips', t); pids.add(t.periodId); ok++;
    }
    for (const id of pids) { const p = await DB.get('periods', id); if (p && !p.deleted) await touch(p); }
    return ok;
  }
  async function pullOldMaps(trips) {                                                   // ปุ่ม "ดึงรูปแผนที่เก่า"
    if (!trips.length) return toast('ทุกเที่ยวมีรูปแผนที่แล้ว');
    toast(`กำลังดึงรูปแผนที่เก่า… (${trips.length} เที่ยว)`);
    const ok = await pullCore(trips); await load(); render();
    const why = Object.entries(pullCore.why || {}).map(([k, v]) => `${v} เที่ยว: ${k}`).join(' · ');
    toast(ok ? `ดึงรูปแผนที่เก่าให้ ${ok}/${trips.length} เที่ยวแล้ว` + (why ? ` · ที่เหลือ — ${why}` : '') : `ดึงรูปไม่ได้ — ${why || 'ไม่พบเส้นทางที่ตรงกัน'}`, !ok);
  }
  const autoTried = new Set();
  async function autoPull(trips) {                                                      // อัตโนมัติ: เที่ยวที่ไม่มีรูปแต่เส้นทางตรงกับ cache/คลังเก่า ใส่ให้เอง (ลองครั้งเดียวต่อเที่ยวต่อรอบเปิดแอป)
    const todo = trips.filter(t => !S.imgInfo[t.id] && !autoTried.has(t.id)); if (!todo.length) return 0;
    todo.forEach(t => autoTried.add(t.id));
    const ok = await pullCore(todo); if (ok) { await load(); toast(`ดึงรูปแผนที่เก่าให้ ${ok} เที่ยวอัตโนมัติ`); }
    return ok;
  }
  // ---------- ตรวจแผนที่: ระบบจับคู่ "ชื่อเส้นทาง ↔ รูปแผนที่" ให้ก่อน แล้วผู้ใช้มายืนยัน/ปฏิเสธภายหลัง ----------
  const pairsOf = () => (S.settings.mapPairs = S.settings.mapPairs || {});
  const isLibSrc = s => String(s || '').startsWith('library:');
  const mapSrcOf = (img, key) => img && isLibSrc(img.src) ? { kind: 'library', key, file: String(img.src).slice(8) } : null;
  function pairItems() {
    const items = {};
    (window.MAP_LIBRARY || []).slice().sort((a, b) => String(a.date).localeCompare(String(b.date))).forEach(e => { const key = routeKeyOf(e.origin, e.dest); items[key] = { key, origin: e.origin, dest: e.dest, lib: e }; });
    Object.values(S.imgInfo).forEach(i => {
      if (!String(i.id).startsWith('route:')) return; const key = String(i.id).slice(6);
      const t = S.trips.filter(x => routeKeyOf(x.origin, x.dest) === key).pop(), old = items[key];
      items[key] = Object.assign(old || { key }, { origin: i.origin || (t && t.origin) || (old && old.origin) || key.split('|')[0], dest: i.dest || (t && t.dest) || (old && old.dest) || key.split('|')[1], cache: i });
    });
    const used = {}; S.trips.forEach(t => { const k = routeKeyOf(t.origin, t.dest); used[k] = (used[k] || 0) + 1; });
    return Object.values(items).map(it => {
      const fromUser = it.cache && !isLibSrc(it.cache.src), rec = pairsOf()[it.key] || {};
      return Object.assign(it, { used: used[it.key] || 0, status: rec.status || (fromUser ? 'verified' : 'auto'), who: fromUser ? 'user' : 'library', ocr: rec.ocr || null });
    });
  }
  async function setPair(key, patch) { const r = pairsOf(); r[key] = Object.assign({}, r[key], patch, { at: Date.now() }); await saveSettings(); }
  async function rejectPair(it) {                                                      // ไม่ถูกต้อง: เลิกใช้รูปนี้กับเส้นทางนี้ และเอารูปที่ระบบใส่ให้ออกจากเที่ยว
    const pids = new Set(); let n = 0;
    for (const t of S.trips) { if (t.mapSrc && t.mapSrc.key === it.key && t.mapSrc.kind === 'library') { await DB.del('imgs', t.id); t.imgSig = ''; t.mapSrc = null; t.updatedAt = Date.now(); await DB.put('trips', t); pids.add(t.periodId); n++; } }
    for (const id of pids) { const p = await DB.get('periods', id); if (p && !p.deleted) await touch(p); }
    if (it.cache && isLibSrc(it.cache.src)) await DB.del('imgs', 'route:' + it.key);
    await setPair(it.key, { status: 'rejected' }); autoTried.clear(); await load(); return n;
  }
  function showBig(src, title) {                                                        // แว่นขยาย: ซูมเข้า/ออก (ปุ่ม, Ctrl+ล้อเมาส์, ดับเบิลคลิก/คลิกที่รูป), ลากเพื่อเลื่อนดู
    let z = 1; const img = el('img', { src, alt: title, draggable: 'false' }), lbl = el('span', { class: 'muted small zoomlbl' }, '100%');
    const view = el('div', { class: 'zoomview' }, img);
    const apply = () => { img.style.width = Math.round(z * 100) + '%'; lbl.textContent = Math.round(z * 100) + '%'; view.style.cursor = z > 1 ? 'grab' : 'zoom-in'; };
    const step = d => { z = Math.min(4, Math.max(1, Math.round((z + d) * 100) / 100)); apply(); };
    const dlg = el('dialog', { class: 'bigmap' }, el('div', { class: 'm-top' }, el('b', {}, title), el('button', { class: 'btn', onclick: () => dlg.close() }, ic('x', 'sm'), 'ปิด')),
      el('div', { class: 'zoombar' }, el('button', { class: 'btn', 'aria-label': 'ซูมออก', onclick: () => step(-0.5) }, '−'), lbl, el('button', { class: 'btn', 'aria-label': 'ซูมเข้า', onclick: () => step(0.5) }, '+'), el('button', { class: 'btn', onclick: () => { z = 1; apply(); } }, 'พอดีจอ')), view);
    view.addEventListener('wheel', e => { if (e.ctrlKey || e.metaKey) { e.preventDefault(); step(e.deltaY < 0 ? 0.25 : -0.25); } }, { passive: false });
    let drag = null, moved = false;
    view.addEventListener('pointerdown', e => { if (z > 1) { drag = { x: e.clientX, y: e.clientY, l: view.scrollLeft, t: view.scrollTop }; moved = false; view.setPointerCapture(e.pointerId); view.style.cursor = 'grabbing'; } });
    view.addEventListener('pointermove', e => { if (drag) { const dx = e.clientX - drag.x, dy = e.clientY - drag.y; if (Math.abs(dx) + Math.abs(dy) > 3) moved = true; view.scrollLeft = drag.l - dx; view.scrollTop = drag.t - dy; } });
    view.addEventListener('pointerup', () => { drag = null; apply(); });
    view.addEventListener('click', () => { if (moved) { moved = false; return; } z = z === 1 ? 2 : 1; apply(); });   // คลิก = ซูม 2× / กลับพอดีจอ
    dlg.addEventListener('close', () => dlg.remove()); dlg.addEventListener('click', e => { if (e.target === dlg) dlg.close(); });
    document.body.append(dlg); apply(); dlg.showModal();
  }
  // ---- จับคู่รูปกับเส้นทางเอง (manual): เลือกต้นทาง/ปลายทาง + รูปจากคลังเก่า หรือแนบรูปใหม่ ----
  function libPicker(onPick) {
    let q = '', limit = 24;
    const dlg = el('dialog', { class: 'bigmap' }), grid = el('div', { class: 'libgrid' });
    const draw = () => {
      grid.replaceChildren(); const nq = normName(q);
      const list = (window.MAP_LIBRARY || []).filter(e => !nq || normName(e.origin + e.dest).includes(nq));
      list.slice(0, limit).forEach(e => grid.append(el('button', { type: 'button', class: 'libitem', title: `${e.origin} → ${e.dest} (${fmtD(e.date)})`, onclick: () => { dlg.close(); onPick(e); } },
        el('img', { src: 'map-library/thumbs/' + encodeURIComponent(e.file), loading: 'lazy', decoding: 'async', alt: '', onerror: ev => { const full = 'map-library/' + encodeURIComponent(e.file); if (!ev.target.src.endsWith(full)) ev.target.src = full; } }), el('small', {}, `${e.origin} → ${e.dest}`))));
      if (list.length > limit) grid.append(el('button', { type: 'button', class: 'btn libmore', onclick: () => { limit += 24; draw(); } }, `แสดงเพิ่ม (เหลือ ${list.length - limit})`));
      if (!list.length) grid.append(el('p', { class: 'muted' }, 'ไม่พบรูปที่ตรงกับคำค้น'));
    };
    dlg.append(el('div', { class: 'm-top' }, el('b', {}, 'เลือกรูปจากคลังแผนที่เก่า'), el('button', { type: 'button', class: 'btn', onclick: () => dlg.close() }, ic('x', 'sm'), 'ปิด')),
      el('input', { type: 'search', placeholder: 'ค้นหาชื่อสถานที่…', oninput: e => { q = e.target.value; limit = 24; draw(); } }), grid);
    dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); draw(); dlg.showModal();
  }
  async function saveManualPair(o, d, blob) {
    const key = routeKeyOf(o, d), img = await compress(blob);
    await DB.put('imgs', { id: 'route:' + key, data: img.data, w: img.w, h: img.h, sig: img.sig, bytes: img.bytes, src: 'user', origin: o, dest: d });
    await setPair(key, { status: 'verified', manual: true });                         // จับคู่เอง = ยืนยันแล้ว (ใช้แทนคู่ที่เคยปฏิเสธได้)
    autoTried.clear(); await load(); const n = await autoPull(S.trips); return n;
  }
  function manualPairDialog(init = {}) {
    const f = { o: el('input', { value: init.origin || '', placeholder: 'Origin' }), d: el('input', { value: init.dest || '', placeholder: 'Destination' }) };
    let chosen = init.blob ? { blob: init.blob, url: init.src } : null;
    const prev = el('div', { class: 'mapprev' }), msg = el('div', { class: 'small warn' });
    const setChosen = (blob, url) => { chosen = { blob, url }; prev.replaceChildren(el('img', { src: url, alt: 'รูปที่เลือก' })); };
    if (chosen) setChosen(chosen.blob, chosen.url);
    const file = el('input', { type: 'file', accept: 'image/*', hidden: '' });
    file.addEventListener('change', () => { if (file.files[0]) setChosen(file.files[0], URL.createObjectURL(file.files[0])); });
    const items = () => placeStats().map(([v, n]) => ({ v, hint: n ? `ใช้ ${n} ครั้ง` : '' }));
    const dropOld = init.replace ? el('label', { class: 'chk' }, el('input', { type: 'checkbox', checked: '' }), ` เลิกใช้รูปนี้กับเส้นทางเดิม (${init.replace.origin} → ${init.replace.dest})`) : null;
    const dlg = el('dialog', { class: 'pairdlg' }, el('h3', {}, ic('route'), init.replace ? ' เปลี่ยนสถานที่ของรูปนี้' : ' จับคู่รูปกับเส้นทางเอง'),
      el('div', { class: 'lbl' }, 'ต้นทาง (Origin)', combo(f.o, items)), el('div', { class: 'lbl' }, 'ปลายทาง (Destination)', combo(f.d, items)),
      el('div', { class: 'row' },
        el('button', { type: 'button', class: 'btn', onclick: () => libPicker(async e => { try { const b = await fetchBlob('map-library/' + encodeURIComponent(e.file)); setChosen(b, URL.createObjectURL(b)); if (!f.o.value.trim() && !f.d.value.trim()) { f.o.value = e.origin; f.d.value = e.dest; } } catch (err) { toast('โหลดรูปไม่ได้', true); } }) }, ic('map', 'sm'), 'เลือกจากคลังแผนที่เก่า'),
        el('button', { type: 'button', class: 'btn', onclick: () => file.click() }, ic('plus', 'sm'), 'แนบรูปใหม่'), file),
      prev, dropOld, msg,
      el('div', { class: 'row' },
        el('button', { type: 'button', class: 'btn primary', onclick: async e => {
          const o = f.o.value.trim(), d = f.d.value.trim(); if (!o || !d) { msg.textContent = 'เลือกต้นทางและปลายทางก่อน'; return; } if (!chosen) { msg.textContent = 'เลือกหรือแนบรูปก่อน'; return; }
          e.currentTarget.disabled = true;
          try { if (init.replace && dropOld.querySelector('input').checked && routeKeyOf(o, d) !== init.replace.key) await rejectPair(init.replace); const n = await saveManualPair(o, d, chosen.blob); dlg.close(); rManage(); toast(`จับคู่แล้ว: ${o} → ${d}` + (n ? ` · ใส่รูปให้ ${n} เที่ยว` : '')); } catch (err) { msg.textContent = 'บันทึกไม่ได้: ' + err.message; e.currentTarget.disabled = false; }
        } }, ic('check', 'sm'), 'บันทึกการจับคู่'),
        el('button', { type: 'button', class: 'btn', onclick: () => dlg.close() }, 'ยกเลิก')));
    dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); dlg.showModal();
  }
  // ---------- แท็บ "ระยะทาง": ดู/แก้/เพิ่ม/ลบ ระยะทางที่บันทึกไว้ใช้คราวหน้า (เลือกสถานที่แล้วระยะทางขึ้นเอง) ----------
  function rDist(root) {
    const mem = S.settings.routeMem || {}, used = {};
    S.trips.forEach(t => { const k = routeKeyOf(t.origin, t.dest); used[k] = (used[k] || 0) + 1; });
    const namesOf = key => {
      const t = S.trips.find(x => routeKeyOf(x.origin, x.dest) === key); if (t) return [t.origin, t.dest];
      const e = (window.MAP_LIBRARY || []).find(x => routeKeyOf(x.origin, x.dest) === key); if (e) return [e.origin, e.dest];
      const [a, b] = key.split('|'); return [a, b];
    };
    const all = Object.entries(mem).map(([key, v]) => { const nm = v.o && v.d ? [v.o, v.d] : namesOf(key); return { key, o: nm[0], d: nm[1], km: v.km, fixed: !!v.fixed, used: used[key] || 0 }; });
    const nFixed = all.filter(i => i.fixed).length;
    root.append(el('div', { class: 'card small' }, el('b', {}, 'ระยะทางที่บันทึกไว้ใช้คราวหน้า'), el('div', { class: 'muted' }, 'เลือกต้นทาง/ปลายทางในฟอร์มเที่ยวแล้ว ระยะทางขึ้นเองจากรายการนี้ (ขากลับใช้ค่าเดียวกัน) · "บันทึกเอง" = ที่คุณกดบันทึกไว้ ไม่ถูกเที่ยวใหม่ทับ · "จำจากเที่ยว" = แอปจำจากเที่ยวที่คุณบันทึก'), el('div', {}, `ทั้งหมด ${all.length} เส้นทาง · บันทึกเอง ${nFixed} · จำจากเที่ยว ${all.length - nFixed}`)));
    // add a new saved distance
    const f = { o: el('input', { placeholder: 'Origin' }), d: el('input', { placeholder: 'Destination' }), km: el('input', { type: 'number', step: '0.1', min: '0', inputmode: 'decimal', placeholder: 'km' }) };
    const items = () => placeStats().map(([v, n]) => ({ v, hint: n ? `ใช้ ${n} ครั้ง` : '' }));
    root.append(el('div', { class: 'card' }, el('h3', {}, ic('plus'), ' เพิ่มระยะทางเส้นทางใหม่'),
      el('div', { class: 'lbl' }, 'ต้นทาง (Origin)', combo(f.o, items)), el('div', { class: 'lbl' }, 'ปลายทาง (Destination)', combo(f.d, items)), el('label', {}, 'ระยะทาง (km)', f.km),
      el('button', { class: 'btn primary wide', onclick: async () => {
        const o = f.o.value.trim(), d = f.d.value.trim(), km = Number(f.km.value); if (!o || !d) return toast('เลือกต้นทางและปลายทางก่อน', true); if (!(km > 0)) return toast('กรอกระยะทางก่อน', true);
        await rememberRoute(o, d, km, 0, null, true); await saveSettings(); rManage(); toast(`บันทึกแล้ว: ${o} → ${d} = ${num(km)} km`);
      } }, ic('check', 'sm'), 'บันทึกระยะทาง')));
    // list
    const q = normName(MG.q);
    root.append(el('div', { class: 'chips solo' }, [['', `ทั้งหมด (${all.length})`], ['fixed', `บันทึกเอง (${nFixed})`], ['auto', `จำจากเที่ยว (${all.length - nFixed})`]].map(([k, l]) => el('button', { class: 'chip' + (MG.df === k ? ' on' : ''), onclick: () => { MG.df = k; rManage(); } }, l))));
    root.append(el('label', {}, 'ค้นหาเส้นทาง', el('input', { type: 'search', placeholder: 'เช่น TKL, Hanwa…', value: MG.q, oninput: e => { MG.q = e.target.value; clearTimeout(rDist.t); rDist.t = setTimeout(() => { rManage(); const i = $('#v-manage input[type=search]'); i.focus(); i.setSelectionRange(i.value.length, i.value.length); }, 300); } })));
    const rows = all.filter(i => (!MG.df || (MG.df === 'fixed' ? i.fixed : !i.fixed)) && (!q || normName(i.o + i.d).includes(q))).sort((a, b) => (b.fixed - a.fixed) || (b.used - a.used) || (a.o + a.d).localeCompare(b.o + b.d));
    if (!rows.length) root.append(el('div', { class: 'card empty' }, el('div', { class: 'empty-ic' }, ic('ruler')), el('b', {}, 'ยังไม่มีระยะทางที่บันทึกไว้'), el('p', {}, 'กดปุ่ม "บันทึกระยะทางไว้ใช้คราวหน้า" ในฟอร์มเที่ยว หรือเพิ่มด้านบน')));
    rows.forEach(i => {
      const km = el('input', { type: 'number', step: '0.1', min: '0', inputmode: 'decimal', value: i.km, 'aria-label': 'ระยะทาง km' });
      root.append(el('div', { class: 'card mrow' },
        el('div', { class: 'm-top' }, el('b', {}, placeLabel(i.o), ' → ', placeLabel(i.d)), el('span', { class: 'tag ' + (i.fixed ? 'st-ok' : '') }, i.fixed ? 'บันทึกเอง' : 'จำจากเที่ยว')),
        el('div', { class: 'muted small' }, i.used ? `ใช้ในเที่ยว ${i.used} ครั้ง` : 'ยังไม่มีเที่ยวที่ใช้เส้นทางนี้'),
        el('div', { class: 'row' }, el('label', { class: 'grow' }, 'ระยะทาง (km)', km),
          el('button', { class: 'btn primary', onclick: async () => { const v = Number(km.value); if (!(v > 0)) return toast('กรอกระยะทางก่อน', true); await rememberRoute(i.o, i.d, v, 0, null, true); await saveSettings(); rManage(); toast(`บันทึกแล้ว: ${num(v)} km`); } }, ic('check', 'sm'), 'บันทึก'),
          el('button', { class: 'btn danger', onclick: async () => { if (!confirm(`ลบระยะทางที่บันทึกของ\n${i.o} → ${i.d}?\n(เที่ยวที่บันทึกไปแล้วไม่เปลี่ยน)`)) return; delete S.settings.routeMem[i.key]; await saveSettings(); rManage(); toast('ลบแล้ว'); } }, ic('trash', 'sm'), 'ลบ'))));
    });
  }

  const VF = { pending: 'รอตรวจ', verified: 'ยืนยันแล้ว', rejected: 'ไม่ถูกต้อง', used: 'ใช้อยู่ในเที่ยว', all: 'ทั้งหมด' };
  function rVerify(root) {
    const items = pairItems(), cnt = f => items.filter(f).length;
    const stat = { auto: cnt(i => i.status === 'auto'), verified: cnt(i => i.status === 'verified'), rejected: cnt(i => i.status === 'rejected') };
    root.append(el('div', { class: 'card small' }, el('b', {}, 'ตรวจการจับคู่ ชื่อเส้นทาง ↔ รูปแผนที่'),
      el('div', { class: 'muted' }, 'ระบบจับคู่ชื่อต้นทาง→ปลายทาง กับรูปแผนที่จากไฟล์อ้างอิงให้ก่อน (และเอารูปที่คุณเคยแนบเองมาด้วย) — มาตรวจทานทีหลังได้: ✓ ถ้าถูก, ✗ ถ้าไม่ใช่เส้นทางนี้ (ระบบเลิกใช้รูปนั้นและเอาออกจากเที่ยวที่ใช้อยู่)'),
      el('div', {}, `รอตรวจ ${stat.auto} · ยืนยันแล้ว ${stat.verified} · ไม่ถูกต้อง ${stat.rejected} · รวม ${items.length} คู่`)));
    root.append(el('div', { class: 'row' }, el('button', { class: 'btn primary', onclick: () => manualPairDialog() }, ic('plus'), 'จับคู่รูปกับเส้นทางเอง'), el('span', { class: 'muted small' }, 'เลือกชื่อต้นทาง/ปลายทางเอง แล้วเลือกรูปจากคลังเก่าหรือแนบรูปใหม่')));
    root.append(el('div', { class: 'chips solo' }, Object.entries(VF).map(([k, l]) => el('button', { class: 'chip' + (MG.vf === k ? ' on' : ''), onclick: () => { MG.vf = k; MG.vlimit = 20; rManage(); } }, `${l} (${k === 'all' ? items.length : k === 'used' ? cnt(i => i.used > 0) : k === 'pending' ? stat.auto : stat[k]})`))));
    const q = normName(MG.q);
    let rows = items.filter(i => (MG.vf === 'all' || (MG.vf === 'pending' && i.status === 'auto') || (MG.vf === 'used' && i.used > 0) || i.status === MG.vf) && (!q || normName(i.origin + i.dest).includes(q)));
    rows.sort((a, b) => b.used - a.used || String((b.lib || {}).date || '').localeCompare(String((a.lib || {}).date || '')));
    root.append(el('div', { class: 'row' }, el('label', { class: 'grow' }, 'ค้นหาเส้นทาง', el('input', { type: 'search', placeholder: 'เช่น TKL, Hanwa…', value: MG.q, oninput: e => { MG.q = e.target.value; clearTimeout(rVerify.t); rVerify.t = setTimeout(() => { rManage(); const i = $('#v-manage input[type=search]'); i.focus(); i.setSelectionRange(i.value.length, i.value.length); }, 300); } })),
      MG.vf === 'pending' && rows.length ? el('button', { class: 'btn primary', onclick: async () => { if (!confirm(`ยืนยันทั้งหมด ${rows.length} คู่ที่รอตรวจ?`)) return; rows.forEach(i => { pairsOf()[i.key] = Object.assign({}, pairsOf()[i.key], { status: 'verified', at: Date.now() }); }); await saveSettings(); rManage(); toast(`ยืนยัน ${rows.length} คู่แล้ว`); } }, ic('check', 'sm'), `ยืนยันทั้งหมดที่รอตรวจ (${rows.length})`) : null));
    if (!rows.length) root.append(el('div', { class: 'card empty' }, el('div', { class: 'empty-ic' }, ic('check')), el('b', {}, MG.vf === 'pending' ? 'ไม่มีคู่ที่รอตรวจ' : 'ไม่พบรายการ'), el('p', {}, 'ตรวจทานครบแล้ว หรือเปลี่ยนตัวกรองด้านบนเพื่อดูรายการอื่น')));
    rows.slice(0, MG.vlimit || 20).forEach(it => {
      const src = it.cache ? it.cache.data : 'map-library/' + encodeURIComponent(it.lib.file), title = `${it.origin} → ${it.dest}`;
      const ocrBox = el('div', { class: 'small muted' }, it.ocr ? `แผนที่ระบุ: ${it.ocr.origin || '?'} → ${it.ocr.dest || '?'}${it.ocr.km ? ' · ' + it.ocr.km + ' km' : ''}` : '');
      const file = el('input', { type: 'file', accept: 'image/*', hidden: '' });
      file.addEventListener('change', async () => {
        if (!file.files[0]) return; try {
          const img = await compress(file.files[0]); img.src = 'user'; await DB.put('imgs', { id: 'route:' + it.key, data: img.data, w: img.w, h: img.h, sig: img.sig, bytes: img.bytes, src: 'user', origin: it.origin, dest: it.dest });
          await setPair(it.key, { status: 'verified' }); autoTried.clear(); await load(); await autoPull(S.trips); rManage(); toast('ใช้รูปที่คุณแนบเองสำหรับเส้นทางนี้แล้ว');
        } catch (e) { toast('อ่านรูปไม่ได้', true); }
      });
      const st = { auto: ['รอตรวจ', 'st-wait'], verified: ['ยืนยันแล้ว', 'st-ok'], rejected: ['ไม่ถูกต้อง', 'st-bad'] }[it.status];
      root.append(el('div', { class: 'card pair' },
        el('div', { class: 'zoomwrap pairwrap' }, el('img', { class: 'pair-img', src, loading: 'lazy', alt: title, title: 'คลิกเพื่อขยาย', onclick: () => showBig(src, title) }), el('button', { type: 'button', class: 'zoombtn', title: 'ขยายดูแผนที่', 'aria-label': 'ขยายดูแผนที่', onclick: () => showBig(src, title) }, ic('zoom', 'sm'))),
        el('div', { class: 'pair-body' },
          el('div', { class: 'm-top' }, el('b', { class: 'pair-title', tabindex: '0', role: 'button', title: 'คลิกเพื่อเปลี่ยนสถานที่ของรูปนี้', onkeydown: e => { if (e.key === 'Enter') e.currentTarget.click(); }, onclick: async () => { try { manualPairDialog({ blob: await fetchBlob(src), src, origin: it.origin, dest: it.dest, replace: it }); } catch (err) { toast('โหลดรูปไม่ได้', true); } } }, placeLabel(it.origin), ' → ', placeLabel(it.dest), ' ', ic('route', 'sm')), el('span', { class: 'tag ' + st[1] }, st[0])),
          el('div', { class: 'muted small' }, (it.who === 'user' ? 'รูปที่คุณแนบเอง' : `จากไฟล์อ้างอิง · ${fmtD(it.lib.date)}`) + (it.used ? ` · ใช้ในเที่ยว ${it.used} ครั้ง` : '')),
          ocrBox,
          el('div', { class: 'row' },
            it.status !== 'verified' ? el('button', { class: 'btn primary', onclick: async () => { await setPair(it.key, { status: 'verified' }); rManage(); } }, ic('check', 'sm'), 'ถูกต้อง') : null,
            it.status !== 'rejected' ? el('button', { class: 'btn danger', onclick: async () => { if (!confirm(`รูปนี้ไม่ใช่เส้นทาง\n${title}\n\nเลิกใช้รูปนี้และเอาออกจากเที่ยวที่ใช้อยู่?`)) return; const n = await rejectPair(it); rManage(); toast(n ? `เลิกใช้รูปนี้ และเอาออกจาก ${n} เที่ยว` : 'เลิกใช้รูปนี้แล้ว'); } }, ic('x', 'sm'), 'ไม่ถูกต้อง') : null,
            it.status !== 'auto' ? el('button', { class: 'lnk', onclick: async () => { await setPair(it.key, { status: 'auto' }); rManage(); } }, 'ย้อนกลับเป็นรอตรวจ') : null),
          el('div', { class: 'row' },
            el('button', { class: 'btn', onclick: async e => { const b = e.currentTarget; b.disabled = true; ocrBox.textContent = '⏳ กำลังอ่านชื่อจากภาพ…'; try { const blob = await fetchBlob(src); const r = await readMap(blob); await setPair(it.key, { ocr: { origin: r.origin, dest: r.dest, km: r.km || null } }); ocrBox.textContent = `แผนที่ระบุ: ${r.origin || '?'} → ${r.dest || '?'}${r.km ? ' · ' + r.km + ' km' : ''}`; } catch (err) { ocrBox.textContent = '⚠ ' + ocrErr(err); } b.disabled = false; } }, ic('info', 'sm'), 'อ่านชื่อจากภาพ'),
            el('button', { class: 'btn', onclick: () => file.click() }, ic('map', 'sm'), 'ใช้รูปของฉันแทน'), el('button', { class: 'btn', onclick: async () => { try { manualPairDialog({ blob: await fetchBlob(src), src }); } catch (e) { toast('โหลดรูปไม่ได้', true); } } }, ic('route', 'sm'), 'ใช้รูปนี้กับเส้นทางอื่น'), file))));
    });
    if (rows.length > (MG.vlimit || 20)) root.append(el('button', { class: 'btn wide', onclick: () => { MG.vlimit = (MG.vlimit || 20) + 20; rManage(); } }, `แสดงเพิ่ม (เหลือ ${rows.length - (MG.vlimit || 20)})`));
  }

  // ---------- วันที่แสดงเป็น dd/mm/yyyy เสมอ (ช่องวันที่ของเบราว์เซอร์แสดงตามภาษาเครื่อง จึงซ้อนข้อความ dd/mm/yyyy ทับ — ค่าจริงยังเป็น yyyy-mm-dd) ----------
  function enhanceDates(root) {
    if (!root || !root.querySelectorAll) return;
    root.querySelectorAll('input[type=date]:not([data-dd])').forEach(inp => {
      inp.dataset.dd = '1'; if (!inp.parentNode) return;
      const wrap = el('span', { class: 'dfield' }), txt = el('span', { class: 'dtext' }), desc = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      inp.parentNode.insertBefore(wrap, inp); wrap.append(inp, txt);
      const fmt = v => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v || ''); return m ? `${m[3]}/${m[2]}/${m[1]}` : 'วว/ดด/ปปปป'; };
      const upd = () => { const v = desc.get.call(inp); txt.textContent = fmt(v); txt.classList.toggle('empty', !v); };
      Object.defineProperty(inp, 'value', { get() { return desc.get.call(this); }, set(v) { desc.set.call(this, v); upd(); }, configurable: true });
      inp.addEventListener('input', upd); inp.addEventListener('change', upd); upd();
    });
  }
  // ---------- Preview PDF: ตัวอย่างหน้าตาฟอร์ม + แผนที่ (พิมพ์/บันทึกเป็น PDF จากเบราว์เซอร์ได้) ----------
  function previewPdf(all, latest, ids) {                                                    // latest = true: เฉพาะแท็ปล่าสุด (สัปดาห์ล่าสุด) แล้วเปิดหน้าต่างพิมพ์/บันทึกเป็น PDF ให้เลย
    let ps = plan(all); if (ids) ps = ps.filter(p => ids.has(p.id)); if (latest) ps = ps.slice(-1); if (!ps.length) return toast('ยังไม่มีรายการเดินทางให้ดูตัวอย่าง', true);
    const dmy = d => { const [y, m, dd] = d.split('-').map(Number); return `${String(dd).padStart(2, '0')}-${MON[m - 1]}-${String(y).slice(2)}`; };
    const DEN = CarMileXlsx.TOLL, sets = [];
    ps.forEach(per => {
      const trips = per.trips, km = sumKm(trips);
      const rows = []; for (let i = 0; i < CarMileXlsx.MAX_ROWS; i++) { const t = trips[i]; rows.push(el('tr', {}, el('td', { class: 'c' }, t ? dmy(t.date) : ''), el('td', { class: 'c' }, t ? xlName(t.origin) : ''), el('td', { class: 'c' }, t ? '-' : ''), el('td', { class: 'c' }, t ? xlName(t.dest) : ''), el('td', { class: 'c' }, t ? String(num(t.km)) : ''), DEN.map(() => el('td', { class: 'tc' })), el('td', { class: 'c' }, t ? '-' : ''))); }
      sets.push(el('section', { class: 'pv-page pv-form' },
        el('div', { class: 'pv-appdate' }, `Application Date: ${dmy(iso(new Date()))}`), el('h2', {}, 'Application for Car Mileage Claim'),
        el('div', { class: 'pv-who' }, el('div', {}, 'Applicant Name with Signature : ', el('u', {}, S.settings.name || '')), el('div', {}, 'Car no : ', el('u', {}, S.settings.carNo || ''))),
        el('table', {}, el('colgroup', {}, ['cd', 'co', 'cm', 'cx', 'ck'].map(c => el('col', { class: c })), DEN.map(() => el('col', { class: 'ct' })), el('col', { class: 'cs' })), el('thead', {}, el('tr', {}, el('th', { rowspan: '2' }, 'Date'), el('th', { colspan: '3' }, 'Route'), el('th', { rowspan: '2' }, 'Travelled (km)'), el('th', { colspan: String(DEN.length) }, 'Toll Fee (Baht)'), el('th', { rowspan: '2' }, 'Total')),
          el('tr', {}, el('th', {}, 'Origin'), el('th', {}, '-'), el('th', {}, 'Destination'), DEN.map(d => el('th', { class: 'tc' }, String(d))))), el('tbody', {}, rows)),
        el('div', { class: 'pv-tot' }, el('span', {}, `(A) : ${num(km)}`), el('span', {}, '(B) : -')),
        el('div', { class: 'pv-sign' }, el('div', {}, 'Head Office'), el('div', { class: 'pv-boxes' }, ['Pres. / G.M.', 'Manager(s)', 'ADM'].map(x => el('div', {}, x))))));
      const days = {}; trips.forEach(t => (days[t.date] = days[t.date] || []).push(t)); const keys = Object.keys(days).sort(), bands = [];
      const dayBlock = d => el('div', { class: 'pv-day' }, el('div', { class: 'pv-dh' }, dmy(d).replace(/-(\d\d)$/, ' $1').replace('-', ' ')),
        days[d].map((t, i) => el('div', { class: 'pv-rt' }, `${i + 1}  ${xlName(t.origin)}  -  ${xlName(t.dest)}`)),
        el('div', { class: 'pv-imgs' }, days[d].map(t => S.imgInfo[t.id] ? el('img', { src: S.imgInfo[t.id].data, alt: '' }) : el('div', { class: 'pv-noimg' }, 'NO MAP IMAGE'))));
      for (let i = 0; i < keys.length; i += 2) bands.push(el('div', { class: 'pv-band' }, keys.slice(i, i + 2).map(dayBlock)));
      sets.push(el('section', { class: 'pv-page pv-map' }, el('div', { class: 'pv-mt' }, `Map ${per.no} · ${CarMileXlsx.periodName(per)}`), bands));
    });
    const ov = el('div', { id: 'pv' }, el('div', { class: 'pv-bar' }, el('div', {}, el('b', {}, 'Preview PDF'), el('span', { class: 'muted small' }, '  ตัวอย่างโดยประมาณ — ไฟล์ Excel จริงอาจต่างเล็กน้อย')),
      el('div', { class: 'row', style: 'margin:0' }, el('button', { class: 'btn primary', onclick: doPrint }, ic('download', 'sm'), 'พิมพ์ / บันทึกเป็น PDF'), el('button', { class: 'btn', onclick: () => ov.remove() }, ic('x', 'sm'), 'ปิด'))), sets);
    const oldTitle = document.title, fname = `Car Mile Map ${ps[ps.length - 1].no} ${CarMileXlsx.periodName(ps[ps.length - 1])}`;
    function doPrint() { document.title = fname; window.addEventListener('afterprint', () => { document.title = oldTitle; }, { once: true }); window.print(); }
    document.body.append(ov); ov.scrollTop = 0;
    if (latest) setTimeout(doPrint, 600);                                              // รอรูปโหลดก่อนเปิดหน้าต่างพิมพ์ (เลือก "บันทึกเป็น PDF")
  }
  // ---------- หน้าตาแอป: รูปแบบ (ดั้งเดิม = ค่าเริ่มต้น / ทันสมัย) + โหมดสี (ตามระบบ / สว่าง / มืด) ----------
  const darkMQ = matchMedia('(prefers-color-scheme: dark)');
  const lsGet = k => { try { return localStorage.getItem(k); } catch (e) { return null; } };
  const lsSet = (k, v) => { try { if (v == null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) {} };
  function applyTheme(t) { if (t) document.documentElement.dataset.theme = t; else delete document.documentElement.dataset.theme; const b = $('#themebtn'); if (b) b.replaceChildren(ic((t ? t === 'dark' : darkMQ.matches) ? 'sun' : 'moon')); }
  function applySkin(k) { if (k) document.documentElement.dataset.skin = k; else delete document.documentElement.dataset.skin; const m = document.querySelector('meta[name=theme-color]'); if (m) m.content = ({ checkin: '#0f172a', aqua: '#96cbcf' })[k] || '#0a7a6f'; }
  function applyUI(u) { u = u === 'modern' ? 'modern' : 'classic'; $('#css-classic').disabled = u !== 'classic'; $('#css-modern').disabled = u !== 'modern'; document.documentElement.dataset.ui = u; }
  async function boot() {
    document.querySelectorAll('nav button').forEach(b => b.addEventListener('click', () => show(b.dataset.v)));
    // คลิกที่ไหนก็ได้ในช่องวันที่ = เปิดปฏิทิน (คลิกที่ไอคอนปฏิทินของเบราว์เซอร์เปิดเอง)
    document.addEventListener('click', e => { const i = e.target.closest && e.target.closest('input[type=date]'); if (!i || i.disabled || i.readOnly || typeof i.showPicker !== 'function') return; if (e.offsetX > i.clientWidth - 44) return; try { i.showPicker(); } catch (err) {} });
    enhanceDates(document); new MutationObserver(ms => ms.forEach(m => m.addedNodes.forEach(n => { if (n.nodeType === 1) enhanceDates(n.matches && n.matches('input[type=date]') ? n.parentNode : n); }))).observe(document.body, { childList: true, subtree: true });
    applyUI(lsGet('cm_ui') || 'classic'); applyTheme(lsGet('cm_theme')); applySkin(lsGet('cm_skin'));
    $('#themebtn').addEventListener('click', () => { const next = ((document.documentElement.dataset.theme || (darkMQ.matches ? 'dark' : 'light')) === 'dark') ? 'light' : 'dark'; lsSet('cm_theme', next); applyTheme(next); if (S.view === 'settings') rSettings(); });
    const paintSync = () => { const b = $('#syncbtn'); b.hidden = !Sync.enabled; if (!Sync.enabled) return; const st = Sync.status.state; b.replaceChildren(el('span', { class: 'dot ' + st }), (st === 'busy' && Sync.status.pct != null ? `กำลังส่ง ${Sync.status.pct}%` : ({ ok: 'ซิงก์แล้ว', busy: 'กำลังส่ง…', sick: 'ซิงก์ผิดพลาด', off: 'ยังไม่ล็อกอิน' })[st]) || 'ซิงก์'); };
    await load(); await autoPull(S.trips);
    Sync.onChange(() => { if (S.view === 'settings') rSettings(); paintSync(); }); paintSync();
    $('#syncbtn').addEventListener('click', () => show('settings'));
    show('trips');
    Sync.init(async () => { await load(); render(); });
    if ('serviceWorker' in navigator && location.protocol !== 'file:') {
      const had = !!navigator.serviceWorker.controller;
      navigator.serviceWorker.register('sw.js').catch(() => {});
      navigator.serviceWorker.addEventListener('controllerchange', () => { if (had && !window.__swReloaded) { window.__swReloaded = true; location.reload(); } });   // อัปเดตเวอร์ชันใหม่ → โหลดหน้าใหม่ให้เอง
    }
  }
  boot();
})();
