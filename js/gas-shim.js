/* =====================================================================
 * gas-shim.js — ตัวแปลงจาก Google Apps Script → Supabase
 *
 *  - google.script.run.xxx()  → เรียกฟังก์ชันใน server.js (ตรรกะเดิมจาก Code.gs)
 *  - SpreadsheetApp            → อ่าน/เขียนตาราง sheet_rows ใน Supabase
 *  - การเขียนทั้งหมดของ 1 คำสั่ง ส่งเป็นชุดเดียวผ่าน RPC apply_ops (ทรานแซกชันเดียว)
 *  - ผู้ใช้งาน/รหัสผ่าน ใช้ Supabase Auth
 * ===================================================================== */
(function () {
  'use strict';

  const CFG = window.CLINIC_CONFIG || {};
  if (!CFG.SUPABASE_URL || !CFG.SUPABASE_ANON_KEY || CFG.SUPABASE_URL.indexOf('YOUR-') !== -1) {
    console.error('ยังไม่ได้ตั้งค่า config.js (SUPABASE_URL / SUPABASE_ANON_KEY)');
  }
  const SB = window.supabase.createClient(CFG.SUPABASE_URL, CFG.SUPABASE_ANON_KEY, {
    auth: { persistSession: true, autoRefreshToken: true, storageKey: 'clinic-auth' }
  });
  window.sb = SB;

  const LOGIN_DOMAIN = '@clinic.local';
  const PAGE_SIZE = 1000;
  const CACHE_MS = 1500;
  // ชีตที่ระบบเดิม "เพิ่มอย่างเดียว" ไม่ต้องโหลดทั้งชีตทุกครั้ง
  const APPEND_ONLY = { AuditLogs: true, Deleted: true };

  // ถ้าไม่มี session ของ Supabase ให้ล้างสถานะ "เข้าสู่ระบบแล้ว" ของหน้าเว็บเดิม
  try {
    if (!localStorage.getItem('clinic-auth')) {
      localStorage.removeItem('isLoggedIn');
      localStorage.removeItem('currentUser');
    }
  } catch (e) { /* ignore */ }

  // ------------------------------------------------------------------
  // แปลงค่าไป/กลับ JSON (วันที่เก็บเป็น {"$d": ISO})
  // ------------------------------------------------------------------
  function normalizeIn(v) {
    if (v === undefined || v === null) return '';
    if (typeof v === 'string' && v.charAt(0) === "'") return v.slice(1); // Sheets ไม่เก็บ ' นำหน้า
    if (typeof v === 'number' && !isFinite(v)) return '';
    return v;
  }
  function enc(v) {
    if (v instanceof Date) return isNaN(v.getTime()) ? '' : { $d: v.toISOString() };
    if (v === undefined || v === null) return '';
    if (typeof v === 'object') return String(v);
    return v;
  }
  function dec(v) {
    if (v && typeof v === 'object' && typeof v.$d === 'string') return new Date(v.$d);
    return v;
  }

  // ------------------------------------------------------------------
  // โหลดข้อมูลชีตจาก Supabase (แบ่งหน้า 1000 แถว)
  // ------------------------------------------------------------------
  const fetchCache = {};
  function fetchSheet(name) {
    const c = fetchCache[name];
    if (c && Date.now() - c.time < CACHE_MS) return c.promise;
    const p = (async () => {
      let all = [];
      for (let from = 0; ; from += PAGE_SIZE) {
        const { data, error } = await SB.from('sheet_rows').select('id,data')
          .eq('sheet', name).order('id', { ascending: true }).range(from, from + PAGE_SIZE - 1);
        if (error) throw new Error(error.message);
        all = all.concat(data);
        if (data.length < PAGE_SIZE) break;
      }
      return all;
    })();
    fetchCache[name] = { time: Date.now(), promise: p };
    p.catch(() => { delete fetchCache[name]; });
    return p;
  }
  function invalidateCache() { Object.keys(fetchCache).forEach(k => delete fetchCache[k]); }

  // ------------------------------------------------------------------
  // จำลอง SpreadsheetApp (ทำงานแบบ synchronous บนข้อมูลที่โหลดมาแล้ว)
  // ------------------------------------------------------------------
  let HEADERS = {};
  let ctx = null;      // บริบทของคำสั่งที่กำลังทำงาน
  let tmpSeq = 0;

  function chainable(target) {
    return new Proxy(target, {
      get(t, prop) {
        if (prop in t) return t[prop];
        if (typeof prop === 'symbol') return undefined;
        return function () { return chainable(t); }; // setFontWeight / setBackground / ... = no-op
      }
    });
  }

  function Sheet(name, rows, loaded) {
    this.name = name;
    this.rows = rows;     // [{id, k, data:[...]}]
    this.loaded = loaded;
  }
  Sheet.prototype.headers = function () { return (HEADERS[this.name] || []).slice(); };
  Sheet.prototype.width = function () {
    let w = this.headers().length;
    for (const r of this.rows) if (r.data.length > w) w = r.data.length;
    return Math.max(w, 1);
  };
  Sheet.prototype.touchRead = function () {
    if (!this.loaded && !APPEND_ONLY[this.name]) ctx.missing.add(this.name);
  };
  Sheet.prototype.getName = function () { return this.name; };
  Sheet.prototype.getLastRow = function () { this.touchRead(); return this.rows.length + 1; };
  Sheet.prototype.getLastColumn = function () { return this.width(); };
  Sheet.prototype.getMaxRows = function () { return this.rows.length + 1; };
  Sheet.prototype.getDataRange = function () { this.touchRead(); return makeRange(this, 1, 1, this.rows.length + 1, this.width()); };
  Sheet.prototype.getRange = function (r, c, nr, nc) {
    if (typeof r === 'string') throw new Error('A1 notation ไม่รองรับ: ' + r);
    return makeRange(this, r, c, nr || 1, nc || 1);
  };
  Sheet.prototype.appendRow = function (arr) {
    const row = { id: null, k: 't' + (++tmpSeq), data: (arr || []).map(normalizeIn) };
    this.rows.push(row);
    ctx.ops.push({ t: 'i', s: this.name, row: row });
    return this;
  };
  Sheet.prototype.deleteRow = function (r) {
    const idx = r - 2;
    if (idx < 0 || idx >= this.rows.length) return this;
    const row = this.rows.splice(idx, 1)[0];
    if (row.id) ctx.ops.push({ t: 'd', id: row.id });
    else ctx.ops = ctx.ops.filter(o => o.row !== row);
    return this;
  };
  ['insertColumnAfter', 'insertColumnBefore', 'setFrozenRows', 'autoResizeColumns', 'setColumnWidth', 'clearContents']
    .forEach(m => { Sheet.prototype[m] = function () { return this; }; });

  function cellValue(sheet, rowNum, colNum) {
    if (rowNum === 1) { const h = sheet.headers(); return colNum - 1 < h.length ? h[colNum - 1] : ''; }
    const row = sheet.rows[rowNum - 2];
    if (!row) return '';
    const v = row.data[colNum - 1];
    return v === undefined || v === null ? '' : v;
  }
  function setCell(sheet, rowNum, colNum, v) {
    if (rowNum === 1) return; // หัวตารางคงที่ตาม SHEET_HEADERS
    const row = sheet.rows[rowNum - 2];
    if (!row) return;
    while (row.data.length < colNum) row.data.push('');
    row.data[colNum - 1] = normalizeIn(v);
    if (row.id) ctx.ops.push({ t: 'u', id: row.id, c: colNum - 1, row: row });
  }
  function makeRange(sheet, r, c, nr, nc) {
    return chainable({
      getValues() {
        if (r === 1 && nr > 1) sheet.touchRead();
        const out = [];
        for (let i = 0; i < nr; i++) {
          const line = [];
          for (let j = 0; j < nc; j++) line.push(cellValue(sheet, r + i, c + j));
          out.push(line);
        }
        return out;
      },
      getValue() { return cellValue(sheet, r, c); },
      getDisplayValue() { return String(cellValue(sheet, r, c)); },
      setValue(v) {
        for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) setCell(sheet, r + i, c + j, v);
        return chainable(this);
      },
      setValues(vals) {
        for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) setCell(sheet, r + i, c + j, vals[i] && vals[i][j]);
        return chainable(this);
      },
      getRow() { return r; },
      getNumRows() { return nr; }
    });
  }

  const SpreadsheetAppShim = {
    getActiveSpreadsheet() { return SpreadsheetShim; },
    flush() {}
  };
  const SpreadsheetShim = {
    getSheetByName(name) {
      if (!ctx.sheets[name]) {
        if (!HEADERS[name]) return null;
        ctx.sheets[name] = new Sheet(name, [], false);
      }
      return ctx.sheets[name];
    },
    insertSheet(name) { return this.getSheetByName(name) || (ctx.sheets[name] = new Sheet(name, [], true)); },
    getSheets() { return Object.values(ctx.sheets); },
    deleteSheet() {},
    getId() { return 'supabase'; }
  };

  // ------------------------------------------------------------------
  // Utilities / LockService / DriveApp / อื่นๆ
  // ------------------------------------------------------------------
  const bkkFmt = new Intl.DateTimeFormat('en-GB', {
    timeZone: 'Asia/Bangkok', year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23'
  });
  const UtilitiesShim = {
    formatDate(date, tz, fmt) {
      const d = date instanceof Date ? date : new Date(date);
      if (isNaN(d.getTime())) throw new Error('Invalid date');
      const p = {};
      bkkFmt.formatToParts(d).forEach(x => { p[x.type] = x.value; });
      const map = { yyyy: p.year, yy: String(p.year).slice(-2), MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, ss: p.second };
      return String(fmt).replace(/yyyy|yy|MM|dd|HH|mm|ss/g, t => map[t]);
    },
    newBlob(content, mime, name) {
      const blob = {
        html: String(content), name: name || '',
        getAs() { return blob; },
        setName(n) { blob.name = n; return blob; },
        getName() { return blob.name; },
        getDataAsString() { return blob.html; }
      };
      return blob;
    },
    computeDigest() { return []; },
    DigestAlgorithm: { SHA_256: 'SHA_256' },
    Charset: { UTF_8: 'UTF_8' },
    sleep() {}
  };
  const LockServiceShim = {
    getScriptLock() { return { waitLock() {}, tryLock() { return true; }, releaseLock() {}, hasLock() { return true; } }; }
  };
  function reportUrl(caseId) {
    const base = location.href.replace(/[^/]*([?#].*)?$/, '');
    return base + 'report.html?case=' + encodeURIComponent(caseId);
  }
  const folderShim = {
    createFile(blob) {
      if (blob && blob.html !== undefined) ctx.report = blob.html;
      return { getUrl() { return reportUrl(ctx.args[0]); }, getId() { return 'report-' + ctx.args[0]; }, setSharing() {} };
    },
    createFolder() { return folderShim; }
  };
  const DriveAppShim = {
    getFoldersByName() { return { hasNext() { return true; }, next() { return folderShim; } }; },
    getRootFolder() { return folderShim; },
    createFile() { return folderShim.createFile({}); },
    Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK', ANYONE: 'ANYONE' },
    Permission: { VIEW: 'VIEW', EDIT: 'EDIT' }
  };
  const MimeTypeShim = { HTML: 'text/html', PDF: 'application/pdf' };
  const UrlFetchAppShim = { fetch() { return { getResponseCode() { return 200; }, getContentText() { return ''; } }; } };
  const HtmlServiceShim = { XFrameOptionsMode: {} };

  // ------------------------------------------------------------------
  // โหลดตรรกะเดิม (server.js)
  // ------------------------------------------------------------------
  const SERVER = window.GAS_SERVER(SpreadsheetAppShim, UtilitiesShim, LockServiceShim, DriveAppShim,
    MimeTypeShim, UrlFetchAppShim, HtmlServiceShim);
  HEADERS = SERVER.SHEET_HEADERS;
  const FN = SERVER.functions;
  const SHEET_NAMES = Object.keys(HEADERS);

  // วิเคราะห์ว่าแต่ละฟังก์ชันต้องใช้ชีตไหน (จากชื่อชีตในโค้ด + ฟังก์ชันที่เรียกต่อ)
  const FN_NAMES = Object.keys(FN);
  const FN_SRC = {};
  FN_NAMES.forEach(n => { FN_SRC[n] = FN[n].toString(); });
  const depCache = {};
  function sheetsFor(name) {
    if (depCache[name]) return depCache[name];
    const out = new Set();
    const seen = new Set([name]);
    const queue = [name];
    while (queue.length) {
      const src = FN_SRC[queue.shift()] || '';
      SHEET_NAMES.forEach(s => { if (src.indexOf('"' + s + '"') !== -1) out.add(s); });
      FN_NAMES.forEach(other => {
        if (!seen.has(other) && new RegExp('\\b' + other + '\\s*\\(').test(src)) { seen.add(other); queue.push(other); }
      });
    }
    if (name !== 'getAuditLogs') out.delete('AuditLogs');
    out.delete('Deleted');
    depCache[name] = out;
    return out;
  }

  async function hasSession() {
    const { data } = await SB.auth.getSession();
    return !!(data && data.session);
  }

  let sessionWarned = false;
  function handleExpiredSession() {
    if (sessionWarned) return;
    sessionWarned = true;
    try { localStorage.removeItem('isLoggedIn'); localStorage.removeItem('currentUser'); } catch (e) {}
    if (window.Swal) {
      Swal.fire({ icon: 'warning', title: 'หมดเวลาการใช้งาน', text: 'กรุณาเข้าสู่ระบบใหม่อีกครั้ง', confirmButtonText: 'ตกลง' })
        .then(() => location.reload());
    } else {
      location.reload();
    }
  }

  /**
   * รันฟังก์ชันเดิม: โหลดชีตที่ต้องใช้ → รันแบบ synchronous → บันทึกการเปลี่ยนแปลงชุดเดียว
   * options.dryRun = true → ไม่บันทึกอะไร (ใช้ตอนสร้างหน้ารายงาน)
   */
  async function runServer(name, args, options) {
    options = options || {};
    if (!FN[name]) throw new Error('ไม่พบฟังก์ชันฝั่งเซิร์ฟเวอร์: ' + name);
    if (!(await hasSession())) { handleExpiredSession(); throw new Error('ยังไม่ได้เข้าสู่ระบบ'); }

    const need = new Set(sheetsFor(name));
    for (let attempt = 0; attempt < 4; attempt++) {
      const names = Array.from(need);
      const fetched = await Promise.all(names.map(fetchSheet));
      const sheets = {};
      names.forEach((n, i) => {
        sheets[n] = new Sheet(n, fetched[i].map(r => ({ id: r.id, k: null, data: (r.data || []).map(dec) })), true);
      });

      ctx = { sheets: sheets, ops: [], missing: new Set(), args: args, report: null };
      let result;
      const myCtx = ctx;
      try {
        result = FN[name].apply(null, args);
      } finally {
        ctx = null;
      }

      if (myCtx.missing.size > 0) {           // วิเคราะห์ไม่ครบ → โหลดเพิ่มแล้วรันใหม่
        myCtx.missing.forEach(s => { need.add(s); depCache[name].add(s); });
        continue;
      }

      if (!options.dryRun && myCtx.ops.length > 0) {
        const payload = myCtx.ops.map(o => {
          if (o.t === 'i') return { t: 'i', s: o.s, k: o.row.k, d: o.row.data.map(enc) };
          if (o.t === 'u') return { t: 'u', id: o.id, c: o.c, v: enc(o.row.data[o.c]) };
          return { t: 'd', id: o.id };
        });
        const { error } = await SB.rpc('apply_ops', { ops: payload });
        invalidateCache();
        if (error) throw new Error(error.message);
      }
      if (options.capture) return { result: result, report: myCtx.report };
      // google.script.run ส่งค่ากลับแบบ JSON (วันที่กลายเป็นข้อความ)
      return result === undefined ? null : JSON.parse(JSON.stringify(result));
    }
    throw new Error('โหลดข้อมูลไม่ครบ: ' + name);
  }

  // ------------------------------------------------------------------
  // ฟังก์ชันที่ต้องทำงานกับ Supabase Auth โดยตรง (แทนของเดิม)
  // ------------------------------------------------------------------
  function loginEmail(username) {
    const u = String(username || '').trim();
    return u.indexOf('@') !== -1 ? u.toLowerCase() : u.toLowerCase() + LOGIN_DOMAIN;
  }

  async function writeAudit(user, action, module, recordId, desc) {
    try {
      await SB.rpc('apply_ops', { ops: [{ t: 'i', s: 'AuditLogs', k: 'a', d: [
        { $d: new Date().toISOString() }, user.username || '-', user.role || '-', action, module, recordId || '-', desc || '' ] }] });
    } catch (e) { /* Viewer ไม่มีสิทธิ์เขียน */ }
  }

  const OVERRIDES = {
    async loginUser(username, password) {
      const { error } = await SB.auth.signInWithPassword({ email: loginEmail(username), password: String(password || '') });
      if (error) return { success: false, message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง', errorCode: 'INVALID_CREDENTIALS' };
      const { data: row, error: pErr } = await SB.rpc('my_profile');
      if (pErr || !row) {
        await SB.auth.signOut();
        return { success: false, message: 'บัญชีนี้ยังไม่มีข้อมูลผู้ใช้งานในระบบ กรุณาติดต่อผู้ดูแล', errorCode: 'NO_PROFILE' };
      }
      if (String(row[7] || '') !== 'Active') {
        await SB.auth.signOut();
        return { success: false, message: 'บัญชีผู้ใช้นี้ถูกระงับการใช้งาน', errorCode: 'USER_INACTIVE' };
      }
      sessionWarned = false;
      const userInfo = {
        userId: row[0], username: row[1], fullName: row[3], role: row[4],
        email: row[5] || '', phone: row[6] || '', profilePic: row[11] || '',
        forceChange: String(row[8]).toUpperCase() === 'TRUE'
      };
      writeAudit(userInfo, 'LOGIN', 'Auth', userInfo.userId, 'User logged in successfully');
      return { success: true, message: 'เข้าสู่ระบบสำเร็จ', data: userInfo };
    },

    async updatePassword(userId, newPassword) {
      if (String(newPassword || '').length < 6) return { success: false, message: 'รหัสผ่านต้องมีอย่างน้อย 6 ตัวอักษร' };
      const { error } = await SB.auth.updateUser({ password: String(newPassword) });
      if (error) return { success: false, message: 'เปลี่ยนรหัสผ่านไม่สำเร็จ: ' + error.message };
      await SB.rpc('clear_force_change');
      return { success: true, message: 'เปลี่ยนรหัสผ่านเรียบร้อยแล้ว' };
    },

    async saveUserData(formData, actionUser) {
      const { error } = await SB.rpc('admin_save_user', {
        p_user_id: formData.userId || '', p_username: String(formData.username || '').trim(),
        p_fullname: formData.fullName || '', p_role: formData.role || 'Viewer',
        p_email: formData.email || '', p_phone: formData.phone || '', p_default_password: '123456'
      });
      if (error) return { success: false, message: error.message };
      writeAudit(actionUser || {}, formData.userId ? 'UPDATE' : 'CREATE', 'Users', formData.userId || formData.username, formData.userId ? 'Updated user details' : 'Created new user');
      return { success: true, message: formData.userId ? 'บันทึกข้อมูลผู้ใช้สำเร็จ' : 'สร้างผู้ใช้สำเร็จ (รหัสผ่านเริ่มต้น 123456 และต้องเปลี่ยนเมื่อเข้าสู่ระบบครั้งแรก)' };
    },

    async toggleUserStatus(userId, currentStatus, actionUser) {
      const newStatus = currentStatus === 'Active' ? 'Inactive' : 'Active';
      const { error } = await SB.rpc('admin_set_user_status', { p_user_id: userId, p_status: newStatus });
      if (error) return { success: false, message: error.message };
      writeAudit(actionUser || {}, 'STATUS_CHANGE', 'Users', userId, 'Changed status to ' + newStatus);
      return { success: true, message: 'ปรับสถานะสำเร็จ' };
    },

    async resetUserPassword(userId, actionUser) {
      const { error } = await SB.rpc('admin_reset_password', { p_user_id: userId, p_password: '123456' });
      if (error) return { success: false, message: error.message };
      writeAudit(actionUser || {}, 'RESET_PASS', 'Users', userId, 'Password reset by admin');
      return { success: true, message: 'รีเซ็ตรหัสผ่านเป็น 123456 สำเร็จ' };
    },

    async updateMyProfile(userId, profileData) {
      const { error } = await SB.rpc('update_my_profile', {
        p_fullname: profileData.fullName || '', p_email: profileData.email || '-', p_phone: profileData.phone || '-'
      });
      if (error) return { success: false, message: error.message };
      return { success: true, message: 'อัปเดตโปรไฟล์สำเร็จ' };
    },

    async setupSystem() { return { success: true }; },
    async authorizeDrive() { return { success: true }; },
    async forceAuth() { return { success: true }; }
  };

  async function callServer(name, args) {
    if (OVERRIDES[name]) return OVERRIDES[name].apply(null, args);
    return runServer(name, args);
  }

  // ------------------------------------------------------------------
  // google.script.run (รูปแบบการเรียกเหมือนเดิมทุกประการ)
  // ------------------------------------------------------------------
  function makeRunner(success, failure, userObj) {
    return new Proxy({}, {
      get(_, prop) {
        if (prop === 'withSuccessHandler') return fn => makeRunner(fn, failure, userObj);
        if (prop === 'withFailureHandler') return fn => makeRunner(success, fn, userObj);
        if (prop === 'withUserObject') return obj => makeRunner(success, failure, obj);
        if (typeof prop !== 'string') return undefined;
        return function () {
          const args = Array.prototype.slice.call(arguments);
          callServer(prop, args).then(
            res => { if (success) success(res, userObj); },
            err => {
              console.error('[' + prop + ']', err);
              const e = err instanceof Error ? err : new Error(String(err));
              if (failure) failure(e, userObj);
              else if (window.Swal && !/ยังไม่ได้เข้าสู่ระบบ/.test(e.message)) Swal.fire('ระบบขัดข้อง', e.message, 'error');
            });
        };
      }
    });
  }

  window.google = window.google || {};
  window.google.script = { run: makeRunner(null, null, undefined) };

  // ใช้ในหน้า report.html
  window.ClinicBackend = {
    sb: SB,
    hasSession: hasSession,
    async renderReport(caseId) {
      const out = await runServer('generatePDFReport', [caseId], { dryRun: true, capture: true });
      if (!out.report) throw new Error((out.result && out.result.message) || 'ไม่สามารถสร้างใบรายงานผลได้');
      return out.report;
    }
  };
})();
