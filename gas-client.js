/**
 * TWP nex — Resilient GAS Client, Startup Health Check, Offline Queue & PDPA Modal
 * Version: v2.1.0 (2026-12-20) | Entity: ENT-TWP
 */
(function () {
  const CFG = window.TWP_APP_CONFIG || {};
  const LS_QUEUE = (CFG.LS_PREFIX || 'twp_') + 'offline_queue_v1';
  const SS_TOKEN = (CFG.LS_PREFIX || 'twp_') + 'teacher_session_token';

  function escapeHtml(str) {
    return String(str === undefined || str === null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function generateRequestId(prefix) {
    return (prefix || 'REQ') + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8);
  }

  function parseSemver(v) {
    const parts = String(v || '0.0.0').replace(/^v/i, '').split('.').map(n => parseInt(n, 10) || 0);
    return [parts[0] || 0, parts[1] || 0, parts[2] || 0];
  }

  function isRemoteNewer(remoteVer, localVer) {
    const r = parseSemver(remoteVer);
    const l = parseSemver(localVer);
    for (let i = 0; i < 3; i++) {
      if (r[i] > l[i]) return true;
      if (r[i] < l[i]) return false;
    }
    return false;
  }

  async function fetchWithTimeout(url, options, timeoutMs) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs || 30000);
    try {
      const res = await fetch(url, Object.assign({}, options || {}, { signal: controller.signal }));
      const text = await res.text();
      if (text.trim().startsWith('<') || (res.url && res.url.includes('accounts.google.com'))) {
        const err = new Error('การเข้าถึง Google Apps Script ถูกปฏิเสธ (กรุณาตั้งค่า Access: Anyone)');
        err.code = 'ERR_GAS_ACCESS_DENIED';
        throw err;
      }
      try {
        return JSON.parse(text);
      } catch (parseErr) {
        const err = new Error('ข้อมูลตอบกลับจากเซิร์ฟเวอร์ไม่ถูกต้อง (ERR_INVALID_JSON)');
        err.code = 'ERR_INVALID_JSON';
        throw err;
      }
    } catch (err) {
      if (err && err.name === 'AbortError') {
        const te = new Error('การเชื่อมต่อหมดเวลา (ERR_TIMEOUT) กรุณาลองใหม่อีกครั้ง');
        te.code = 'ERR_TIMEOUT';
        throw te;
      }
      throw err;
    } finally {
      clearTimeout(timer);
    }
  }

  function getActiveGasUrl() {
    if (typeof googleAppsScriptUrl !== 'undefined' && googleAppsScriptUrl) return googleAppsScriptUrl;
    return CFG.DEFAULT_GAS_URL || '';
  }

  function getTeacherToken() {
    try { return sessionStorage.getItem(SS_TOKEN) || ''; } catch (e) { return ''; }
  }

  function setTeacherToken(token) {
    try {
      if (token) sessionStorage.setItem(SS_TOKEN, token);
      else sessionStorage.removeItem(SS_TOKEN);
    } catch (e) {
      console.warn('Session token storage unavailable:', e && e.message);
    }
  }

  async function post(action, payload, timeoutMs) {
    const url = getActiveGasUrl();
    if (!url) {
      const err = new Error('ยังไม่ได้ตั้งค่า Google Apps Script URL');
      err.code = 'ERR_NO_URL';
      throw err;
    }
    const body = Object.assign({
      action: action,
      entityId: CFG.ENTITY_ID || 'ENT-TWP',
      gradeLevel: CFG.GRADE_LEVEL || '',
      requestId: (payload && payload.requestId) || generateRequestId('POST'),
      token: getTeacherToken()
    }, payload || {});

    return fetchWithTimeout(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(body)
    }, timeoutMs || 30000);
  }

  async function get(action, params, timeoutMs) {
    const url = getActiveGasUrl();
    if (!url) {
      const err = new Error('ยังไม่ได้ตั้งค่า Google Apps Script URL');
      err.code = 'ERR_NO_URL';
      throw err;
    }
    const qs = new URLSearchParams(Object.assign({ action: action }, params || {})).toString();
    const fullUrl = url + (url.includes('?') ? '&' : '?') + qs;
    return fetchWithTimeout(fullUrl, { method: 'GET' }, timeoutMs || 25000);
  }

  function enqueueOfflineScore(record) {
    try {
      const queue = JSON.parse(localStorage.getItem(LS_QUEUE) || '[]');
      if (!queue.some(item => item.submissionId === record.submissionId)) {
        queue.push(Object.assign({ requestId: generateRequestId('OFF'), queuedAt: new Date().toISOString() }, record));
        localStorage.setItem(LS_QUEUE, JSON.stringify(queue));
      }
      updateOfflineQueueBadge();
    } catch (e) {
      console.warn('Offline queue save error:', e && e.message);
    }
  }

  function updateOfflineQueueBadge() {
    const el = document.getElementById('offlineQueueCount');
    if (!el) return;
    try {
      const queue = JSON.parse(localStorage.getItem(LS_QUEUE) || '[]');
      if (queue.length > 0) {
        el.innerText = 'ค้างซิงค์ ' + queue.length + ' รายการ';
        el.classList.remove('hidden');
      } else {
        el.classList.add('hidden');
      }
    } catch (e) {
      el.classList.add('hidden');
    }
  }

  async function flushOfflineQueue() {
    if (!navigator.onLine) return;
    let queue = [];
    try { queue = JSON.parse(localStorage.getItem(LS_QUEUE) || '[]'); } catch (e) { return; }
    if (!Array.isArray(queue) || queue.length === 0) return;

    const remaining = [];
    for (const item of queue) {
      try {
        const data = await post('submitScore', item, 25000);
        if (!(data && (data.ok || data.status === 'success'))) remaining.push(item);
      } catch (e) {
        remaining.push(item);
      }
    }
    try { localStorage.setItem(LS_QUEUE, JSON.stringify(remaining)); } catch (e) {
      console.warn('Queue update notice:', e && e.message);
    }
    updateOfflineQueueBadge();
    if (remaining.length < queue.length && typeof showToast === 'function') {
      showToast('ซิงค์คะแนนที่ค้างอยู่ในเครื่องขึ้น Google Sheets เรียบร้อยแล้ว', 'success');
    }
  }

  function showVersionRefreshBanner(remoteVer) {
    const banner = document.getElementById('versionUpdateBanner');
    const txt = document.getElementById('versionUpdateText');
    if (!banner) return;
    if (txt) txt.innerText = 'พบระบบเวอร์ชันใหม่ (' + remoteVer + ') พร้อมใช้งานแล้ว';
    banner.classList.remove('hidden');
  }

  async function runStartupHealthCheck() {
    const badge = document.getElementById('startupHealthBadge');
    const url = getActiveGasUrl();
    if (!badge) return;
    if (!url) {
      badge.innerHTML = '🟡 โหมดออฟไลน์ (ยังไม่เชื่อมชีต)';
      return;
    }
    badge.innerHTML = '⏳ กำลังตรวจสอบระบบ...';
    try {
      const data = await get('pingHealth', {}, 15000);
      const remoteVer = (data && data.meta && data.meta.appVersion) || (data && data.version) || '';
      if (data && (data.ok || data.status === 'ok')) {
        const sheetReady = !(data.data && data.data.sheetReady === false);
        badge.innerHTML = sheetReady
          ? '🟢 พร้อมทำงาน (' + (CFG.APP_VERSION || 'v2.1.0') + ')'
          : '🟡 เชื่อมต่อแล้ว (รอ Setup ชีต)';
        if (remoteVer && isRemoteNewer(remoteVer, CFG.APP_VERSION || 'v2.1.0')) {
          showVersionRefreshBanner(remoteVer);
        }
        flushOfflineQueue();
      } else {
        badge.innerHTML = '🔴 ขัดข้อง (' + escapeHtml((data && data.code) || 'ERR_HEALTH') + ')';
      }
    } catch (err) {
      const code = (err && err.code) || 'ERR_OFFLINE';
      badge.innerHTML = '🔴 ออฟไลน์ (' + escapeHtml(code) + ') <button type="button" onclick="openTeacherAuthModal()" class="underline ml-1 font-bold">แจ้ง Admin</button>';
    }
  }

  window.TWP_GAS = {
    escapeHtml,
    generateRequestId,
    isRemoteNewer,
    fetchWithTimeout,
    getTeacherToken,
    setTeacherToken,
    post,
    get,
    enqueueOfflineScore,
    flushOfflineQueue,
    updateOfflineQueueBadge,
    runStartupHealthCheck
  };

  window.openPdpaModal = function () {
    const m = document.getElementById('pdpaPrivacyModal');
    if (m) m.classList.remove('hidden');
  };
  window.closePdpaModal = function () {
    const m = document.getElementById('pdpaPrivacyModal');
    if (m) m.classList.add('hidden');
  };

  window.addEventListener('online', () => {
    flushOfflineQueue();
    runStartupHealthCheck();
  });

  // Global ESC key closes visible modals (A11Y-MOBILE-READ)
  document.addEventListener('keydown', function (e) {
    if (e.key !== 'Escape') return;
    const modalIds = [
      'pdpaPrivacyModal', 'gasCodeModal', 'teacherFeedbackModal',
      'certificateModal', 'resultModal', 'studentLookupModal',
      'studentModal', 'teacherAuthModal', 'teacherDashboardModal'
    ];
    for (const id of modalIds) {
      const el = document.getElementById(id);
      if (el && !el.classList.contains('hidden')) {
        el.classList.add('hidden');
        break;
      }
    }
  });
})();
