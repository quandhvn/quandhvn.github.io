(function (g) {
  'use strict';

  const PKCE = 'ov168-pkce';
  const LOGOUT = 'ov168-logout';
  const CHANGE = 'ov168-auth-change';
  const RETRY = 'ov168-sw-reload';

  function storage(win, name, method, ...args) {
    try { return win[name][method](...args); }
    catch (_) { return undefined; }
  }

  function saveFlow(win, key, data) {
    const value = JSON.stringify(data);
    const write = name => {
      storage(win, name, 'setItem', key, value);
      return storage(win, name, 'getItem', key) === value;
    };
    const session = write('sessionStorage');
    const local = write('localStorage');
    if (!session && !local) throw new Error('Safari không lưu được phiên đăng nhập. Hãy mở cổng trong tab Safari thông thường.');
  }

  function takeFlow(win, key, state) {
    let found;
    for (const name of ['sessionStorage', 'localStorage']) {
      const value = storage(win, name, 'getItem', key);
      if (!value) continue;
      let data;
      try { data = JSON.parse(value); } catch (_) { data = null; }
      if (!data || !(Date.now() - data.at >= 0 && Date.now() - data.at <= 600000)) {
        storage(win, name, 'removeItem', key);
      } else if (!state || data.state === state) {
        storage(win, name, 'removeItem', key);
        found ||= data;
      }
    }
    return found;
  }

  function canUseSW(win) {
    if (!win.navigator.serviceWorker) throw new Error('Trình duyệt không dùng được service worker. Hãy mở cổng qua HTTPS trong tab Safari thông thường trên iOS/iPadOS 16.4 trở lên.');
  }

  async function activate(win) {
    canUseSW(win);
    const sw = win.navigator.serviceWorker;
    let reg;
    try { reg = await sw.register('/ov168-sw.js', {scope:'/app/'}); }
    catch (_) {
      throw new Error('Không đăng ký được service worker. Kiểm tra HTTPS và MIME của ov168-sw.js, rồi thử trong tab Safari thông thường.');
    }
    if (reg.active?.state === 'activated') return;
    const worker = reg.installing || reg.waiting || reg.active;
    if (!worker) throw new Error('Không tìm thấy service worker của cổng.');
    await new Promise((resolve, reject) => {
      function finish(e) {
        win.clearTimeout(timer);
        worker.removeEventListener('statechange', check);
        if (e) reject(e);
        else resolve();
      }
      function check() {
        if (worker.state === 'activated') finish();
        if (worker.state === 'redundant') finish(new Error('Safari không cài được service worker của cổng.'));
      }
      const timer = win.setTimeout(() => finish(new Error('Service worker chưa kích hoạt. Hãy mở lại cổng qua HTTPS và kiểm tra MIME của ov168-sw.js.')), 15000);
      worker.addEventListener('statechange', check);
      check();
    });
  }

  function status(doc, message) {
    doc.getElementById('trangThai').textContent = message;
  }

  function loginUrl(A, back, params = {}) {
    return A.LOGIN + '?' + new URLSearchParams({returnUrl:back, ...params});
  }

  async function start(win, doc, A) {
    const here = new URL(win.location.href);
    const origin = here.origin;
    canUseSW(win);
    const c = await A.loadCfg(origin);
    const inApp = here.pathname.startsWith('/app/');
    const q = here.searchParams;
    const back = A.safeReturn(inApp ? here.href : q.get('returnUrl'), origin, c.menu);
    const go = target => win.location.replace(A.safeReturn(target, origin, c.menu));
    const action = q.get('action');
    const notify = () => storage(win, 'localStorage', 'setItem', CHANGE, A.random());

    if (here.pathname !== A.LOGIN) {
      doc.getElementById('mo').onclick = () => win.location.assign(loginUrl(A, back));
      await activate(win);
      if (inApp) {
        const tried = storage(win, 'sessionStorage', 'getItem', RETRY);
        if (tried === back) throw new Error('Không mở được trang qua service worker. Hãy quay lại trang vào rồi thử lại.');
        storage(win, 'sessionStorage', 'setItem', RETRY, back);
        if (storage(win, 'sessionStorage', 'getItem', RETRY) !== back) {
          throw new Error('Safari không lưu được trạng thái tải lại. Hãy mở cổng trong tab Safari thông thường.');
        }
        win.location.reload();
        return;
      }
      const t = await A.docTok();
      const open = doc.getElementById('mo');
      if (t?.context === A.context(c)) {
        if (!q.has('boDem')) { go(back); return; }
        status(doc, 'Quản lý bộ đệm tệp của NSN OneView trên thiết bị này.');
        open.textContent = 'Mở OneView';
        open.onclick = () => go(back);
      } else {
        status(doc, 'Đăng nhập bằng tài khoản Microsoft 365 có quyền vào thư mục OneView.');
      }
      open.hidden = false;
      return;
    }

    if (action === 'logout' || action === 'switch') {
      saveFlow(win, LOGOUT, {back, select:action === 'switch', at:Date.now()});
      for (const name of ['sessionStorage', 'localStorage']) storage(win, name, 'removeItem', PKCE);
      await A.xoaTok();
      notify();
      if (win.caches) await win.caches.delete(A.CACHE).catch(() => {});
      win.location.replace(A.authority(c) + '/logout?' + new URLSearchParams({post_logout_redirect_uri:c.redirectUri}));
      return;
    }

    if (q.has('error') || q.has('code')) {
      const state = q.get('state');
      const pending = state && takeFlow(win, PKCE, state);
      win.history.replaceState(null, '', A.LOGIN);
      if (!pending || pending.context !== A.context(c)) throw new Error('State đăng nhập sai hoặc đã hết hạn. Hãy đăng nhập lại.');
      win.history.replaceState(null, '', loginUrl(A, pending.back));
      if (q.has('error')) throw new Error('Microsoft 365 chưa cấp quyền đăng nhập (' + q.get('error') + ').');
      await activate(win);
      const response = await win.fetch(A.authority(c) + '/token', {method:'POST', body:new URLSearchParams({
        client_id:c.clientId, grant_type:'authorization_code', code:q.get('code'), redirect_uri:c.redirectUri,
        code_verifier:pending.verifier, scope:c.scope
      })});
      const t = await response.json();
      if (!response.ok || !t.access_token || !t.refresh_token || !(Number(t.expires_in) > 0)) {
        throw new Error('Không đổi được mã đăng nhập. Kiểm tra Redirect URI, loại SPA và quyền đã cấp.');
      }
      const mr = await win.fetch(A.GRAPH + '/me', {headers:{Authorization:'Bearer ' + t.access_token}, cache:'no-store'});
      if (!mr.ok) throw new Error('Không đọc được tài khoản Microsoft 365. Kiểm tra quyền User.Read.');
      const me = await mr.json();
      const email = me.mail || me.userPrincipalName;
      if (!email) throw new Error('Microsoft 365 không trả email tài khoản.');
      const now = Date.now();
      await A.luuTok({access_token:t.access_token, refresh_token:t.refresh_token, email, ten:me.displayName || email,
        created_at:now, expires_at:now + Number(t.expires_in) * 1000, context:A.context(c), session:A.random()});
      notify();
      storage(win, 'sessionStorage', 'removeItem', RETRY);
      go(pending.back);
      return;
    }

    const logout = takeFlow(win, LOGOUT);
    if (logout && !logout.select) {
      status(doc, 'Đã đăng xuất.');
      const retry = doc.getElementById('lai');
      retry.onclick = () => win.location.assign(loginUrl(A, A.safeReturn(logout.back, origin, c.menu), {select:'1'}));
      retry.hidden = false;
      return;
    }

    const verifier = A.random();
    const state = A.random();
    const codeChallenge = await A.challenge(verifier);
    saveFlow(win, PKCE, {verifier, state, context:A.context(c), back:logout?.back || back, at:Date.now()});
    const params = new URLSearchParams({client_id:c.clientId, response_type:'code', redirect_uri:c.redirectUri,
      response_mode:'query', scope:c.scope, state, code_challenge:codeChallenge, code_challenge_method:'S256'});
    if (q.has('select') || logout?.select) params.set('prompt', 'select_account');
    win.location.replace(A.authority(c) + '/authorize?' + params);
  }

  async function cacheUI(win, doc, A) {
    const stat = doc.getElementById('boDem');
    const clear = doc.getElementById('xoaBoDem');
    if (!win.caches) { stat.textContent = 'Trình duyệt không hỗ trợ bộ đệm tệp.'; return; }
    async function sizes() {
      const mib = bytes => (bytes / (1024 * 1024)).toLocaleString('vi-VN', {maximumFractionDigits:2}) + ' MiB';
      stat.textContent = 'Bộ đệm OneView ' + mib(await A.cacheSize(win.caches)) + ' / ' + mib(A.CACHE_LIMIT);
    }
    clear.onclick = async () => {
      clear.disabled = true;
      try { await win.caches.delete(A.CACHE); await sizes(); }
      catch (_) { stat.textContent = 'Không xóa được bộ đệm OneView.'; }
      finally { clear.disabled = false; }
    };
    try { await sizes(); clear.hidden = false; }
    catch (_) { stat.textContent = 'Không đọc được dung lượng bộ đệm OneView.'; }
  }

  if (typeof module !== 'undefined') module.exports = {start, activate, takeFlow};
  else {
    const doc = g.document;
    const A = g.OV168;
    const retry = doc.getElementById('lai');
    retry.onclick = () => {
      const current = new URL(g.location.href);
      const back = A.safeReturn(current.pathname.startsWith('/app/') ? current.href :
        current.searchParams.get('returnUrl'), current.origin, 'Menu_OneView_168.html');
      storage(g, 'sessionStorage', 'removeItem', RETRY);
      if (current.pathname.startsWith('/app/')) g.location.assign('/index.html');
      else if (current.pathname === A.LOGIN) g.location.assign(loginUrl(A, back, {select:'1'}));
      else g.location.reload();
    };
    void cacheUI(g, doc, A);
    start(g, doc, A).catch(e => {
      status(doc, 'Chưa mở được NSN OneView.');
      doc.getElementById('loi').textContent = e.message;
      retry.hidden = false;
    });
  }
})(globalThis);
