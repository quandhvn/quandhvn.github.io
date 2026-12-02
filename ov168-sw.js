(function (g) {
  'use strict';

  if (typeof importScripts === 'function') importScripts('/ov168-dau.js');
  const {mime, rangeOf, sliceStream} = typeof module !== 'undefined' ? require('./ov168-dau.js') : g.OV168_FILES;

  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const LOGIN = '/ov168-dang-nhap.html';
  const CACHE = 'ov168-app';
  const CACHE_LIMIT = 96 * 1024 * 1024;
  const FILE_LIMIT = 12 * 1024 * 1024;
  const APP = 'NSN OneView 1.68 (thử)';
  const SESSION_AGE = 24 * 60 * 60 * 1000;
  const error = (code, message) => Object.assign(new Error(message), {code});
  const encode = p => p.split('/').map(encodeURIComponent).join('/');

  function path(p) {
    if (typeof p !== 'string' || p.split('/').some(x => !x || x === '.' || x === '..') ||
        /[\\:%?#\x00-\x1f\x7f]/.test(p)) throw error(400, 'Đường dẫn không hợp lệ');
    return p;
  }

  function cfg(c, origin) {
    const guid = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
    const domain = /^(?:[a-z0-9-]+\.)+[a-z0-9-]+$/i;
    if (!c || !guid.test(c.clientId) || !(guid.test(c.tenant) || domain.test(c.tenant))) {
      throw error(500, 'Điền tenant và clientId trong cau_hinh_cong.json.');
    }
    const redirect = new URL(c.redirectUri);
    if (redirect.protocol !== 'https:' || (origin && redirect.origin !== origin) ||
        redirect.href !== redirect.origin + LOGIN) {
      throw error(500, 'redirectUri phải là URL HTTPS của ' + LOGIN + ' trên máy chủ cổng.');
    }
    path(c.menu);
    if (!/\.html?$/i.test(c.menu) || c.menu.includes('/')) throw error(500, 'menu phải là tệp HTML ở gốc gói.');
    const t = c.thuMuc || {};
    if (t.shareLink && !t.sitePath && !t.duongDan) {
      const url = new URL(t.shareLink);
      if (url.protocol !== 'https:' || url.username || url.password) throw error(500, 'shareLink phải là URL HTTPS.');
    } else if (!t.shareLink && t.sitePath && t.duongDan) {
      const [host, relative, extra] = t.sitePath.split(':');
      if (!domain.test(host) || !relative?.startsWith('/') || extra !== undefined) throw error(500, 'sitePath phải có dạng hostname:/sites/TenSite.');
      if (relative !== '/') path(relative.slice(1));
      path(t.duongDan);
    } else {
      throw error(500, 'Chọn shareLink hoặc cặp sitePath và duongDan trong thuMuc.');
    }
    if (typeof c.cho_ghi !== 'boolean') throw error(500, 'cho_ghi phải là true hoặc false.');
    const scope = 'https://graph.microsoft.com/Files.' + (c.cho_ghi ? 'ReadWrite' : 'Read') +
      '.All https://graph.microsoft.com/User.Read offline_access' +
      (t.sitePath ? ' https://graph.microsoft.com/Sites.Read.All' : '');
    return {...c, scope};
  }

  function safeReturn(value, origin, menu) {
    try {
      const u = new URL(value || '/app/', origin);
      if (u.origin === origin && !u.username && !u.password && u.pathname.startsWith('/app/') &&
          !/%2f|%5c/i.test(u.pathname)) {
        const relative = decodeURIComponent(u.pathname.slice(5)).replace(/\/$/, '');
        if (!relative || !/^__/.test(path(relative))) return u.pathname + u.search + u.hash;
      }
    } catch (_) { /* Dùng Menu nếu địa chỉ không hợp lệ. */ }
    return '/app/' + encode(menu);
  }

  function b64(bytes) {
    return btoa(String.fromCharCode(...new Uint8Array(bytes))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  const authority = c => 'https://login.microsoftonline.com/' + encodeURIComponent(c.tenant) + '/oauth2/v2.0';
  const random = () => b64(crypto.getRandomValues(new Uint8Array(32)));
  const challenge = async verifier => b64(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const context = c => c.tenant.toLowerCase() + '/' + c.clientId.toLowerCase() + '/' + c.scope;

  async function loadCfg(origin) {
    const r = await fetch('/cau_hinh_cong.json', {cache:'no-store'});
    if (!r.ok) throw error(500, 'Không đọc được /cau_hinh_cong.json.');
    return cfg(await r.json(), origin);
  }

  function dbOp(mode, action) {
    return new Promise((resolve, reject) => {
      const open = indexedDB.open('ov168-auth', 1);
      open.onupgradeneeded = () => open.result.createObjectStore('auth');
      open.onerror = () => reject(open.error);
      open.onsuccess = () => {
        const db = open.result;
        db.onversionchange = () => db.close();
        const tx = db.transaction('auth', mode);
        let result;
        tx.oncomplete = () => { db.close(); resolve(result); };
        tx.onabort = () => { db.close(); reject(tx.error || new Error('Không truy cập được IndexedDB.')); };
        action(tx.objectStore('auth'), value => { result = value; });
      };
    });
  }
  const docTok = () => dbOp('readonly', (s, done) => {
    const r = s.get('tok');
    r.onsuccess = () => done(r.result);
  });
  const luuTok = t => dbOp('readwrite', s => s.put(t, 'tok'));
  const xoaTok = () => dbOp('readwrite', s => s.delete('tok'));
  const replaceTok = (previous, next) => dbOp('readwrite', (s, done) => {
    const r = s.get('tok');
    r.onsuccess = () => {
      const current = r.result;
      if (!current || current.session !== previous.session || current.access_token !== previous.access_token ||
          current.refresh_token !== previous.refresh_token) return done(false);
      if (next) s.put(next, 'tok');
      else s.delete('tok');
      done(true);
    };
  });

  const json = (body, status = 200) => new Response(JSON.stringify(body), {
    status, headers:{'Content-Type':'application/json', 'Cache-Control':'no-store'}
  });

  function inject(html, c) {
    const tag = '<script src="/ov168-dau.js" data-cho-ghi="' + c.cho_ghi + '"></script>';
    if (/<head\b[^>]*>/i.test(html)) return html.replace(/<head\b[^>]*>/i, head => head + tag);
    const doctype = /^\s*<!doctype[^>]+>/i.exec(html);
    return doctype ? html.slice(0, doctype[0].length) + tag + html.slice(doctype[0].length) : tag + html;
  }

  async function cacheEntries(cache) {
    return Promise.all((await cache.keys()).map(async key => {
      const hit = await cache.match(key);
      const size = Number(hit?.headers.get('Content-Length')) || 0;
      if (hit?.body) void hit.body.cancel().catch(() => {});
      return {key, size};
    }));
  }
  async function cacheSize(storage) {
    if (!(await storage.has(CACHE))) return 0;
    return (await cacheEntries(await storage.open(CACHE))).reduce((sum, item) => sum + item.size, 0);
  }

  function taoRuntime(c, io = {}) {
    const net = io.fetch || fetch;
    const tokens = io.tokens || {doc:docTok, swap:replaceTok};
    const storage = io.caches || g.caches;
    let refreshFlight;
    let cacheQueue = Promise.resolve();

    async function token() {
      const t = await tokens.doc();
      if (!t || t.context !== context(c)) throw error(401, 'Cần đăng nhập Microsoft 365.');
      if (t.access_token && t.expires_at > Date.now() + 60000) return t;
      if (refreshFlight?.session === t.session) return refreshFlight.promise;
      const flight = {session:t.session};
      flight.promise = (async () => {
        if (!t.refresh_token || Date.now() - t.created_at >= SESSION_AGE) {
          await tokens.swap(t, null);
          throw error(401, 'Phiên đăng nhập đã hết hạn.');
        }
        const r = await net(authority(c) + '/token', {method:'POST', body:new URLSearchParams({
          client_id:c.clientId, grant_type:'refresh_token', refresh_token:t.refresh_token, scope:c.scope
        })});
        const j = await r.json();
        if (!r.ok && (j.error === 'invalid_grant' || r.status === 401)) {
          await tokens.swap(t, null);
          throw error(401, 'Phiên đăng nhập đã hết hạn.');
        }
        if (!r.ok || !j.access_token || !(Number(j.expires_in) > 0)) throw error(502, 'Không làm mới được phiên Microsoft 365.');
        const next = {...t, access_token:j.access_token, refresh_token:j.refresh_token || t.refresh_token,
          expires_at:Date.now() + Number(j.expires_in) * 1000};
        if (!await tokens.swap(t, next)) throw error(401, 'Phiên đăng nhập đã thay đổi.');
        return next;
      })().finally(() => { if (refreshFlight === flight) refreshFlight = undefined; });
      refreshFlight = flight;
      return flight.promise;
    }

    async function graph(t, route, init = {}) {
      const headers = new Headers(init.headers);
      headers.set('Authorization', 'Bearer ' + t.access_token);
      const r = await net(GRAPH + route, {...init, headers, cache:'no-store'});
      if (r.status === 401) {
        await tokens.swap(t, null);
        throw error(401, 'Cần đăng nhập lại Microsoft 365.');
      }
      return r;
    }

    async function root(t) {
      const f = c.thuMuc;
      if (f.shareLink) {
        const share = 'u!' + b64(new TextEncoder().encode(f.shareLink));
        const r = await graph(t, '/shares/' + share + '/driveItem');
        if (!r.ok) throw error(r.status, 'Không mở được thư mục chia sẻ SharePoint.');
        const item = await r.json();
        if (!item.folder || !item.parentReference?.driveId || !item.id) throw error(502, 'Liên kết phải trỏ tới thư mục SharePoint.');
        return '/drives/' + encodeURIComponent(item.parentReference.driveId) + '/items/' + encodeURIComponent(item.id) + ':/';
      }
      const [host, relative] = f.sitePath.split(':');
      const siteRoute = relative === '/' ? host : host + ':/' + encode(relative.slice(1));
      const r = await graph(t, '/sites/' + siteRoute);
      if (!r.ok) throw error(r.status, 'Không mở được site SharePoint.');
      const site = await r.json();
      if (!site.id) throw error(502, 'Graph không trả mã site SharePoint.');
      return '/sites/' + encodeURIComponent(site.id) + '/drive/root:/' + encode(f.duongDan) + '/';
    }

    async function meta(t, route) {
      const r = await graph(t, route);
      if (r.status === 404) return null;
      if (!r.ok) throw error(r.status, 'Không đọc được thông tin tệp SharePoint.');
      return r.json();
    }

    async function download(t, route, m, range) {
      let r;
      const headers = range ? {Range:'bytes=' + range.first + '-' + range.last} : undefined;
      if (m['@microsoft.graph.downloadUrl']) {
        const u = new URL(m['@microsoft.graph.downloadUrl']);
        if (u.protocol !== 'https:' || u.username || u.password) throw error(502, 'Graph trả URL tải tệp không hợp lệ.');
        r = await net(u.href, {headers, credentials:'omit', cache:'no-store', referrerPolicy:'no-referrer'});
      } else {
        // Graph ưu tiên client web dùng downloadUrl để tránh CORS qua chuyển hướng có Authorization.
        r = await graph(t, route + ':/content', {headers});
      }
      if (!r.ok) throw error([401,403].includes(r.status) ? 502 : r.status, 'Không tải được nội dung từ SharePoint (' + r.status + ').');
      return r;
    }

    async function cached(t, origin, route, p, m, startDownload) {
      if (!storage || !m.eTag || !Number.isSafeInteger(m.size) || m.size < 0 || m.size > FILE_LIMIT ||
          /^(?:DU_LIEU|_he_thong)\//i.test(p)) return null;
      const key = origin + '/ov168-cache/' + encodeURIComponent(t.session) + '/' + encodeURIComponent(route);
      let cache;
      try {
        cache = await storage.open(CACHE);
        const hit = await cache.match(key);
        if (hit?.headers.get('ETag') === m.eTag) return hit;
        if (hit?.body) void hit.body.cancel().catch(() => {});
      } catch (_) { return null; }
      if (!startDownload) return null;
      const source = await startDownload();
      const bytes = await source.arrayBuffer();
      const headers = {ETag:m.eTag, 'Content-Length':String(bytes.byteLength)};
      if (bytes.byteLength === m.size) {
        // Giữ một hàng ghi để hai yêu cầu đồng thời không cùng vượt hạn mức.
        const save = cacheQueue.then(async () => {
          await cache.delete(key);
          const entries = await cacheEntries(cache);
          let total = entries.reduce((sum, item) => sum + item.size, 0);
          let count = entries.length;
          for (const entry of entries) {
            if (total + bytes.byteLength <= CACHE_LIMIT && count < 1024) break;
            if (await cache.delete(entry.key)) total -= entry.size;
            count--;
          }
          await cache.put(key, new Response(bytes, {headers}));
        });
        cacheQueue = save.catch(() => {}); // Quota hoặc Cache Storage bị xóa: vẫn trả tệp.
        await cacheQueue;
      }
      return new Response(bytes, {headers});
    }

    async function fs(req, u) {
      const op = u.searchParams.get('op');
      const methods = new Map([['me','GET'], ['stat','GET'], ['read','GET'], ['mkdir','POST'], ['write','PUT'], ['append','POST']]);
      if (!methods.has(op)) throw error(400, 'Thao tác tệp không hợp lệ.');
      const writing = ['mkdir','write','append'].includes(op);
      if (writing && !c.cho_ghi) throw error(403, 'Bản thử đang ở chế độ chỉ đọc.');
      if (req.method !== methods.get(op)) throw error(405, 'Sai phương thức HTTP.');
      const p = op === 'me' ? '' : path(u.searchParams.get('p'));
      if (writing && (!/^DU_LIEU\//i.test(p) || /^DU_LIEU\/_ban_doc(?:\/|$)/i.test(p))) {
        throw error(403, 'Chỉ ghi trong DU_LIEU, ngoài _ban_doc.');
      }
      const t = await token();
      if (op === 'me') return json({email:t.email, ten:t.ten});
      const base = await root(t);
      const route = base + encode(p);
      if (op === 'read') return serve(req, u, t, route, p, false);
      const m = await meta(t, route);
      if (op === 'stat') return json(m ? {k:m.folder ? 'd' : 'f', size:m.size, eTag:m.eTag} : {k:''});
      if (op === 'mkdir') {
        if (m?.folder) return json({ok:1});
        if (m) throw error(409, 'Đã có tệp cùng tên.');
        const parts = p.split('/');
        const name = parts.pop();
        const parent = base + encode(parts.join('/')) + ':/children';
        const r = await graph(t, parent, {method:'POST', headers:{'Content-Type':'application/json'},
          body:JSON.stringify({name, folder:{}, '@microsoft.graph.conflictBehavior':'fail'})});
        if (!r.ok && !(r.status === 409 && (await meta(t, route))?.folder)) throw error(r.status, 'Không tạo được thư mục.');
        return json({ok:1});
      }
      const incoming = await req.blob();
      if (m?.folder) throw error(409, 'Đã có thư mục cùng tên.');
      if (op === 'write') {
        const r = await graph(t, route + ':/content', {method:'PUT', body:incoming});
        if (!r.ok) throw error(r.status, 'Không ghi được tệp.');
        return json({ok:1, size:incoming.size});
      }
      for (let i = 0; i < 5; i++) {
        const current = i ? await meta(t, route) : m;
        if (current && (!current.eTag || current.folder)) throw error(409, 'Không xác định được phiên bản tệp để nối.');
        const old = current ? await (await download(t, route, current)).blob() : null;
        const body = new Blob(old ? [old, incoming] : [incoming]);
        const headers = current ? {'If-Match':current.eTag} : {'If-None-Match':'*'};
        const r = await graph(t, route + ':/content', {method:'PUT', headers, body});
        if (r.ok) return json({ok:1, size:body.size});
        if (![409,412].includes(r.status)) throw error(r.status, 'Không nối được tệp.');
      }
      throw error(409, 'Tệp đang được cập nhật bởi một yêu cầu khác.');
    }

    async function serve(req, u, t, route, p, decorate) {
      const m = await meta(t, route);
      if (!m || m.folder) throw error(404, 'Không tìm thấy tệp ' + p + ' trong thư mục OneView.');
      const html = decorate && /\.html?$/i.test(p);
      const headers = new Headers({'Content-Type':mime(p), 'Cache-Control':'no-store', 'X-Content-Type-Options':'nosniff'});
      if (!html && m.eTag) headers.set('ETag', m.eTag);
      let size = Number.isSafeInteger(m.size) && m.size >= 0 ? m.size : null;
      if (!html && size !== null) {
        headers.set('Accept-Ranges', 'bytes');
        headers.set('Content-Length', String(size));
      }
      if (req.method === 'HEAD') return new Response(null, {headers});
      const load = () => download(t, route, m);
      const ifRange = req.headers.get('If-Range');
      const wanted = !html && size !== null && (!ifRange || (ifRange === m.eTag && !ifRange.startsWith('W/'))) && req.headers.get('Range');
      if (wanted && /^bytes=/i.test(wanted) && !wanted.includes(',')) {
        const range = rangeOf(wanted, size);
        if (!range) {
          headers.set('Content-Range', 'bytes */' + size);
          headers.set('Content-Length', '0');
          return new Response(null, {status:416, headers});
        }
        const {first, last} = range;
        const length = last - first + 1;
        const contentRange = 'bytes ' + first + '-' + last + '/' + size;
        const hit = await cached(t, u.origin, route, p, m);
        const source = hit || await download(t, route, m, range);
        if (source.status === 206 && source.headers.get('Content-Range') &&
            source.headers.get('Content-Range') !== contentRange) throw error(502, 'Phạm vi tệp do SharePoint trả về không khớp.');
        if (!source.body || ![200,206].includes(source.status)) throw error(502, 'SharePoint không trả nội dung phạm vi.');
        headers.set('Content-Length', String(length));
        headers.set('Content-Range', contentRange);
        const body = source.status === 206 ? source.body : sliceStream(source.body, first, length);
        return new Response(body, {status:206, headers});
      }
      const source = await cached(t, u.origin, route, p, m, load) || await load();
      if (source.status !== 200) throw error(502, 'SharePoint không trả nội dung đầy đủ.');
      if (html) return new Response(inject(await source.text(), c), {headers});
      return new Response(source.body, {headers});
    }

    async function handle(req) {
      const u = new URL(req.url);
      const api = u.pathname === '/app/__fs';
      try {
        if (api) return await fs(req, u);
        if (!['GET','HEAD'].includes(req.method)) throw error(405, 'Chỉ hỗ trợ GET và HEAD.');
        if (u.pathname === '/app/__auth') {
          const back = safeReturn(u.searchParams.get('returnUrl'), u.origin, c.menu);
          return Response.redirect(new URL(LOGIN + '?' + new URLSearchParams({returnUrl:back}), u.origin), 302);
        }
        let p;
        try { p = decodeURIComponent(u.pathname.slice(5)); }
        catch (_) { throw error(400, 'Mã hóa đường dẫn không hợp lệ.'); }
        if (!p || p.endsWith('/')) p += c.menu;
        if (/%2f|%5c/i.test(u.pathname)) throw error(400, 'Mã hóa đường dẫn không hợp lệ.');
        path(p);
        const t = await token();
        return await serve(req, u, t, await root(t) + encode(p), p, true);
      } catch (e) {
        const code = e.code >= 400 && e.code <= 599 ? e.code : 500;
        if (!api && code === 401 && req.mode === 'navigate') {
          const back = safeReturn(u.pathname + u.search, u.origin, c.menu);
          return Response.redirect(new URL(LOGIN + '?' + new URLSearchParams({returnUrl:back}), u.origin), 302);
        }
        if (api) return json({error:e.message}, code);
        return new Response(req.method === 'HEAD' ? null : e.message, {status:code, headers:{
          'Content-Type':'text/plain; charset=utf-8', 'Cache-Control':'no-store'
        }});
      }
    }
    return {handle, token};
  }

  const api = {APP, CACHE, CACHE_LIMIT, GRAPH, LOGIN, authority, b64, cacheSize, cfg, challenge,
    context, docTok, loadCfg, luuTok, mime, random, safeReturn, taoRuntime, xoaTok};
  if (typeof module !== 'undefined') module.exports = api;
  else g.OV168 = api;

  if (typeof ServiceWorkerGlobalScope !== 'undefined' && g instanceof ServiceWorkerGlobalScope) {
    let runtime;
    g.addEventListener('install', e => e.waitUntil(g.skipWaiting()));
    g.addEventListener('activate', e => e.waitUntil(g.clients.claim()));
    g.addEventListener('fetch', e => {
      const u = new URL(e.request.url);
      if (u.origin !== g.location.origin || !u.pathname.startsWith('/app/')) return;
      runtime ||= loadCfg(u.origin).then(c => taoRuntime(c)).catch(err => { runtime = undefined; throw err; });
      e.respondWith(runtime.then(r => r.handle(e.request)).catch(err => json({error:err.message}, 500)));
    });
  }
})(globalThis);
