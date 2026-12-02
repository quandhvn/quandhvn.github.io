(function (win) {
  'use strict';

  const TYPES = {
    html:'text/html; charset=utf-8', htm:'text/html; charset=utf-8', js:'application/javascript',
    mjs:'application/javascript', css:'text/css', json:'application/json', map:'application/json',
    wasm:'application/wasm', gz:'application/gzip', glb:'model/gltf-binary', gltf:'model/gltf+json',
    png:'image/png', jpg:'image/jpeg', jpeg:'image/jpeg', gif:'image/gif', webp:'image/webp',
    svg:'image/svg+xml', ico:'image/x-icon', txt:'text/plain; charset=utf-8', csv:'text/csv',
    jsonl:'application/x-ndjson', mp4:'video/mp4', webm:'video/webm', mov:'video/quicktime',
    mp3:'audio/mpeg', m4a:'audio/mp4', pdf:'application/pdf', woff:'font/woff', woff2:'font/woff2',
    zip:'application/zip', xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  };
  const mime = p => TYPES[p.split('.').pop().toLowerCase()] || 'application/octet-stream';

  function rangeOf(header, size) {
    const match = /^bytes=(\d*)-(\d*)$/i.exec(header.trim());
    if (!match || !size || (!match[1] && !match[2])) return null;
    const first = match[1] ? Number(match[1]) : Math.max(0, size - Number(match[2]));
    const last = match[1] && match[2] ? Math.min(size - 1, Number(match[2])) : size - 1;
    return first <= last && Number.isSafeInteger(first) ? {first, last} : null;
  }

  // Khi máy chủ tệp bỏ qua Range, bỏ qua phần đầu theo luồng để không giữ cả video trong RAM.
  function sliceStream(body, first, length) {
    const reader = body.getReader();
    return new ReadableStream({
      async pull(controller) {
        try {
          while (length > 0) {
            const {value, done} = await reader.read();
            if (done) throw new Error('Tệp kết thúc trước phạm vi yêu cầu.');
            if (value.length <= first) { first -= value.length; continue; }
            const chunk = value.subarray(first, first + length);
            first = 0;
            length -= chunk.length;
            controller.enqueue(chunk);
            if (!length) {
              controller.close();
              void reader.cancel().catch(() => {});
            }
            return;
          }
        } catch (e) { controller.error(e); }
      },
      cancel: reason => reader.cancel(reason)
    });
  }

  const fileHelpers = {mime, rangeOf, sliceStream};
  if (typeof module !== 'undefined') module.exports = fileHelpers;
  else win.OV168_FILES = fileHelpers;

  const CHANGE = 'ov168-auth-change';
  const RETRY = 'ov168-sw-reload';
  const LOGIN = '/ov168-dang-nhap.html';

  function boot(doc) {
    const canWrite = doc.currentScript.dataset.choGhi === 'true';
    const returnUrl = win.location.pathname + win.location.search + win.location.hash;
    const sign = action => win.location.assign(LOGIN + '?' + new URLSearchParams({action, returnUrl}));
    const readOnly = () => Object.assign(new Error('Bản thử đang ở chế độ chỉ đọc.'), {code:403});
    let redirecting = false;
    function signOnce() {
      if (redirecting) return;
      redirecting = true;
      sign('login');
    }

    async function call(op, p = '', options) {
      const r = await win.fetch('/app/__fs?' + new URLSearchParams({op, p}), {cache:'no-store', ...options});
      if (r.status === 401) signOnce();
      if (!r.ok) {
        const j = await r.json().catch(() => ({}));
        throw Object.assign(new Error(j.error || 'Không truy cập được tệp OneView (' + r.status + ').'), {code:r.status});
      }
      return r;
    }

    function checkControl() {
      if (win.navigator.serviceWorker?.controller) {
        try { win.sessionStorage.removeItem(RETRY); } catch (_) { /* Phiên vẫn hoạt động qua IndexedDB. */ }
        return;
      }
      try {
        if (win.navigator.serviceWorker && win.sessionStorage.getItem(RETRY) !== returnUrl) {
          win.sessionStorage.setItem(RETRY, returnUrl);
          win.location.reload();
        }
      } catch (_) { /* Hiện lỗi bên dưới khi Safari chặn lưu trạng thái. */ }
      throw new Error('Trình duyệt chưa kết nối được service worker. Hãy mở lại cổng trong tab Safari thông thường.');
    }

    const ready = (async () => {
      checkControl();
      const me = await (await call('me')).json();
      return me;
    })();
    ready.catch(() => {});
    const stat = async p => (await call('stat', p)).json();
    const missing = name => Object.assign(new Error('Không có ' + name), {name:'NotFoundError'});

    function file(p, name) {
      return {
        kind:'file', name,
        async getFile() {
          const r = await call('read', p);
          return new File([await r.blob()], name, {type:r.headers.get('Content-Type') || ''});
        },
        async createWritable(options) {
          if (!canWrite) throw readOnly();
          let writes = [];
          let closed = false;
          function assertOpen() { if (closed) throw new Error('Luồng ghi đã đóng.'); }
          return {
            async write(value) {
              assertOpen();
              if (value?.position !== undefined || (value?.type && ['seek','truncate'].includes(value.type))) {
                throw new Error('Cổng chỉ hỗ trợ ghi tuần tự.');
              }
              writes.push(value);
            },
            async close() {
              assertOpen();
              closed = true;
              await ready;
              const append = options?.keepExistingData;
              const blob = new Blob(writes.map(value => value?.type === 'write' ? value.data : value));
              await call(append ? 'append' : 'write', p, {method:append ? 'POST' : 'PUT', body:blob});
            },
            async abort() { closed = true; writes = []; }
          };
        }
      };
    }

    function child(name) {
      if (!name || /[\\/:%?#\x00-\x1f\x7f]/.test(name) || name === '.' || name === '..') throw new Error('Tên tệp không hợp lệ.');
      return name;
    }

    function directory(relative, name) {
      return {
        kind:'directory', name,
        queryPermission:async options => options?.mode === 'readwrite' && !canWrite ? 'denied' : 'granted',
        requestPermission:async options => options?.mode === 'readwrite' && !canWrite ? 'denied' : 'granted',
        async getDirectoryHandle(n, options) {
          const p = relative + child(n);
          const s = await stat(p);
          if (s.k === 'd') return directory(p + '/', n);
          if (!s.k && options?.create) {
            if (!canWrite) throw readOnly();
            await call('mkdir', p, {method:'POST'});
            return directory(p + '/', n);
          }
          throw missing(n);
        },
        async getFileHandle(n, options) {
          const p = relative + child(n);
          const s = await stat(p);
          if (s.k === 'f') return file(p, n);
          if (!s.k && options?.create) {
            if (!canWrite) throw readOnly();
            return file(p, n);
          }
          throw missing(n);
        }
      };
    }

    win.AI2_PC_GOC = directory('', 'NSN OneView 1.68 (thử)');
    win.AI2_WEB = {v:1, phienBan:'1.68', cho_ghi:canWrite, me:ready};
    try {
      const key = 'ov168-web-may';
      let machine = win.localStorage.getItem(key);
      if (!machine) {
        machine = 'WEB-' + Array.from(crypto.getRandomValues(new Uint8Array(3)),
          n => n.toString(16).padStart(2, '0')).join('').toUpperCase();
        win.localStorage.setItem(key, machine);
      }
      win.AI2_PC_MAY = machine;
    } catch (_) { /* Mã máy là tùy chọn khi trình duyệt chặn bộ nhớ trang. */ }

    async function mount() {
      const me = await ready.catch(e => ({error:e}));
      if (me.error?.code === 401) return;
      const style = doc.createElement('style');
      style.textContent = `
        #ov168-user{position:fixed;inset:0 0 auto;z-index:2147483647;display:flex;align-items:center;flex-wrap:wrap;gap:6px;
          box-sizing:border-box;padding:6px max(8px,env(safe-area-inset-right)) 6px max(8px,env(safe-area-inset-left));
          background:#142d46;color:#fff;font:14px/1.4 system-ui}
        #ov168-user .ov-who{flex:1 1 9rem;overflow-wrap:anywhere}
        #ov168-user button,#ov168-user a{display:inline-flex;align-items:center;box-sizing:border-box;min-height:44px;
          font:inherit;padding:6px 8px;color:#142d46;background:#fff;border:0;border-radius:4px;text-decoration:none}
        #ov168-user :focus-visible{outline:2px solid #fff;outline-offset:2px}
      `;
      doc.head.append(style);
      const bar = doc.createElement('div');
      bar.id = 'ov168-user';
      bar.setAttribute('role', 'region');
      bar.setAttribute('aria-label', 'Tài khoản Microsoft 365');
      const who = doc.createElement('span');
      who.className = 'ov-who';
      who.textContent = me.error ? me.error.message : [me.ten, me.email].filter(Boolean).join(' · ');
      if (me.error) who.setAttribute('role','alert');
      bar.append(who);
      if (!me.error) {
        for (const [label, action] of [['Đăng xuất','logout'], ['Đổi tài khoản','switch']]) {
          const b = doc.createElement('button');
          b.type = 'button';
          b.textContent = label;
          b.onclick = () => sign(action);
          bar.append(b);
        }
      }
      const cache = doc.createElement('a');
      cache.href = '/index.html?' + new URLSearchParams({boDem:'1', returnUrl});
      cache.textContent = me.error ? 'Về cổng' : 'Bộ đệm';
      bar.append(cache);
      const padding = parseFloat(win.getComputedStyle(doc.body).paddingTop) || 0;
      doc.body.prepend(bar);
      const resize = () => { doc.body.style.paddingTop = (padding + bar.getBoundingClientRect().height) + 'px'; };
      if (win.ResizeObserver) new win.ResizeObserver(resize).observe(bar);
      resize();
    }

    if (doc.readyState === 'loading') doc.addEventListener('DOMContentLoaded', mount, {once:true});
    else void mount();
    win.addEventListener('storage', e => { if (e.key === CHANGE) win.location.reload(); });
    win.addEventListener('pageshow', e => { if (e.persisted) win.location.reload(); });
  }

  if (win.document?.currentScript?.hasAttribute('data-cho-ghi')) boot(win.document);
})(globalThis);
