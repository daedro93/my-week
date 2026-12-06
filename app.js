'use strict';
/*
 * app.js: My Week. A private weekly planner.
 * No server and no plan in this code. You sign in with Microsoft; your plan file and your
 * progress live in a private app folder in your OneDrive (Apps > My Week), and a copy is
 * kept on the phone so it opens offline.
 *
 * Sections: helpers, sign-in, OneDrive, plan, progress + sync, gate screens, tabs,
 * Day timeline, Week, card tabs, shopping, settings, start.
 */
(function () {
  // Refuse to run inside someone else's page (clickjacking protection).
  if (window.top !== window.self) { document.documentElement.innerHTML = ''; return; }

  var CFG = window.WEEK_CONFIG || {};
  var L = window.I18N;
  var IS_LOCAL = ['localhost', '127.0.0.1'].indexOf(location.hostname) >= 0 || location.protocol === 'file:';
  var DEMO = IS_LOCAL && new URLSearchParams(location.search).has('demo');
  var AUTH_BASE = 'https://login.microsoftonline.com/consumers/oauth2/v2.0';
  var GRAPH = 'https://graph.microsoft.com/v1.0';
  // Files: to open the plan file you pick, and to save your meals file next to it
  // (my-week-meals.json). Those are the only files it writes, plus progress in Apps > My Week.
  var SCOPES = 'openid profile offline_access Files.ReadWrite Files.ReadWrite.AppFolder';
  var MEALS_NAME = 'my-week-meals.json';
  var REDIRECT_URI = location.origin + location.pathname.replace(/index\.html$/, '');
  var PLAN_PATH = '/me/drive/special/approot:/plan.json';
  var PROGRESS_PATH = '/me/drive/special/approot:/progress.json';
  var P = window.MyWeekPlan;

  /* ---------- helpers ---------- */
  function $(s) { return document.querySelector(s); }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
  function now() { return Date.now(); }
  function enc(s) { return encodeURIComponent(s); }
  var store = null;
  try { store = window.localStorage; store.setItem('_t', '1'); store.removeItem('_t'); } catch (e) { store = null; }
  function readJSON(k, fb) { try { var v = store && store.getItem(k); return v ? JSON.parse(v) : fb; } catch (e) { return fb; } }
  function writeJSON(k, v) { try { if (store) store.setItem(k, JSON.stringify(v)); } catch (e) {} }
  function removeKey(k) { try { if (store) store.removeItem(k); } catch (e) {} }
  function b64url(buf) { return btoa(String.fromCharCode.apply(null, new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  function sha256(s) { return crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)); }
  function hex(buf) { return Array.prototype.map.call(new Uint8Array(buf), function (x) { return x.toString(16).padStart(2, '0'); }).join(''); }
  function decodeJwt(t) {
    try { var p = t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'); return JSON.parse(decodeURIComponent(escape(atob(p)))); } catch (e) { return {}; }
  }
  var toastTimer = null;
  function toast(msg) {
    var t = $('#toast'); t.textContent = msg; t.classList.add('on');
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.classList.remove('on'); }, 2600);
  }
  function when(ts) {
    if (!ts) return L.t('never');
    return new Date(ts).toLocaleString(L.lang === 'es' ? 'es-HN' : 'en-US', { weekday: 'short', hour: 'numeric', minute: '2-digit' });
  }

  /* ---------- sign-in (Microsoft, PKCE; no secrets in this code) ---------- */
  function NeedLogin() { var e = new Error('Need sign-in'); e.needLogin = true; return e; }
  var Auth = {
    get tokens() { return readJSON('week.tokens', null); },
    set tokens(v) { if (v) writeJSON('week.tokens', v); else removeKey('week.tokens'); },
    // True when this sign-in may read your files (needed to browse OneDrive for the plan file).
    canRead: function () { return /(^|[\s/])Files\.ReadWrite(\s|$)/i.test((this.tokens || {}).scope || ''); },
    login: function (selectAccount, consent) {
      var verifier = b64url(crypto.getRandomValues(new Uint8Array(32)));
      var state = b64url(crypto.getRandomValues(new Uint8Array(16)));
      sessionStorage.setItem('week.pkce', JSON.stringify({ verifier: verifier, state: state }));
      return sha256(verifier).then(function (h) {
        var p = new URLSearchParams({
          client_id: CFG.CLIENT_ID, response_type: 'code', redirect_uri: REDIRECT_URI, scope: SCOPES,
          code_challenge: b64url(h), code_challenge_method: 'S256', state: state, response_mode: 'query'
        });
        if (selectAccount) p.set('prompt', 'select_account');
        if (consent) p.set('prompt', 'consent');
        location.assign(AUTH_BASE + '/authorize?' + p);
      });
    },
    handleRedirect: function () {
      var q = new URLSearchParams(location.search);
      if (!q.has('code') && !q.has('error')) return Promise.resolve();
      var saved = JSON.parse(sessionStorage.getItem('week.pkce') || 'null');
      sessionStorage.removeItem('week.pkce');
      history.replaceState(null, '', REDIRECT_URI);
      if (q.has('error')) return Promise.reject(new Error(q.get('error_description') || q.get('error')));
      if (!saved || saved.state !== q.get('state')) return Promise.reject(new Error(L.t('Sign-in check failed. Please try again.')));
      return this.tokenRequest({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: REDIRECT_URI, code_verifier: saved.verifier });
    },
    tokenRequest: function (params) {
      var self = this;
      var body = new URLSearchParams(Object.assign({ client_id: CFG.CLIENT_ID, scope: SCOPES }, params));
      return fetch(AUTH_BASE + '/token', { method: 'POST', body: body }).then(function (r) {
        return r.json().then(function (j) {
          if (!r.ok) { var e = new Error(j.error_description || j.error); e.code = j.error || 'error'; throw e; }
          var old = self.tokens || {};
          var t = { access: j.access_token, exp: now() + j.expires_in * 1000, refresh: j.refresh_token || old.refresh, oid: old.oid, name: old.name, scope: j.scope || '' };
          if (j.id_token) { var c = decodeJwt(j.id_token); t.oid = c.oid || c.sub; t.name = c.name || c.preferred_username || ''; }
          self.tokens = t;
        });
      });
    },
    token: function () {
      var t = this.tokens, self = this;
      if (!t || !t.oid) return Promise.reject(NeedLogin());
      if (t.access && t.exp - 60000 > now()) return Promise.resolve(t.access);
      if (!t.refresh) return Promise.reject(NeedLogin());
      return this.tokenRequest({ grant_type: 'refresh_token', refresh_token: t.refresh })
        .then(function () { return self.tokens.access; })
        .catch(function (e) {
          if (e.code) { self.tokens = Object.assign({}, t, { access: null, refresh: null }); throw NeedLogin(); }
          throw e;
        });
    },
    signOut: function () {
      this.tokens = null;
      location.assign(AUTH_BASE + '/logout?post_logout_redirect_uri=' + enc(REDIRECT_URI));
    }
  };
  function ownerCode(oid) { return sha256('my-week|' + oid).then(function (h) { return hex(h).slice(0, 32); }); }

  /* ---------- OneDrive (Microsoft Graph) ---------- */
  function graph(path, opts, retry) {
    opts = opts || {}; if (retry == null) retry = true;
    var url = path.indexOf('https://') === 0 ? path : GRAPH + path;
    if (url.indexOf(GRAPH + '/') !== 0) return Promise.reject(new Error('Blocked request to unexpected address')); // the token goes nowhere else
    return Auth.token().then(function (tok) {
      return fetch(url, Object.assign({}, opts, { headers: Object.assign({ Authorization: 'Bearer ' + tok }, opts.headers || {}) }));
    }).then(function (r) {
      if (r.status === 401 && retry) { var t = Auth.tokens; if (t) Auth.tokens = Object.assign({}, t, { exp: 0 }); return graph(path, opts, false); }
      if (r.status === 404) return null;
      if (r.status === 403) { var d = new Error('OneDrive error 403'); d.denied = true; throw d; }
      if (!r.ok) throw new Error('OneDrive error ' + r.status);
      return r.status === 204 ? null : r.json();
    });
  }
  // Read a JSON file from the app folder. Resolves { meta, data } or null if it does not exist yet.
  function readFile(path) {
    return graph(path).then(function (meta) {
      if (!meta || !meta['@microsoft.graph.downloadUrl']) return null;
      return fetch(meta['@microsoft.graph.downloadUrl']).then(function (r) {
        if (!r.ok) throw new Error('OneDrive error ' + r.status);
        return r.json();
      }).then(function (data) { return { meta: meta, data: data }; });
    });
  }
  function writeFile(path, data) {
    return graph(path + ':/content', { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(data, null, 2) });
  }

  /* ---------- plan ---------- */
  // The raw plan file is kept on the phone (week.plan) so the app opens offline.
  var Plan = {
    raw: readJSON('week.plan', null),
    etag: readJSON('week.planTag', ''),
    data: null,
    load: function () {
      if (!this.raw) return false;
      try { this.data = P.expand(this.raw); return true; } catch (e) { console.warn('plan', e); this.data = null; return false; }
    },
    missing: false,
    // Where the plan comes from: a file you picked in OneDrive (src.id), or the app folder.
    path: function () { var src = Progress.d.src; return src && src.id ? '/me/drive/items/' + enc(src.id) : PLAN_PATH; },
    keep: function (raw, meta) {
      this.raw = raw; this.etag = (meta && meta.eTag) || ''; this.missing = false;
      writeJSON('week.plan', raw); writeJSON('week.planTag', this.etag);
      writeJSON('week.planAt', (meta && Date.parse(meta.lastModifiedDateTime)) || now());
      this.load();
    },
    // A plan file you picked in OneDrive: read it, check it, and remember it on every device.
    useItem: function (item) {
      var self = this;
      return readFile('/me/drive/items/' + enc(item.id)).then(function (f) {
        if (!f) throw new Error(L.t('Could not open that file.'));
        try { P.expand(f.data); } catch (e) { throw new Error(L.t(e.message)); }
        Progress.d.src = { id: item.id, name: item.name, where: drivePath(item), folderId: (item.parentReference || {}).id || null, updated: now() };
        self.keep(f.data, f.meta);
        Progress.save();
      }, function (e) {
        if (e && e.needLogin) throw e;
        throw new Error(L.t('That file is not a plan file (it is not JSON).'));
      });
    },
    // A new plan file from this device: check it, keep it, and (unless demo) put it in the app folder.
    useFile: function (text) {
      var raw;
      try { raw = JSON.parse(text); } catch (e) { return Promise.reject(new Error(L.t('That file is not a plan file (it is not JSON).'))); }
      try { P.expand(raw); } catch (e) { return Promise.reject(new Error(L.t(e.message))); }
      var self = this;
      var up = DEMO ? Promise.resolve(null) : writeFile(PLAN_PATH, raw);
      return up.then(function (meta) {
        self.keep(raw, meta);
        if (!DEMO) { Progress.d.src = { id: null, updated: now() }; Progress.save(); }
      });
    },
    // Get the plan from OneDrive if it changed there. Resolves true if it changed.
    pull: function () {
      var self = this, path = this.path(), picked = path !== PLAN_PATH;
      return graph(path).then(function (meta) {
        self.missing = picked && !meta;               // the file you picked was moved or deleted
        if (!meta) return false;
        if (meta.eTag && meta.eTag === self.etag && self.data) return false;
        return readFile(path).then(function (f) {
          if (!f) return false;
          try { P.expand(f.data); } catch (e) { self.broken = e.message; return false; } // broken file: keep the old plan
          self.broken = '';
          self.keep(f.data, f.meta);
          return true;
        });
      });
    }
  };

  /* ---------- meals (Food tab): saved as my-week-meals.json next to your plan file ---------- */
  // Each meal: { id, types: [breakfast|lunch|dinner|snack|complement...], type (the first one, for older copies), name, days: [monday..], notes, ingredients: [{ name, qty, group }], updated }.
  // A removed meal stays as { id, deleted: true, updated } so other devices remove it too.
  var MEAL_TYPES = ['breakfast', 'lunch', 'dinner', 'snack', 'complement'];
  var TYPE_LABEL = { breakfast: 'Breakfast', lunch: 'Lunch', dinner: 'Dinner', snack: 'Snack', complement: 'Complement' };
  // A meal can be in more than one section (for example breakfast, lunch and dinner).
  function typesOf(m) {
    var t = Array.isArray(m.types) && m.types.length ? m.types : [m.type];
    return t.filter(function (x) { return MEAL_TYPES.indexOf(x) >= 0; });
  }
  var GROUPS = ['Meat', 'Vegetables', 'Dairy & eggs', 'Bread & tortillas', 'Pantry', 'Spices & sauces', 'Other'];
  function toMap(arr) { var m = {}; (arr || []).forEach(function (x) { if (x && x.id) m[x.id] = x; }); return m; }
  function toArr(map) {
    return Object.keys(map || {}).map(function (k) { return map[k]; }).sort(function (a, b) {
      return (MEAL_TYPES.indexOf(a.type) - MEAL_TYPES.indexOf(b.type)) || String(a.id).localeCompare(String(b.id));
    });
  }
  var Meals = {
    d: readJSON('week.meals', null),
    dirty: readJSON('week.mealsDirty', false),
    list: function (type) {
      return toArr(this.d).filter(function (m) { return !m.deleted && typesOf(m).indexOf(type) >= 0; }).sort(function (a, b) {
        var da = Math.min.apply(null, (a.days || []).map(function (d) { return P.ORDER.indexOf(d); }).concat([9]));
        var db = Math.min.apply(null, (b.days || []).map(function (d) { return P.ORDER.indexOf(d); }).concat([9]));
        return da - db || String(a.name).localeCompare(String(b.name));
      });
    },
    put: function (m) { m.updated = now(); this.d = this.d || {}; this.d[m.id] = m; this.save(); },
    remove: function (id) { this.d[id] = { id: id, deleted: true, updated: now() }; this.save(); },
    save: function () {
      writeJSON('week.meals', this.d); this.dirty = true; writeJSON('week.mealsDirty', true);
      Sync.schedule();
    },
    // Where the meals file lives: next to the plan file you picked (or in the app folder).
    where: function () {
      var src = Progress.d.src;
      if (!src || !src.id) return Promise.resolve('/me/drive/special/approot:/' + MEALS_NAME);
      if (src.folderId) return Promise.resolve('/me/drive/items/' + enc(src.folderId) + ':/' + MEALS_NAME);
      return graph('/me/drive/items/' + enc(src.id) + '?$select=id,parentReference').then(function (m) {
        if (!m || !m.parentReference || !m.parentReference.id) return null;
        src.folderId = m.parentReference.id; writeJSON('week.progress', Progress.d);
        return '/me/drive/items/' + enc(src.folderId) + ':/' + MEALS_NAME;
      });
    },
    // Merge with the file in OneDrive (newest edit of each meal wins), then save it back if needed.
    // Resolves true if what you see changed. A file you broke by hand is never overwritten (it throws).
    sync: function () {
      var self = this;
      return this.where().then(function (path) {
        if (!path) return false;
        return readFile(path).then(function (f) {
          var before = JSON.stringify(self.d || {});
          var remote = f && f.data && Array.isArray(f.data.meals) ? toMap(f.data.meals) : null;
          if (f && !remote) throw new Error('The meals file is not in the right format');
          self.d = mergeMap(self.d || {}, remote || {});
          writeJSON('week.meals', self.d);
          var changed = JSON.stringify(self.d) !== before;
          if (!self.dirty && f && JSON.stringify(toArr(self.d)) === JSON.stringify(toArr(remote))) return changed;
          return writeFile(path, {
            format: 'my-week-meals/1',
            about: 'Your meals for the My Week app. Edit them in the app (Food tab), or here.',
            meals: toArr(self.d)
          }).then(function () { self.dirty = false; writeJSON('week.mealsDirty', false); return changed; });
        });
      });
    }
  };

  /* ---------- progress + sync ---------- */
  // pos: your place in each day, by date. shop: shopping checks. Each entry carries "updated" so
  // the newest wins when two devices meet.
  function blank() { return { pos: {}, shop: {}, cook: {}, lists: {}, itemStore: {}, itemInfo: {}, stores: {}, prefs: {}, src: null }; }
  var Progress = {
    d: Object.assign(blank(), readJSON('week.progress', {})),
    save: function () { writeJSON('week.progress', this.d); Sync.schedule(); }
  };
  function mergeMap(a, b) {
    var out = Object.assign({}, a || {});
    Object.keys(b || {}).forEach(function (k) { if (!out[k] || (b[k].updated || 0) > (out[k].updated || 0)) out[k] = b[k]; });
    return out;
  }
  function prune(d) { // forget day positions older than 8 weeks
    var cut = now() - 56 * 864e5;
    Object.keys(d.pos).forEach(function (k) { if ((d.pos[k].updated || 0) < cut) delete d.pos[k]; });
    d.cook = d.cook || {};
    Object.keys(d.cook).forEach(function (k) { if ((d.cook[k].updated || 0) < cut) delete d.cook[k]; });
    d.lists = d.lists || {}; d.itemStore = d.itemStore || {}; d.itemInfo = d.itemInfo || {}; d.prefs = d.prefs || {}; d.stores = d.stores || {};
    Object.keys(d.lists).forEach(function (k) { if (d.lists[k].deleted && (d.lists[k].updated || 0) < cut) delete d.lists[k]; });
    // keep the 30 newest finished lists
    Object.keys(d.lists).filter(function (k) { return d.lists[k].status === 'done'; })
      .sort(function (a, b) { return (d.lists[b].updated || 0) - (d.lists[a].updated || 0); })
      .slice(30).forEach(function (k) { delete d.lists[k]; });
    return d;
  }
  var Sync = {
    timer: null, busy: false, dirty: false, last: readJSON('week.lastSync', 0), failed: false,
    schedule: function (delay) {
      if (DEMO) return;
      this.dirty = true; showSync();
      var self = this;
      if (!this.timer) this.timer = setTimeout(function () { self.timer = null; self.run(); }, delay || 4000);
    },
    // Resolves true if anything on screen should change.
    run: function () {
      var self = this;
      if (DEMO || this.busy || !Auth.tokens || !navigator.onLine) return Promise.resolve(false);
      this.busy = true; showSync();
      var before = JSON.stringify(Progress.d), planChanged = false;
      // Progress first (it also says which plan file to use), then the plan.
      return readFile(PROGRESS_PATH).then(function (f) {
        if (f && f.data) {
          var a = Progress.d.src, b = f.data.src;
          Progress.d = prune({
            pos: mergeMap(Progress.d.pos, f.data.pos), shop: mergeMap(Progress.d.shop, f.data.shop),
            cook: mergeMap(Progress.d.cook, f.data.cook),
            lists: mergeMap(Progress.d.lists, f.data.lists), prefs: mergeMap(Progress.d.prefs, f.data.prefs), itemStore: mergeMap(Progress.d.itemStore, f.data.itemStore), itemInfo: mergeMap(Progress.d.itemInfo, f.data.itemInfo),
            stores: mergeMap(Progress.d.stores, f.data.stores),
            src: b && (!a || (b.updated || 0) > (a.updated || 0)) ? b : a
          });
          writeJSON('week.progress', Progress.d);
        }
        if (self.dirty || !f || JSON.stringify(Progress.d) !== JSON.stringify(f.data)) {
          self.dirty = false;
          return writeFile(PROGRESS_PATH, Progress.d);
        }
      }).then(function () { return Plan.pull(); }).then(function (c) {
        planChanged = c;
        return Meals.sync();
      }).then(function (mc) {
        if (mc) planChanged = true;
        self.last = now(); writeJSON('week.lastSync', self.last); self.failed = false; self.needLogin = false;
      }).catch(function (e) {
        console.warn('sync', e); self.dirty = true; self.failed = true; self.needLogin = !!(e && e.needLogin);
      }).then(function () {
        self.busy = false; showSync();
        if (self.dirty && !self.timer) self.timer = setTimeout(function () { self.timer = null; self.run(); }, 60000);
        return planChanged || JSON.stringify(Progress.d) !== before;
      });
    }
  };
  function showSync() {
    var d = $('#syncdot');
    if (DEMO) { d.hidden = false; d.className = 'syncdot demo'; d.title = L.t('Demo mode'); d.textContent = L.t('Demo'); return; }
    d.hidden = false;
    var state = Sync.busy ? 'busy' : Sync.failed || !navigator.onLine ? 'off' : Sync.dirty ? 'busy' : 'ok';
    d.className = 'syncdot ' + state;
    d.textContent = '';
    d.title = state === 'ok' ? L.t('Synced') : state === 'busy' ? L.t('Syncing…') : L.t('Not synced yet');
    var si = $('#syncInfo');
    if (si) si.textContent = L.t('Last sync') + ': ' + when(Sync.last) + (Sync.failed ? ' · ' + L.t('Not synced yet') : '');
  }

  /* ---------- OneDrive file picker: folders and .json files, read only ---------- */
  // "/drive/root:/My Week" -> "OneDrive › My Week"
  function drivePath(item) {
    var p = ((item.parentReference || {}).path || '').replace(/^\/drive\/root:?/, '');
    var parts = p.split('/').filter(Boolean).map(function (x) { try { return decodeURIComponent(x); } catch (e) { return x; } });
    return ['OneDrive'].concat(parts).join(' › ');
  }
  function listFolder(id) {
    var url = (id ? '/me/drive/items/' + enc(id) : '/me/drive/root') + '/children?$top=200&$select=id,name,folder,file,parentReference';
    var out = [];
    function page(u) {
      return graph(u).then(function (j) {
        if (!j) return out;
        out = out.concat(j.value || []);
        return j['@odata.nextLink'] ? page(j['@odata.nextLink']) : out;
      });
    }
    return page(url);
  }
  function openPicker(onPicked) {
    var sheet = el('div', 'sheet'), box = el('div', 'sheetbox');
    sheet.setAttribute('role', 'dialog'); sheet.setAttribute('aria-modal', 'true');
    sheet.appendChild(box); document.body.appendChild(sheet);
    var trail = [{ id: null, name: 'OneDrive' }];
    function close() { sheet.remove(); document.removeEventListener('keydown', onKey); }
    function onKey(e) { if (e.key === 'Escape') close(); }
    document.addEventListener('keydown', onKey);
    sheet.addEventListener('click', function (e) { if (e.target === sheet) close(); });

    function draw() {
      box.innerHTML = '';
      var head = el('div', 'sheethead');
      head.appendChild(el('h2', null, L.t('Choose your plan file')));
      var x = el('button', 'ghost', L.t('Close')); x.type = 'button'; x.addEventListener('click', close); head.appendChild(x);
      box.appendChild(head);
      var crumbs = el('div', 'crumbs');
      trail.forEach(function (t, i) {
        if (i) crumbs.appendChild(el('span', 'sep', '›'));
        var c = el('button', 'crumb', t.name); c.type = 'button';
        c.addEventListener('click', function () { trail = trail.slice(0, i + 1); draw(); });
        crumbs.appendChild(c);
      });
      box.appendChild(crumbs);
      var list = el('div', 'flist'); list.appendChild(el('p', 'muted', L.t('Loading…'))); box.appendChild(list);
      // Signed in before the app could read files: ask once to allow it.
      function askPermission() {
        list.innerHTML = '';
        list.appendChild(el('p', 'warnline', L.t('To browse your OneDrive and save your meals, sign in again and allow the app to use your files. It only opens your plan file and saves my-week-meals.json next to it.')));
        var b = el('button', 'nextbtn', L.t('Sign in again')); b.type = 'button';
        b.addEventListener('click', function () { Auth.login(false, true); });
        list.appendChild(b);
      }
      if (!Auth.canRead()) return askPermission();
      box.appendChild(el('p', 'muted small', L.t('Only folders and .json files are shown. The app only reads the file, it never changes it.')));
      var here = trail[trail.length - 1];
      listFolder(here.id).then(function (items) {
        list.innerHTML = '';
        if (!here.id && !items.length) return askPermission(); // an empty OneDrive top level means no read permission
        var folders = items.filter(function (i) { return i.folder; });
        var files = items.filter(function (i) { return i.file && /\.json$/i.test(i.name); });
        var byName = function (a, b) { return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }); };
        folders.sort(byName); files.sort(byName);
        if (!folders.length && !files.length) list.appendChild(el('p', 'muted', L.t('Nothing to pick in this folder.')));
        folders.forEach(function (f) {
          var b = el('button', 'frow folder'); b.type = 'button';
          b.appendChild(el('span', 'ficon', '📁')); b.appendChild(el('span', 'fname', f.name));
          b.addEventListener('click', function () { trail.push({ id: f.id, name: f.name }); draw(); });
          list.appendChild(b);
        });
        files.forEach(function (f) {
          var b = el('button', 'frow file'); b.type = 'button';
          b.appendChild(el('span', 'ficon', '📄')); b.appendChild(el('span', 'fname', f.name));
          b.addEventListener('click', function () {
            toast(L.t('Loading…'));
            Plan.useItem(f).then(function () { close(); toast(L.t('Plan loaded ✓')); onPicked(); })
              .catch(function (e) { if (e.needLogin) { close(); return screenSignIn(); } toast(e.message); });
          });
          list.appendChild(b);
        });
      }).catch(function (e) {
        if (e && e.needLogin) { close(); return screenSignIn(L.t('Your sign-in expired. Tap below to sign in again.')); }
        if (e && e.denied) return askPermission();
        list.innerHTML = ''; list.appendChild(el('p', 'warnline', L.t('Could not open this folder. Check your internet and try again.')));
      });
    }
    draw();
  }

  /* ---------- gate screens (shown before the app opens) ---------- */
  function gate(build) {
    $('#main').hidden = true; $('#tabsnav').hidden = true; $('#gearBtn').hidden = true; $('#sub').textContent = '';
    var g = $('#gate'); g.innerHTML = ''; g.hidden = false;
    var box = el('div', 'gatebox'); g.appendChild(box); build(box);
  }
  function gateHead(box, title, text) { box.appendChild(el('h2', null, L.t(title))); if (text) box.appendChild(el('p', 'muted', L.t(text))); }
  function bigButton(box, label, fn, cls) {
    var b = el('button', cls || 'nextbtn', L.t(label)); b.type = 'button'; b.addEventListener('click', fn); box.appendChild(b); return b;
  }
  function copyButton(box, code) {
    bigButton(box, 'Copy code', function () {
      navigator.clipboard.writeText(code).then(function () { toast(L.t('Copied ✓')); }, function () { toast(L.t('Select the code and copy it.')); });
    });
  }
  function screenNeedsSetup() {
    gate(function (box) {
      gateHead(box, 'Almost ready', 'This app is not connected to Microsoft yet. Follow SETUP.md, step 2.');
      if (IS_LOCAL) { var a = el('a', 'ghost linkbtn', L.t('Try demo mode')); a.href = '?demo'; box.appendChild(a); }
    });
  }
  function screenSignIn(note) {
    gate(function (box) {
      gateHead(box, 'Your private weekly planner.', note || 'Sign in with the Microsoft account that has your OneDrive. Your plan stays in your OneDrive.');
      bigButton(box, 'Sign in with Microsoft', function () { Auth.login(!Auth.tokens); });
    });
  }
  function screenOwner(code) {
    gate(function (box) {
      gateHead(box, 'One last step', 'This is your owner code. Send it to Claude, or paste it into config.js as OWNER_HASH. After that, only your account can open this app.');
      box.appendChild(el('code', 'owner', code));
      copyButton(box, code);
    });
  }
  function screenBlocked(code) {
    gate(function (box) {
      gateHead(box, 'Private app', 'This app only works for its owner.');
      box.appendChild(el('code', 'owner', code));
      bigButton(box, 'Use a different account', function () { Auth.login(true); }, 'ghost wide');
    });
  }
  function screenNeedPlan(note) {
    gate(function (box) {
      gateHead(box, 'Load your plan', 'Pick your plan file (my-week-plan.json) from your OneDrive. Every device you sign in on uses that same file, and when you edit it, the app picks up the change.');
      if (note) box.appendChild(el('p', 'warnline', note));
      if (!DEMO) bigButton(box, 'Choose from OneDrive', function () { openPicker(function () { openApp(); }); });
      var lab = el('label', (DEMO ? 'nextbtn' : 'ghost wide') + ' filebtn'); lab.appendChild(el('span', null, L.t('Load from this device')));
      var inp = el('input'); inp.type = 'file'; inp.accept = '.json,application/json'; lab.appendChild(inp); box.appendChild(lab);
      inp.addEventListener('change', function () { readPicked(inp, function () { openApp(); }); });
    });
  }
  function readPicked(inp, done) {
    var f = inp.files && inp.files[0]; if (!f) return;
    var r = new FileReader();
    r.onload = function () {
      toast(L.t('Saving…'));
      Plan.useFile(String(r.result)).then(function () { toast(L.t('Plan loaded ✓')); done(); })
        .catch(function (e) { if (e.needLogin) return screenSignIn(); toast(e.message); });
      inp.value = '';
    };
    r.readAsText(f);
  }

  /* ---------- tabs ---------- */
  var TABS = [['day', 'Day'], ['week', 'Week'], ['work', 'Workout'], ['food', 'Food'], ['menu', 'Menu'], ['shop', 'Shopping'], ['settings', 'Settings']];
  var current = 'day';
  // Bottom bar: the four main tabs plus More (Workout, Menu, Settings, Guide). One tap, no sliding.
  var ICON = {
    day: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
    week: '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>',
    food: '<path d="M7 3v8M5 3v5a2 2 0 0 0 4 0V3M7 11v10M16 21V3c-2 1.5-3 4-3 7v3h3"/>',
    shop: '<path d="M3 4h2l2.4 11h10.2L20 8H6.3"/><circle cx="9" cy="19" r="1.5"/><circle cx="17" cy="19" r="1.5"/>',
    more: '<path d="M4 7h16M4 12h16M4 17h16"/>',
    work: '<path d="M6.5 6.5v11M17.5 6.5v11M3.5 9v6M20.5 9v6M6.5 12h11"/>',
    menu: '<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4V3h6v1M9 10h6M9 14h6M9 18h3"/>',
    settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>',
    guide: '<path d="M4 5a2 2 0 0 1 2-2h13v16H6a2 2 0 0 0-2 2z"/><path d="M4 19V5M8 7h7"/>'
  };
  function svgIcon(k) { return '<svg viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' + ICON[k] + '</svg>'; }
  var BAR = [['day', 'Day'], ['week', 'Week'], ['work', 'Workout'], ['shop', 'Shopping'], ['more', 'More']];
  var IN_MORE = ['food', 'menu', 'settings'];
  function buildTabs() {
    var tabsEl = $('#tabs'); tabsEl.innerHTML = '';
    BAR.forEach(function (t) {
      var b = el('button', 'tab'); b.type = 'button'; b.dataset.v = t[0];
      b.innerHTML = svgIcon(t[0]);
      b.appendChild(el('span', null, L.t(t[1])));
      b.addEventListener('click', function () { if (t[0] === 'more') openMore(); else show(t[0]); });
      tabsEl.appendChild(b);
    });
    markTab();
  }
  function markTab() {
    document.querySelectorAll('#tabs .tab').forEach(function (b) {
      var on = b.dataset.v === current || (b.dataset.v === 'more' && IN_MORE.indexOf(current) >= 0);
      if (on) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current');
    });
  }
  function openMore() {
    var s = makeSheet(L.t('More')), box = s.box;
    var list = el('div', 'morelist');
    [['food', 'Food'], ['menu', 'Menu'], ['settings', 'Settings']].forEach(function (t) {
      var b = el('button', 'frow' + (current === t[0] ? ' file' : '')); b.type = 'button';
      var ic = el('span', 'moreicon'); ic.innerHTML = svgIcon(t[0]);
      b.appendChild(ic); b.appendChild(el('span', null, L.t(t[1])));
      b.addEventListener('click', function () { s.close(); show(t[0]); });
      list.appendChild(b);
    });
    var g = el('a', 'frow'); g.href = 'guide.html' + (L.lang === 'es' ? '#es' : '');
    var gi = el('span', 'moreicon'); gi.innerHTML = svgIcon('guide');
    g.appendChild(gi); g.appendChild(el('span', null, L.t('Guide')));
    list.appendChild(g);
    box.appendChild(list);
  }
  function show(v) {
    current = v;
    document.querySelectorAll('.view').forEach(function (s) { s.classList.toggle('on', s.id === 'v-' + v); });
    markTab();
    if (v === 'settings') renderSettings();
    // The round +: an item on the Shopping tab, a meal everywhere else.
    var fab = $('#fabAdd'); fab.setAttribute('aria-label', L.t(v === 'shop' ? 'Add an item' : 'Add a meal')); fab.title = fab.getAttribute('aria-label');
    window.scrollTo(0, 0);
    scrollTab();
  }
  // Keep the chosen tab visible in the tab row (it scrolls sideways on phones).
  function scrollTab() {}  // the bottom bar never needs scrolling


  /* ---------- Day tab: the timeline ---------- */
  var LABEL = { monday: 'Mon', tuesday: 'Tue', wednesday: 'Wed', thursday: 'Thu', friday: 'Fri', saturday: 'Sat', sunday: 'Sun' };
  var FULL = { monday: 'Monday', tuesday: 'Tuesday', wednesday: 'Wednesday', thursday: 'Thursday', friday: 'Friday', saturday: 'Saturday', sunday: 'Sunday' };
  var JS_DAY = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
  var today = new Date();
  var todayPos = P.ORDER.indexOf(JS_DAY[today.getDay()]);
  var sel = 0;
  // Date of the selected weekday inside the current Monday-to-Sunday week. Keeps progress per real day.
  function dateKey(pos) {
    var dt = new Date(today.getFullYear(), today.getMonth(), today.getDate() + (pos - todayPos));
    return dt.getFullYear() + '-' + (dt.getMonth() + 1) + '-' + dt.getDate();
  }
  function getPos() { var v = Progress.d.pos[dateKey(sel)]; return v && typeof v.p === 'number' ? v.p : 0; }
  function setPos(n) { Progress.d.pos[dateKey(sel)] = { p: n, updated: now() }; Progress.save(); }

  var layout = (readJSON('week.layout', {}) || {}).l === 'h' ? 'h' : 'v';
  function applyLayout() {
    $('#tl').classList.toggle('h', layout === 'h');
    document.querySelectorAll('#layout button').forEach(function (b) { b.setAttribute('aria-pressed', b.dataset.l === layout ? 'true' : 'false'); });
  }

  function buildChips() {
    var chips = $('#chips'); chips.innerHTML = '';
    P.ORDER.forEach(function (name, i) {
      var b = el('button', 'chip' + (Plan.data.markToday && i === todayPos ? ' today' : ''), L.t(LABEL[name])); b.type = 'button';
      b.addEventListener('click', function () { sel = i; renderDay(true); });
      chips.appendChild(b);
    });
  }

  function renderDay(move) {
    document.querySelectorAll('.chip').forEach(function (c, i) { c.setAttribute('aria-pressed', i === sel ? 'true' : 'false'); });
    var name = P.ORDER[sel];
    $('#dname').textContent = L.t(FULL[name]);
    var items = Plan.data.days[name], total = items.length, pos = Math.min(getPos(), total);
    var host = $('#tl'); host.innerHTML = '';
    var curEl = null;
    items.forEach(function (it, i) {
      var li = el('li', 'step' + (i < pos ? ' done' : i === pos ? ' cur' : ''));
      li.appendChild(el('span', 'dot'));
      if (i === pos) {
        var c = el('div', 'curcard');
        c.appendChild(el('div', 'sec', L.t(it.block)));
        c.appendChild(el('div', 't', L.time(it.time)));
        c.appendChild(el('div', 'big', stepText(it, name)));
        if (it.meal) c.appendChild(mealLinks(it.meal, name, false));
        var btn = el('button', 'nextbtn', L.t(i === total - 1 ? 'Finish the day' : 'Done, next step')); btn.type = 'button';
        btn.addEventListener('click', function () { setPos(i + 1); renderDay(true); });
        c.appendChild(btn); li.appendChild(c); curEl = c;
      } else {
        var m = el('div', 'mini'); m.tabIndex = 0; m.setAttribute('role', 'button');
        m.appendChild(el('span', 't', L.time(it.time)));
        m.appendChild(el('span', 'x', stepText(it, name)));
        var go = function () { setPos(i); renderDay(true); };
        m.addEventListener('click', go);
        m.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); go(); } });
        li.appendChild(m);
        if (it.meal) li.appendChild(mealLinks(it.meal, name, true));
      }
      host.appendChild(li);
    });
    if (pos >= total) {
      var li2 = el('li', 'step done'); li2.appendChild(el('span', 'dot'));
      var e = el('div', 'endcard', L.t('Day complete. Put the phone down.'));
      li2.appendChild(e); host.appendChild(li2); curEl = e;
    }
    $('#prog').textContent = (pos >= total ? total : pos + 1) + ' ' + L.t('of') + ' ' + total;
    scrollToCurrent(host, curEl, move);
  }
  /* ---------- meal steps on the timeline: show the assigned meal, open its recipe, change it ---------- */
  // Which meals are on a day: the meals of that type whose days include it (set in the Food tab).
  function mealsFor(day, type) { return Meals.list(type).filter(function (m) { return (m.days || []).indexOf(day) >= 0; }); }
  function stepText(it, day) {
    var t = L.pick(it.text, it.es);
    if (!it.meal || t.indexOf('{meal}') < 0) return t;
    var ms = mealsFor(day, it.meal);
    return t.split('{meal}').join(ms.length ? ms.map(function (m) { return m.name; }).join(' / ') : L.t('no meal picked yet'));
  }
  var PICK_LABEL = { breakfast: 'Pick a breakfast', lunch: 'Pick a lunch', dinner: 'Pick a dinner', snack: 'Pick a snack', complement: 'Pick a complement' };
  function mealLinks(type, day, small) {
    var row = el('div', 'meallinks' + (small ? ' small' : ''));
    mealsFor(day, type).forEach(function (m) {
      var b = el('button', 'mealchip', '🍽 ' + m.name + ' ›'); b.type = 'button';
      b.setAttribute('aria-label', L.t('Recipe') + ': ' + m.name);
      b.addEventListener('click', function (e) { e.stopPropagation(); openRecipe(m, day); });
      row.appendChild(b);
    });
    var ch = el('button', 'mealchip change', mealsFor(day, type).length ? L.t('Change') : '+ ' + L.t(PICK_LABEL[type])); ch.type = 'button';
    ch.addEventListener('click', function (e) { e.stopPropagation(); openAssign(day, type); });
    row.appendChild(ch);
    return row;
  }
  // A sheet over the page with a title and a Close button. Returns { box, close }.
  function makeSheet(title) {
    var sheet = el('div', 'sheet'), box = el('div', 'sheetbox');
    sheet.setAttribute('role', 'dialog'); sheet.setAttribute('aria-modal', 'true');
    sheet.appendChild(box); document.body.appendChild(sheet);
    function close() { sheet.remove(); document.removeEventListener('keydown', onKey); }
    function onKey(e) { if (e.key === 'Escape') close(); }
    document.addEventListener('keydown', onKey);
    sheet.addEventListener('click', function (e) { if (e.target === sheet) close(); });
    var head = el('div', 'sheethead'); head.appendChild(el('h2', null, title));
    var x = el('button', 'ghost', L.t('Close')); x.type = 'button'; x.addEventListener('click', close); head.appendChild(x);
    box.appendChild(head);
    return { box: box, close: close };
  }
  // "Serves 4 · 30 min"
  function recipeFacts(m) {
    var f = [];
    if (m.servings) f.push(L.t('Serves') + ' ' + m.servings);
    if (m.minutes) f.push(m.minutes + ' min');
    return f.join(' · ');
  }
  // Keep the screen on while cooking (Screen Wake Lock). Re-asks when you come back to the app.
  var Wake = {
    lock: null, on: false,
    enable: function () {
      var self = this;
      if (!('wakeLock' in navigator)) { toast(L.t('This browser cannot keep the screen on.')); return Promise.resolve(false); }
      return navigator.wakeLock.request('screen').then(function (l) {
        self.lock = l; self.on = true;
        l.addEventListener('release', function () { self.lock = null; });
        return true;
      }).catch(function () { toast(L.t('This browser cannot keep the screen on.')); return false; });
    },
    disable: function () { this.on = false; if (this.lock) { this.lock.release().catch(function () {}); this.lock = null; } }
  };
  document.addEventListener('visibilitychange', function () {
    if (Wake.on && !Wake.lock && document.visibilityState === 'visible') Wake.enable();
  });

  // The recipe: facts, ingredients, steps you can tick off, and Cooking mode.
  // Ticks are kept for that day (from the Day tab: the day you are on; from Food: today) and sync.
  function openRecipe(m, day) {
    day = day || JS_DAY[today.getDay()];
    var key = dateKey(P.ORDER.indexOf(day)) + '|' + m.id;
    var s = makeSheet(m.name), box = s.box;
    var closeSheet = s.close;
    s.close = function () { Wake.disable(); closeSheet(); };
    box.querySelector('.sheethead .ghost').onclick = s.close;
    box.parentNode.onclick = function (e) { if (e.target === box.parentNode) s.close(); };

    var meta = typesOf(m).map(function (t) { return L.t(TYPE_LABEL[t]); }).join(', ') + ' · ' + daysLabel(m.days);
    var facts = recipeFacts(m);
    box.appendChild(el('span', 'mealdays', meta + (facts ? ' · ' + facts : '')));

    // Cooking mode switch
    var cm = el('label', 'cookmode');
    var cb = el('input'); cb.type = 'checkbox'; cb.setAttribute('role', 'switch');
    cm.appendChild(cb);
    var cmt = el('span'); cmt.appendChild(el('b', null, L.t('Cooking mode'))); cmt.appendChild(el('span', 'muted small', L.t('Keeps the screen on while you cook.')));
    cm.appendChild(cmt); box.appendChild(cm);
    cb.addEventListener('change', function () {
      if (cb.checked) Wake.enable().then(function (ok) { cb.checked = ok; box.classList.toggle('cooking', ok); });
      else { Wake.disable(); box.classList.remove('cooking'); }
    });

    if (m.notes) box.appendChild(el('p', 'muted', m.notes));

    var ing = (m.ingredients || []).filter(function (i) { return i && i.name; });
    box.appendChild(el('div', 'sub', L.t('Ingredients')));
    if (ing.length) {
      var ul = el('ul', 'ing');
      ing.forEach(function (i) { var li = el('li'); li.appendChild(el('span', null, i.name)); if (i.qty) li.appendChild(el('span', 'qty', i.qty)); ul.appendChild(li); });
      box.appendChild(ul);
    } else box.appendChild(el('p', 'muted', L.t('No ingredients yet.')));

    var steps = m.steps || [];
    box.appendChild(el('div', 'sub', L.t('Steps')));
    if (steps.length) {
      var done = ((Progress.d.cook || {})[key] || {}).done || [];
      var count = el('p', 'muted small');
      var ol = el('ol', 'cooksteps');
      function updateCount() {
        var n = ol.querySelectorAll('input:checked').length;
        count.textContent = n + ' ' + L.t('of') + ' ' + steps.length + ' ' + L.t('steps done');
      }
      steps.forEach(function (t, idx) {
        var li = el('li', done.indexOf(idx) >= 0 ? 'done' : '');
        var id = 'ck-' + m.id + '-' + idx;
        var c = el('input'); c.type = 'checkbox'; c.id = id; c.checked = done.indexOf(idx) >= 0;
        var lb = el('label', null, t); lb.setAttribute('for', id);
        c.addEventListener('change', function () {
          li.classList.toggle('done', c.checked);
          var list = Array.prototype.map.call(ol.querySelectorAll('input'), function (x, k) { return x.checked ? k : -1; }).filter(function (k) { return k >= 0; });
          Progress.d.cook = Progress.d.cook || {};
          Progress.d.cook[key] = { done: list, updated: now() };
          Progress.save(); updateCount();
        });
        li.appendChild(c); li.appendChild(lb); ol.appendChild(li);
      });
      box.appendChild(count); box.appendChild(ol); updateCount();
      var clr = el('button', 'ghost', L.t('Clear the ticks')); clr.type = 'button';
      clr.addEventListener('click', function () {
        ol.querySelectorAll('input').forEach(function (x) { x.checked = false; x.parentNode.classList.remove('done'); });
        Progress.d.cook[key] = { done: [], updated: now() }; Progress.save(); updateCount();
      });
      box.appendChild(clr);
    } else box.appendChild(el('p', 'muted', L.t('No steps yet. Tap Edit recipe to add them, one per line.')));

    if (m.source && /^https?:\/\//i.test(m.source)) {
      var a = el('a', 'srclink', L.t('Original recipe') + ' ↗'); a.href = m.source; a.target = '_blank'; a.rel = 'noopener noreferrer';
      box.appendChild(a);
    }
    var row = el('div', 'btnrow');
    var eb = el('button', 'nextbtn', L.t('Edit recipe')); eb.type = 'button';
    eb.addEventListener('click', function () { s.close(); openMealEditor(m, function () { renderDay(); }); });
    row.appendChild(eb); box.appendChild(row);
  }

  /* ---------- import a recipe from a web address (through your Cloudflare fetcher) ---------- */
  var GROUP_WORDS = [
    ['Spices & sauces', /\b(salt|black pepper|white pepper|peppercorns?|paprika|cumin|oregano|chil[ie] powder|cayenne|garlic powder|onion powder|cinnamon|thyme|rosemary|basil|bay lea|turmeric|curry|seasoning|sauce|vinegar|mustard|ketchup|mayo|salsa|stock cube|bouillon|spice|chipotle|sriracha|honey|sugar|[a-z]+ powder)\b/i],
    ['Meat', /\b(beef|steak|chicken|pork|sausage|chorizo|bacon|ham|turkey|lamb|mince|ground meat|fish|salmon|tuna|shrimp|prawns?|tenderloin|brisket|ribs?|thighs?|breast)\b/i],
    ['Dairy & eggs', /\b(cheese|quesillo|milk|cream|butter|eggs?|yog(h)?urt|sour cream|crema|parmesan|mozzarella|cheddar)\b/i],
    ['Bread & tortillas', /\b(tortillas?|bread|buns?|wraps?|pita|baguette|rolls?)\b/i],
    ['Vegetables', /\b(onions?|garlic|peppers?|capsicum|tomato(es)?|potato(es)?|lettuce|kale|spinach|carrots?|celery|cilantro|coriander|parsley|lim(e|es)|lemons?|oranges?|avocados?|plantains?|jalape(n|ñ)os?|chil(e|i|ies)|cucumbers?|zucchini|mushrooms?|corn|beans? sprouts|scallions?|green onions?|cabbage|broccoli|ginger)\b/i],
    ['Pantry', /\b(rice|beans|flour|oil|stock|broth|pasta|noodles|oats|cornstarch|baking|lentils|canned|tin)\b/i]
  ];
  function guessGroup(name) {
    for (var i = 0; i < GROUP_WORDS.length; i++) if (GROUP_WORDS[i][1].test(name)) return GROUP_WORDS[i][0];
    return 'Other';
  }
  // "1 1/2 lb / 680g flank steak (, sliced)" -> { qty: "1 1/2 lb / 680g", name: "flank steak (sliced)" }
  var UNIT = '(?:cups?|c\\.|tbsps?|tablespoons?|tsps?|teaspoons?|lbs?|pounds?|oz|ounces?|g|grams?|kg|kilos?|ml|l|litres?|liters?|cloves?|pinch(?:es)?|cans?|tins?|packets?|bunch(?:es)?|slices?|sticks?|handfuls?|pieces?)';
  var QTY_RE = new RegExp('^((?:(?:\\d+(?:[.,]\\d+)?|\\d+\\/\\d+|[¼½¾⅓⅔⅛])(?:\\s*(?:-|to)\\s*)?\\s*)+' + UNIT + '?\\.?(?:\\s*\\/\\s*(?:\\d+\\/\\d+|\\d+(?:[.,]\\d+)?)\\s*' + UNIT + '?)?)\\s+(.+)$', 'i');
  // "Each cumin powder, paprika" or "cumin and paprika, each" -> ["Cumin powder", "Paprika"]; anything else -> [name].
  function splitEach(name) {
    var n = String(name || '').trim(), m = /^each\s+(?:of\s+)?(.+)$/i.exec(n) || /^(.+?),?\s+each$/i.exec(n);
    if (!m) return [n];
    var opt = /\(optional\)/i.test(m[1]) ? ' (optional)' : '';
    return m[1].replace(/\(optional\)/ig, '').split(/\s*,\s*|\s+and\s+|\s+y\s+/).map(function (x) { return x.trim(); })
      .filter(Boolean).map(function (x) { return x.charAt(0).toUpperCase() + x.slice(1) + opt; });
  }
  // One recipe line -> one or more ingredients: "1 1/2 lb / 680g flank steak (, sliced)" -> { qty: "1 1/2 lb / 680g", name: "Flank steak (sliced)" }
  function splitIngredient(line) {
    var t = String(line).replace(/\(\s*,\s*/g, '(').replace(/\(\(/g, '(').replace(/\)\)/g, ')').replace(/\(\s*note\s*\d+\s*\)/gi, '').replace(/\(\s*\)/g, '').replace(/\s+/g, ' ').trim();
    var m = QTY_RE.exec(t);
    var qty = m ? m[1].trim() : '', name = m ? m[2].trim() : t;
    var lead = /^(\([^)]*\))\s*(.+)$/.exec(name);           // "(200g) shredded cheese": the bracket is part of the amount
    if (lead) { qty = (qty + ' ' + lead[1]).trim(); name = lead[2]; }
    name = name.replace(/^of\s+/i, '');                      // "1 can of black beans"
    var open = (name.match(/\(/g) || []).length - (name.match(/\)/g) || []).length;
    while (open-- > 0) name += ')';                          // close any bracket the site left open
    return splitEach(name).map(function (n) {
      return { name: n.charAt(0).toUpperCase() + n.slice(1), qty: qty, group: guessGroup(n) };
    });
  }
  function openImport() {
    var s = makeSheet(L.t('Add from a web address')), box = s.box;
    if (!CFG.RECIPE_FETCHER) {
      box.appendChild(el('p', 'warnline', L.t('The recipe fetcher is not set up yet. Follow SETUP.md, step 4 (Cloudflare).')));
      return;
    }
    box.appendChild(el('p', 'muted small', L.t('Paste the link to a recipe page. The app reads the recipe from it, then you check it and save.')));
    var inp = el('input'); inp.type = 'url'; inp.inputMode = 'url'; inp.placeholder = 'https://…'; inp.className = 'urlin'; inp.autocomplete = 'off';
    box.appendChild(inp);
    var go = el('button', 'nextbtn', L.t('Get recipe')); go.type = 'button'; box.appendChild(go);
    var msg = el('p', 'muted small'); box.appendChild(msg);
    function get() {
      var url = inp.value.trim();
      if (!/^https?:\/\/\S+\.\S+/i.test(url)) { msg.textContent = L.t('That does not look like a web address.'); inp.focus(); return; }
      go.disabled = true; msg.textContent = L.t('Reading the recipe…');
      fetch(CFG.RECIPE_FETCHER.replace(/\/$/, '') + '/?url=' + enc(url), { credentials: 'omit', referrerPolicy: 'no-referrer', cache: 'no-store' })
        .then(function (r) { return r.json().catch(function () { return {}; }); })
        .then(function (j) {
          go.disabled = false;
          if (!j || !j.recipe) {
            msg.textContent = j && /no recipe/.test(j.error || '') ? L.t('No recipe found on that page. You can add it by hand with + Add.')
              : L.t('Could not read that page. Some sites block this; you can add it by hand with + Add.');
            return;
          }
          var r = j.recipe;
          s.close();
          openMealEditor(null, null, {
            types: [mealType], name: r.name || '', notes: r.description || '', steps: r.steps || [],
            ingredients: (r.ingredients || []).reduce(function (all, line) { return all.concat(splitIngredient(line)); }, []), source: r.source || url,
            servings: r.servings || '', minutes: r.totalMinutes || 0
          });
          toast(L.t('Check it, pick the days, then Save.'));
        })
        .catch(function () { go.disabled = false; msg.textContent = navigator.onLine ? L.t('Could not reach the recipe fetcher.') : L.t('You are offline.'); });
    }
    go.addEventListener('click', get);
    inp.addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); get(); } });
    inp.focus();
  }

  // Change which meals are on this day: tick the ones you want. It changes the meals' days,
  // so it applies every week and the Food tab shows the same.
  function openAssign(day, type) {
    var s = makeSheet(L.t(PICK_LABEL[type]) + ' · ' + L.t(FULL[day])), box = s.box;
    box.appendChild(el('p', 'muted small', L.t('Tick the meals for this day. It applies every week; the Food tab shows the same.')));
    var list = Meals.list(type);
    if (!list.length) box.appendChild(el('p', 'muted', L.t('No meals here yet. Add one below.')));
    var picks = el('div', 'flist'); box.appendChild(picks);
    list.forEach(function (m) {
      var on = (m.days || []).indexOf(day) >= 0;
      var b = el('button', 'frow pick'); b.type = 'button'; b.setAttribute('aria-pressed', on ? 'true' : 'false');
      b.appendChild(el('span', 'ficon', on ? '☑' : '☐')); b.appendChild(el('span', 'fname', m.name));
      b.appendChild(el('span', 'fdays', daysLabel(m.days)));
      b.addEventListener('click', function () {
        var now2 = b.getAttribute('aria-pressed') !== 'true';
        b.setAttribute('aria-pressed', now2 ? 'true' : 'false'); b.firstChild.textContent = now2 ? '☑' : '☐';
      });
      b.dataset.id = m.id; picks.appendChild(b);
    });
    var row = el('div', 'btnrow');
    var save = el('button', 'nextbtn', L.t('Save')); save.type = 'button';
    save.addEventListener('click', function () {
      var changed = 0;
      Array.prototype.forEach.call(picks.children, function (b) {
        var m = Meals.d[b.dataset.id]; if (!m) return;
        var want = b.getAttribute('aria-pressed') === 'true', has = (m.days || []).indexOf(day) >= 0;
        if (want === has) return;
        var copy = JSON.parse(JSON.stringify(m));
        copy.days = want ? (copy.days || []).concat([day]) : copy.days.filter(function (d) { return d !== day; });
        Meals.d[m.id] = copy; Meals.d[m.id].updated = now(); changed++;
      });
      if (changed) Meals.save();
      s.close(); renderDay(); renderFood(); if (changed) toast(L.t('Saved ✓'));
    });
    var add = el('button', 'ghost', L.t('New meal')); add.type = 'button';
    add.addEventListener('click', function () {
      s.close();
      openMealEditor(null, function () { renderDay(); }, { type: type, days: [day] });
    });
    row.appendChild(save); row.appendChild(add); box.appendChild(row);
  }

  // Bring the current step into view: sideways in horizontal mode, down the page in vertical mode.
  function scrollToCurrent(host, curEl, smooth) {
    if (!curEl) return;
    var li = curEl.closest('li');
    try {
      if (layout === 'h') host.scrollTo({ left: li.offsetLeft - (host.clientWidth - li.offsetWidth) / 2, behavior: smooth ? 'smooth' : 'auto' });
      else if (smooth) curEl.scrollIntoView({ block: 'center', behavior: 'smooth' });
    } catch (err) {}
  }

  /* ---------- Week tab ---------- */
  function renderWeek() {
    var t = $('#wk'); t.innerHTML = '';
    var head = el('tr'); ['Day', 'Plan', 'Night'].forEach(function (h) { head.appendChild(el('th', null, L.t(h))); }); t.appendChild(head);
    Plan.data.week.forEach(function (w) {
      var tr = el('tr');
      tr.appendChild(el('td', null, L.t(w.day)));
      tr.appendChild(el('td', null, L.pick(w.plan, w.plan_es)));
      tr.appendChild(el('td', null, L.pick(w.night, w.night_es)));
      t.appendChild(tr);
    });
    var ul = $('#rules'); ul.innerHTML = '';
    Plan.data.rules.forEach(function (r) {
      var li = el('li');
      if (r.label) { li.appendChild(el('b', null, L.pick(r.label, r.label_es) + ':')); li.appendChild(document.createTextNode(' ')); }
      li.appendChild(document.createTextNode(L.pick(r.text, r.es)));
      ul.appendChild(li);
    });
    $('#rulesCard').hidden = !Plan.data.rules.length;
  }

  /* ---------- Workout, Food, Menu: cards from the plan file ---------- */
  // A card can have: title, text, items [{name, tag, text}], steps [..], moves [{name, how}],
  // table [[a, b]], chips [..], after, note. Each text can have a Spanish twin: title_es, text_es...
  function pk(o, k) { return L.pick(o[k], o[k + '_es']); }
  function renderCards(hostId, cards) {
    var host = $(hostId); host.innerHTML = '';
    if (!cards || !cards.length) { host.appendChild(el('p', 'muted', L.t('Nothing here yet. Add it to your plan file.'))); return; }
    cards.forEach(function (c) {
      var card = el('div', 'card');
      if (c.title) card.appendChild(el('h2', null, pk(c, 'title')));
      if (c.text) card.appendChild(el('p', 'muted', pk(c, 'text')));
      if (Array.isArray(c.moves)) c.moves.forEach(function (m, i) {
        var d = el('div', 'mv'); d.appendChild(el('span', 'n', String(i + 1)));
        var b = el('div'); b.appendChild(el('b', null, pk(m, 'name'))); b.appendChild(el('span', 'muted', pk(m, 'how')));
        d.appendChild(b); card.appendChild(d);
      });
      if (Array.isArray(c.items)) {
        var rot = el('div', 'rot');
        c.items.forEach(function (it) {
          var d = el('div', 'it'); d.appendChild(el('b', null, pk(it, 'name')));
          if (it.tag) { d.appendChild(document.createTextNode(' ')); d.appendChild(el('span', 'muted', pk(it, 'tag'))); }
          if (it.text) d.appendChild(el('div', null, pk(it, 'text')));
          rot.appendChild(d);
        });
        card.appendChild(rot);
      }
      if (Array.isArray(c.steps)) {
        var ol = el('ol', 'steps');
        (L.lang === 'es' && Array.isArray(c.steps_es) ? c.steps_es : c.steps).forEach(function (s) { ol.appendChild(el('li', null, s)); });
        card.appendChild(ol);
      }
      if (Array.isArray(c.table)) {
        var wrap = el('div', 'wkwrap'), tb = el('table', 'mt');
        c.table.forEach(function (row) { var tr = el('tr'); (row || []).forEach(function (cell) { tr.appendChild(el('td', null, cell)); }); tb.appendChild(tr); });
        wrap.appendChild(tb); card.appendChild(wrap);
      }
      if (Array.isArray(c.chips)) {
        var have = el('div', 'have'); c.chips.forEach(function (n) { have.appendChild(el('span', null, n)); }); card.appendChild(have);
      }
      if (c.after) card.appendChild(el('p', 'muted after', pk(c, 'after')));
      if (c.note) card.appendChild(el('div', 'note', pk(c, 'note')));
      host.appendChild(card);
    });
  }

  /* ---------- Shopping lists ---------- */
  // Lists are kept in progress.json (Progress.d.lists) so they sync. A list:
  //   { id, name, status: 'active' | 'done', days, created, updated,
  //     items: [{ key, name, group, qty, meals: [{ name, qty, times }], store, aisle, price, state: '' | 'found' | 'missing', foundAt, extra }] }
  // Progress.d.itemInfo remembers, for each thing, the store, aisle and last price, so the next list is already sorted.
  var shopView = readJSON('week.shopView', 'current');   // 'current' | 'done'
  var openListId = readJSON('week.openList', '');
  var listTab = 'buy';      // 'buy' | 'found' | 'missing'
  var storeFilter = '';     // '' = every store
  var sortStore = null;     // the store picked while assigning stores ('' = none picked yet); null = not assigning
  var NO_STORE = '-';
  var openItems = {};       // things whose aisle/price editor is open
  var itemQuery = '';       // what is typed in Search the list

  // Words that don't change what you buy: "2 small garlic cloves, minced" is garlic.
  var FILLER = ['small', 'medium', 'large', 'big', 'fresh', 'roughly', 'finely', 'chopped', 'diced', 'minced', 'sliced', 'shredded', 'grated', 'optional', 'clove', 'extra'];
  // "Sour oranges, for the chorizo" and "sour orange" are the same thing.
  function ingKey(name) {
    var k = String(name || '').toLowerCase().replace(/\([^)]*\)/g, ' ').replace(/[.,;:].*$/, '')
      .replace(/[^a-z0-9ñáéíóúü ]+/g, ' ').replace(/\s+/g, ' ').trim();
    return k.replace(/^of /, '').split(' ').map(function (w) { return w.length > 3 ? w.replace(/oes$/, 'o').replace(/([^s])s$/, '$1') : w; })
      .filter(function (w) { return FILLER.indexOf(w) < 0; }).join(' ');
  }
  function storeName(s) { return String(s || '').replace(/^\s*\d+[.)]\s*/, '').trim(); }
  function storeNames() {
    var seen = {}, out = [];
    function add(n) { n = storeName(n); if (n && !seen[n]) { seen[n] = 1; out.push(n); } }
    ((Plan.data && Plan.data.shopping && Plan.data.shopping.stores) || []).forEach(function (s) { add(s.store); });
    var extra = Progress.d.stores || {};
    Object.keys(extra).sort(function (a, b) { return (extra[a].created || 0) - (extra[b].created || 0); })
      .forEach(function (k) { if (!extra[k].deleted) add(extra[k].name); });
    return out;
  }
  // What you told the app last time about a thing: { store, aisle, price }.
  function infoFor(key) {
    var r = (Progress.d.itemInfo || {})[key] || {}, old = (Progress.d.itemStore || {})[key];
    return { store: r.store != null ? r.store : (old && old.store) || '', aisle: r.aisle || '', price: r.price || '' };
  }
  function storeFor(key) { return infoFor(key).store; }
  function remember(it) {
    if (it.extra && !it.key) return;
    Progress.d.itemInfo = Progress.d.itemInfo || {};
    var prev = infoFor(it.key);
    Progress.d.itemInfo[it.key] = { store: it.store || '', aisle: it.aisle || prev.aisle || '', price: it.price || prev.price || '', updated: now() };
  }
  // Store order: the order you found things in on your last finished list. Stores not used there keep their place after.
  function orderedStores() {
    var names = storeNames(), last = lists('done')[0], first = {};
    if (last) (last.items || []).forEach(function (it) {
      if (it.state === 'found' && it.store && it.foundAt && (!first[it.store] || it.foundAt < first[it.store])) first[it.store] = it.foundAt;
    });
    return names.map(function (n, i) { return { n: n, i: i, t: first[n] || Infinity }; })
      .sort(function (a, b) { return a.t - b.t || a.i - b.i; }).map(function (x) { return x.n; });
  }
  function money(n) { var v = parseFloat(String(n).replace(/[^0-9.]/g, '')); return isFinite(v) ? v : 0; }
  function fmtMoney(v) { return 'L ' + v.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function aisleCmp(a, b) {
    var x = String(a.aisle || ''), y = String(b.aisle || '');
    if (!x !== !y) return x ? -1 : 1;
    return x.localeCompare(y, undefined, { numeric: true }) || byGroup(a, b);
  }

  // ----- amounts: "1 1/2 lb / 680g" -> 1.5 lb; "4 to 5 lb" -> 4 to 5 lb -----
  var FRAC = { '¼': 0.25, '½': 0.5, '¾': 0.75, '⅓': 1 / 3, '⅔': 2 / 3, '⅛': 0.125 };
  var U_NORM = [[/^(lbs?|pounds?|libras?)$/, 'lb'], [/^(oz|ounces?|onzas?)$/, 'oz'], [/^(g|gr|grams?|gramos?)$/, 'g'],
    [/^(kg|kilos?|kilograms?)$/, 'kg'], [/^(cups?|c|tazas?)$/, 'cup'], [/^(tbsps?|tablespoons?|cdas?)$/, 'tbsp'],
    [/^(tsps?|teaspoons?|cditas?)$/, 'tsp'], [/^ml$/, 'ml'], [/^(l|liters?|litres?|litros?)$/, 'l'], [/^(cloves?|dientes?)$/, 'clove'],
    [/^(cans?|tins?|latas?)$/, 'can'], [/^(bunch(es)?|manojos?)$/, 'bunch'], [/^(slices?|rodajas?)$/, 'slice'], [/^(packets?|packs?|paquetes?)$/, 'pack']];
  function toNum(s) {
    s = String(s).trim();
    if (FRAC[s]) return FRAC[s];
    var m = /^(\d+)\s+(\d+)\/(\d+)$/.exec(s); if (m) return +m[1] + m[2] / m[3];
    m = /^(\d+)\/(\d+)$/.exec(s); if (m) return m[1] / m[2];
    m = /^(\d+)\s*([¼½¾⅓⅔⅛])$/.exec(s); if (m) return +m[1] + FRAC[m[2]];
    return parseFloat(s.replace(',', '.'));
  }
  var NUM = '(\\d+\\s+\\d+\\/\\d+|\\d+\\/\\d+|\\d+\\s*[¼½¾⅓⅔⅛]|\\d+(?:[.,]\\d+)?|[¼½¾⅓⅔⅛])';
  var AMT_RE = new RegExp('^' + NUM + '(?:\\s*(?:-|–|to|a)\\s*' + NUM + ')?\\s*([a-záéíóúñ]+\\.?)?', 'i');
  function parseQty(q) {
    var m = AMT_RE.exec(String(q || '').split(/\s\/\s/)[0].trim());
    if (!m) return null;
    var lo = toNum(m[1]), hi = m[2] ? toNum(m[2]) : lo, w = (m[3] || '').toLowerCase().replace(/\.$/, ''), unit = '';
    for (var i = 0; i < U_NORM.length; i++) if (U_NORM[i][0].test(w)) { unit = U_NORM[i][1]; break; }
    return isFinite(lo) && isFinite(hi) ? { lo: lo, hi: hi, unit: unit } : null;
  }
  function fmtNum(n) { return String(Math.round(n * 100) / 100); }
  // The suggested amount for the whole list: each meal's amount times how many of the picked days it is on.
  function suggest(meals) {
    var b = {}, order = [];
    meals.forEach(function (m) {
      var q = parseQty(m.qty); if (!q) return;
      if (!b[q.unit]) { b[q.unit] = { lo: 0, hi: 0 }; order.push(q.unit); }
      b[q.unit].lo += q.lo * m.times; b[q.unit].hi += q.hi * m.times;
    });
    return order.map(function (u) {
      var x = b[u], n = fmtNum(x.lo) + (x.hi !== x.lo ? ' ' + L.t('to') + ' ' + fmtNum(x.hi) : '');
      return u ? n + ' ' + u : '× ' + n;
    }).join(' + ');
  }

  // Recipe lines that are not something to buy: "ONE filling of choice, below", "see note".
  var NOT_FOOD = /\bof (your )?choice\b|\bfilling\b|\bsee (the )?(note|below|above|recipe)\b|\bbelow\b|\babove\b/i;
  // Automatic stores: new lists use the store you picked for each thing last time.
  function autoStores() { var p = (Progress.d.prefs || {}).autoStores; return p ? !!p.on : true; }
  function setAutoStores(on) { Progress.d.prefs = Progress.d.prefs || {}; Progress.d.prefs.autoStores = { on: on, updated: now() }; Progress.save(); }
  // Everything the meals on the picked days need, one line per ingredient.
  function buildItems(days) {
    var map = {}, order = [];
    toArr(Meals.d).forEach(function (m) {
      if (!m || m.deleted) return;
      var times = (m.days || []).filter(function (d) { return days.indexOf(d) >= 0; }).length;
      if (!times) return;
      (m.ingredients || []).forEach(function (i) {
        if (!i || !i.name) return;
        splitEach(i.name).forEach(function (name) {
          var k = ingKey(name);
          if (!k || k === 'water' || NOT_FOOD.test(name.replace(/\([^)]*\)/g, ''))) return;
          if (!map[k]) { map[k] = { key: k, name: name, group: i.group || guessGroup(name), meals: [] }; order.push(k); }
          map[k].meals.push({ name: m.name, qty: i.qty || '', times: times });
        });
      });
    });
    return order.map(function (k) {
      var it = map[k];
      var inf = infoFor(k);
      it.qty = suggest(it.meals); it.store = autoStores() ? inf.store : ''; it.aisle = inf.aisle; it.price = ''; it.state = ''; it.extra = false;
      return it;
    }).sort(byGroup);
  }
  function byGroup(a, b) {
    var ga = GROUPS.indexOf(a.group), gb = GROUPS.indexOf(b.group);
    return (ga < 0 ? 99 : ga) - (gb < 0 ? 99 : gb) || String(a.name).localeCompare(String(b.name));
  }
  function lists(status) {
    var all = Progress.d.lists || {};
    return Object.keys(all).map(function (k) { return all[k]; })
      .filter(function (l) { return l && !l.deleted && l.status === status; })
      .sort(function (a, b) { return (b.updated || 0) - (a.updated || 0); });
  }
  function saveList(l) {
    l.updated = now();
    Progress.d.lists = Progress.d.lists || {};
    Progress.d.lists[l.id] = l;
    Progress.save(); renderShop();
  }
  function shortDate(ts) { return new Date(ts).toLocaleDateString(L.lang === 'es' ? 'es-HN' : 'en-US', { month: 'short', day: 'numeric' }); }
  function newId() { return 'l-' + now().toString(36) + Math.random().toString(36).slice(2, 6); }

  // Step 1: which days. Step 2: what you already have (or Skip). Then the list.
  function newListFlow() {
    var s = makeSheet(L.t('New shopping list')), box = s.box;
    box.appendChild(el('p', 'muted small', L.t('Pick the days to shop for. The list uses the meals assigned to those days in the Food tab.')));
    var dayRow = el('div', 'daypick');
    P.ORDER.forEach(function (d) {
      var b = el('button', 'chip', L.t(LABEL[d])); b.type = 'button'; b.dataset.d = d; b.setAttribute('aria-pressed', 'true');
      b.addEventListener('click', function () { b.setAttribute('aria-pressed', b.getAttribute('aria-pressed') === 'true' ? 'false' : 'true'); });
      dayRow.appendChild(b);
    });
    box.appendChild(dayRow);
    var nm = el('input'); nm.type = 'text'; nm.className = 'urlin'; nm.maxLength = 60; nm.autocomplete = 'off';
    nm.value = L.t('Groceries') + ' ' + shortDate(now());
    var w = el('label', 'field'); w.appendChild(el('span', 'flabel', L.t('Name'))); w.appendChild(nm); box.appendChild(w);
    var go = el('button', 'nextbtn', L.t('Next')); go.type = 'button'; box.appendChild(go);
    go.addEventListener('click', function () {
      var days = Array.prototype.filter.call(dayRow.children, function (b) { return b.getAttribute('aria-pressed') === 'true'; }).map(function (b) { return b.dataset.d; });
      if (!days.length) { toast(L.t('Pick at least one day.')); return; }
      var items = buildItems(days);
      s.close();
      var make = function (kept) {
        var l = { id: newId(), name: nm.value.trim() || L.t('Groceries'), status: 'active', days: days, created: now(), items: kept };
        openListId = l.id; writeJSON('week.openList', openListId); listTab = 'buy'; storeFilter = '';
        shopView = 'current'; writeJSON('week.shopView', shopView);
        sortStore = null;
        saveList(l);
        if (!kept.length) toast(L.t('No ingredients for those days yet. Add things by hand below.'));
      };
      if (!items.length) make([]); else haveCheck(items, make);
    });
  }
  // "What do you already have?" Tick them and they stay off the list. Skip keeps everything.
  function haveCheck(items, done) {
    var s = makeSheet(L.t('What do you already have?')), box = s.box;
    box.appendChild(el('p', 'muted small', L.t('Tick what is already at home so you do not buy it twice. Or tap Skip.')));
    var picks = {};
    var wrap = el('div', 'havelist');
    var lastGroup = '';
    items.forEach(function (it) {
      if (it.group !== lastGroup) { wrap.appendChild(el('div', 'sub', L.t(it.group || 'Other'))); lastGroup = it.group; }
      var b = el('button', 'frow pick'); b.type = 'button'; b.setAttribute('aria-pressed', 'false');
      b.appendChild(el('span', 'tick', ''));
      var t = el('span', 'grow'); t.appendChild(el('span', null, it.name)); if (it.qty) t.appendChild(el('span', 'qty', it.qty));
      b.appendChild(t);
      b.addEventListener('click', function () {
        var on = b.getAttribute('aria-pressed') !== 'true'; b.setAttribute('aria-pressed', on ? 'true' : 'false');
        if (on) picks[it.key] = 1; else delete picks[it.key];
      });
      wrap.appendChild(b);
    });
    box.appendChild(wrap);
    var row = el('div', 'btnrow stickyrow');
    var ok = el('button', 'nextbtn', L.t('Make the list')); ok.type = 'button';
    var skip = el('button', 'ghost', L.t('Skip')); skip.type = 'button';
    ok.addEventListener('click', function () { s.close(); done(items.filter(function (it) { return !picks[it.key]; })); });
    skip.addEventListener('click', function () { s.close(); done(items); });
    row.appendChild(ok); row.appendChild(skip); box.appendChild(row);
  }
  // A list that is not from the meals: give it a name, add items now if you like, then Create.
  function emptyList() {
    var s = makeSheet(L.t('New empty list')), box = s.box;
    var f = el('form', 'mealform'); box.appendChild(f);
    var w1 = el('label', 'field'); w1.appendChild(el('span', 'flabel', L.t('1. Name of the list')));
    var nm = el('input'); nm.type = 'text'; nm.className = 'urlin'; nm.maxLength = 60; nm.autocomplete = 'off';
    nm.placeholder = L.t('e.g. Pharmacy, Hardware store'); w1.appendChild(nm); f.appendChild(w1);
    var w2 = el('label', 'field'); w2.appendChild(el('span', 'flabel', L.t('2. Items (optional), one per line')));
    var its = el('textarea'); its.rows = 5; its.placeholder = L.t('Toilet paper') + '\n' + L.t('Soap');
    w2.appendChild(its); f.appendChild(w2);
    f.appendChild(el('p', 'muted small', L.t('You can add items later with the + button or the box at the top of the list.')));
    var go = el('button', 'nextbtn', L.t('Create list')); go.type = 'submit'; f.appendChild(go);
    f.addEventListener('submit', function (e) {
      e.preventDefault();
      var name = nm.value.trim();
      if (!name) { nm.focus(); toast(L.t('Give the list a name.')); return; }
      var l = { id: newId(), name: name, status: 'active', days: [], created: now(), items: [] };
      its.value.split(/\n+/).map(function (x) { return x.trim(); }).filter(Boolean).forEach(function (n) { addExtra(l, n, '', ''); });
      openListId = l.id; writeJSON('week.openList', openListId); listTab = 'buy'; storeFilter = '';
      shopView = 'current'; writeJSON('week.shopView', shopView);
      s.close(); saveList(l); toast(L.t('List created ✓'));
    });
    nm.focus();
  }
  function useAgain(old) {
    var items = (old.items || []).map(function (it) {
      var c = JSON.parse(JSON.stringify(it)), inf = infoFor(it.key);
      c.state = ''; c.price = ''; delete c.foundAt; c.store = autoStores() ? (inf.store || it.store || '') : ''; c.aisle = inf.aisle || it.aisle || ''; return c;
    });
    var make = function (kept) {
      var l = { id: newId(), name: old.name, status: 'active', days: old.days || [], created: now(), items: kept };
      openListId = l.id; writeJSON('week.openList', openListId); listTab = 'buy'; storeFilter = '';
      shopView = 'current'; writeJSON('week.shopView', shopView);
      saveList(l); toast(L.t('Ready in Current lists ✓'));
    };
    if (!items.length) make([]); else haveCheck(items, make);
  }
  function showMeals(it, l) {
    var s = makeSheet(it.name), box = s.box;
    box.appendChild(el('div', 'sub', L.t('Used in')));
    var ul = el('ul', 'ing');
    (it.meals || []).forEach(function (m) {
      var li = el('li'); li.appendChild(el('span', null, m.name));
      li.appendChild(el('span', 'qty', (m.qty ? m.qty + ' · ' : '') + m.times + ' ' + L.t(m.times === 1 ? 'day' : 'days')));
      ul.appendChild(li);
    });
    box.appendChild(ul);
    if (it.qty) box.appendChild(el('p', 'muted small', L.t('Suggested for the list') + ': ' + it.qty + '. ' + L.t('Only a suggestion: check the recipes.')));
    if (l) {
      var rm = el('button', 'ghost danger', L.t('Remove from this list')); rm.type = 'button';
      rm.addEventListener('click', function () { l.items = l.items.filter(function (x) { return x !== it; }); s.close(); saveList(l); toast(L.t('Removed')); });
      box.appendChild(rm);
    }
  }
  function renderShop() {
    var s = Plan.data.shopping || {};
    $('#shopIntro').textContent = s.intro ? pk(s, 'intro') : '';
    var host = $('#shop'); host.innerHTML = '';
    var act = lists('active'), done = lists('done');

    var seg = el('div', 'seg shopseg'); seg.setAttribute('role', 'group');
    [['current', L.t('Current lists') + (act.length ? ' (' + act.length + ')' : '')], ['done', L.t('Done') + (done.length ? ' (' + done.length + ')' : '')]].forEach(function (x) {
      var b = el('button', null, x[1]); b.type = 'button'; b.setAttribute('aria-pressed', shopView === x[0] ? 'true' : 'false');
      b.addEventListener('click', function () { shopView = x[0]; writeJSON('week.shopView', shopView); sortStore = null; renderShop(); });
      seg.appendChild(b);
    });
    host.appendChild(seg);

    if (shopView === 'current') {
      var row = el('div', 'addrow2');
      var nb = el('button', 'nextbtn', '🛒 ' + L.t('New list from the week')); nb.type = 'button'; nb.addEventListener('click', newListFlow);
      var eb = el('button', 'ghost', '+ ' + L.t('Empty list')); eb.type = 'button'; eb.addEventListener('click', emptyList);
      row.appendChild(nb); row.appendChild(eb); host.appendChild(row);
      if (!act.length) host.appendChild(el('p', 'muted', L.t('No lists yet. Make one from the meals of the week, or start an empty one.')));
      // Open the newest list unless you closed it yourself ('-').
      if (act.length && openListId !== '-' && !act.some(function (l) { return l.id === openListId; })) openListId = act[0].id;
      act.forEach(function (l) { host.appendChild(listCard(l, l.id === openListId)); });
    } else {
      if (!done.length) host.appendChild(el('p', 'muted', L.t('Finished lists show up here, so you can use them again.')));
      done.forEach(function (l) { host.appendChild(listCard(l, l.id === openListId)); });
    }
  }

  function listCard(l, open) {
    var card = el('div', 'card slist' + (open ? ' open' : ''));
    // Lists made before the non-food check: drop lines like "ONE filling of choice, below".
    var clean = (l.items || []).filter(function (i) { return i.extra || !NOT_FOOD.test(String(i.name).replace(/\([^)]*\)/g, '')); });
    if (clean.length !== (l.items || []).length) { l.items = clean; l.updated = now(); Progress.d.lists[l.id] = l; Progress.save(); }
    var items = l.items || [];
    var nFound = items.filter(function (i) { return i.state === 'found'; }).length;
    var nMiss = items.filter(function (i) { return i.state === 'missing'; }).length;
    var nBuy = items.length - nFound - nMiss;
    var spent = items.reduce(function (t, i) { return t + (i.state === 'found' ? money(i.price) : 0); }, 0);

    var head = el('button', 'slhead'); head.type = 'button'; head.setAttribute('aria-expanded', open ? 'true' : 'false');
    head.appendChild(el('h2', null, l.name));
    var meta = (l.days && l.days.length ? daysLabel(l.days) + ' · ' : '') + nFound + ' ' + L.t('of') + ' ' + items.length + ' ' + L.t('found');
    if (l.total) meta += ' · ' + L.t('Total') + ' ' + fmtMoney(money(l.total));
    else if (spent) meta += ' · ' + fmtMoney(spent);
    if (l.status === 'done') meta = L.t('Finished') + ' ' + shortDate(l.updated) + ' · ' + meta;
    head.appendChild(el('span', 'muted small', meta));
    head.addEventListener('click', function () { openListId = open ? '-' : l.id; writeJSON('week.openList', openListId); listTab = 'buy'; storeFilter = ''; sortStore = null; renderShop(); });
    card.appendChild(head);
    if (!open) {
      if (l.status === 'done') card.appendChild(doneButtons(l));
      else {
        var cr = el('div', 'btnrow');
        var ob = el('button', 'ghost', L.t('Open')); ob.type = 'button'; ob.addEventListener('click', function () { head.click(); });
        var db = el('button', 'ghost danger', '🗑 ' + L.t('Delete')); db.type = 'button'; db.addEventListener('click', function () { deleteList(l); });
        cr.appendChild(ob); cr.appendChild(db); card.appendChild(cr);
      }
      return card;
    }

    var stores = orderedStores();
    var assigning = sortStore !== null && listTab === 'buy';

    // 1. Stores, at the top. Assigning: pick a store, then tap the things you buy there.
    var sbar = el('div', 'storebar' + (assigning ? ' on' : ''));
    var stitle = el('div', 'storetitle');
    stitle.appendChild(el('b', null, assigning ? L.t('Assign store') : L.t('Stores')));
    if (listTab === 'buy') {
      var sb = el('button', assigning ? 'nextbtn slim' : 'ghost small', assigning ? L.t('Done') : '🏪 ' + L.t('Assign store')); sb.type = 'button';
      sb.addEventListener('click', function () { sortStore = assigning ? null : ''; renderShop(); });
      stitle.appendChild(sb);
    }
    sbar.appendChild(stitle);
    if (assigning) sbar.appendChild(el('p', 'stepline', sortStore ? '② ' + L.t('Now tap the things you buy at') + ' ' + sortStore + '.' : '① ' + L.t('Tap a store button below.')));
    else if (listTab === 'buy') {
      // Automatic: new lists put each thing in the store you used last time.
      var auto = el('label', 'cookmode autostore');
      var ac = el('input'); ac.type = 'checkbox'; ac.setAttribute('role', 'switch'); ac.checked = autoStores();
      var at = el('span'); at.appendChild(el('b', null, L.t('Assign stores automatically')));
      at.appendChild(el('span', 'muted small', L.t('New lists use the store you picked for each thing last time.')));
      auto.appendChild(ac); auto.appendChild(at); sbar.appendChild(auto);
      ac.addEventListener('change', function () { setAutoStores(ac.checked); toast(L.t(ac.checked ? 'On for new lists' : 'Off for new lists')); });
    }
    var srow = el('div', 'storerow');
    function storeChip(label, val) {
      var on = assigning ? sortStore === val : storeFilter === val;
      var b = el('button', (assigning ? 'storebtn' : 'mealchip change storechip'), (assigning && on ? '✓ ' : '') + label); b.type = 'button';
      b.setAttribute('aria-pressed', on ? 'true' : 'false');
      b.addEventListener('click', function () { if (assigning) sortStore = val; else storeFilter = storeFilter === val ? '' : val; renderShop(); });
      srow.appendChild(b);
    }
    if (!assigning) storeChip(L.t('All stores'), '');
    stores.forEach(function (n) { storeChip(n, n); });
    var plus = el('button', 'mealchip change', '+ ' + L.t('Other store')); plus.type = 'button';
    plus.addEventListener('click', function () {
      var n = window.prompt(L.t('Name of the store'));
      n = n && n.trim().slice(0, 40); if (!n) return;
      if (storeNames().indexOf(n) < 0) {
        Progress.d.stores = Progress.d.stores || {};
        Progress.d.stores['st-' + now().toString(36)] = { name: n, created: now(), updated: now() };
        Progress.save();
      }
      if (assigning) sortStore = n;
      renderShop();
    });
    srow.appendChild(plus);
    sbar.appendChild(srow);
    if (assigning) {
      // Bulk: put many things in the picked store at once (or take them all out).
      var bulk = el('div', 'bulkrow');
      bulk.appendChild(el('span', 'flabel', L.t('Bulk selection') + (sortStore ? ' → ' + sortStore : '')));
      var brow = el('div', 'btnrow');
      function bulkBtn(label, fn) {
        var b = el('button', 'ghost', L.t(label)); b.type = 'button';
        b.addEventListener('click', function () {
          if (!sortStore) { toast(L.t('Pick a store first.')); return; }
          items.forEach(function (it) { if (!it.state && fn(it)) { remember(it); } });
          saveList(l);
        });
        brow.appendChild(b);
      }
      bulkBtn('Select all without a store', function (it) { if (it.store) return false; it.store = sortStore; return true; });
      bulkBtn('Select all', function (it) { it.store = sortStore; return true; });
      bulkBtn('Unselect all', function (it) { if (it.store !== sortStore) return false; it.store = ''; return true; });
      bulk.appendChild(brow); sbar.appendChild(bulk);
    }
    card.appendChild(sbar);

    // 2. Tabs inside the list: what is left, what you found, what you could not find.
    var tabs = el('div', 'seg listtabs'); tabs.setAttribute('role', 'group');
    [['buy', L.t('To buy'), nBuy], ['found', L.t('Found'), nFound], ['missing', L.t('Not found'), nMiss]].forEach(function (x) {
      var b = el('button', null, x[1] + ' (' + x[2] + ')'); b.type = 'button'; b.setAttribute('aria-pressed', listTab === x[0] ? 'true' : 'false');
      b.addEventListener('click', function () { listTab = x[0]; sortStore = null; renderShop(); });
      tabs.appendChild(b);
    });
    card.appendChild(tabs);
    if (spent) card.appendChild(el('p', 'spent', L.t('Spent so far') + ': ' + fmtMoney(spent)));
    if (listTab === 'buy' && !assigning && nBuy) card.appendChild(el('p', 'muted small hint', L.t('☑ Tick a thing when it is in your cart. Tap ✎ for aisle, price, Not found or Remove.')));

    // 3. Anything else: soap, paper towels...
    if (listTab === 'buy' && !assigning) {
      var add = el('form', 'addline');
      var inp = el('input'); inp.type = 'text'; inp.className = 'addin urlin'; inp.maxLength = 80; inp.autocomplete = 'off';
      inp.placeholder = L.t('Add an item (toilet paper, soap…)');
      inp.setAttribute('aria-label', L.t('Add an item (toilet paper, soap…)'));
      var ab = el('button', 'nextbtn slim', L.t('Add')); ab.type = 'submit';
      add.appendChild(inp); add.appendChild(ab);
      add.addEventListener('submit', function (e) {
        e.preventDefault();
        var n = inp.value.trim(); if (!n) return;
        if (!addExtra(l, n, '', storeFilter)) return;
        saveList(l);
        setTimeout(function () { var i = $('#shop .addin'); if (i) i.focus(); }, 30);
      });
      card.appendChild(add);
    }

    // Search: hides the things that don't match, as you type.
    if ((l.items || []).length > 6) {
      var sw = el('input'); sw.type = 'search'; sw.className = 'urlin itemsearch'; sw.placeholder = '🔍 ' + L.t('Search the list'); sw.autocomplete = 'off';
      sw.setAttribute('aria-label', L.t('Search the list')); sw.value = itemQuery;
      sw.addEventListener('input', function () { itemQuery = sw.value; applySearch(card); });
      card.appendChild(sw);
    }
    // 4. The things, grouped by store (in your usual order), then by aisle. Things with no store come first.
    var shown = items.filter(function (it) {
      if ((it.state || '') !== (listTab === 'buy' ? '' : listTab)) return false;
      if (!assigning && storeFilter) return (it.store || '') === storeFilter;
      return true;
    });
    if (!shown.length) card.appendChild(el('p', 'muted', listTab === 'buy' ? (items.length ? L.t('Nothing left to buy here.') : L.t('This list is empty. Add things above.'))
      : listTab === 'found' ? L.t('Tick things in To buy as you find them.') : L.t('Things you could not find show up here.')));
    var byStore = {};
    shown.forEach(function (it) { var k = stores.indexOf(it.store) >= 0 ? it.store : ''; (byStore[k] = byStore[k] || []).push(it); });
    var anyPlaced = shown.some(function (it) { return stores.indexOf(it.store) >= 0; });
    [''].concat(stores).forEach(function (st) {
      var group = byStore[st]; if (!group) return;
      var g = el('div', 'storegroup' + (!st && anyPlaced ? ' unplaced' : ''));
      var sub = group.reduce(function (t, i) { return t + (i.state === 'found' ? money(i.price) : 0); }, 0);
      var h = el('div', 'storehead');
      h.appendChild(el('span', null, st || (anyPlaced ? L.t('New things, no store yet') : L.t('No store yet')) + ' (' + group.length + ')'));
      if (sub) h.appendChild(el('span', 'muted small', fmtMoney(sub)));
      if (!st && anyPlaced && !assigning && listTab === 'buy') {
        var ab2 = el('button', 'ghost small', L.t('Assign these')); ab2.type = 'button';
        ab2.addEventListener('click', function () { sortStore = ''; renderShop(); window.scrollTo(0, card.offsetTop); });
        h.appendChild(ab2);
      }
      g.appendChild(h);
      group.sort(aisleCmp).forEach(function (it) { g.appendChild(itemRow(l, it, assigning)); });
      card.appendChild(g);
    });

    applySearch(card);
    var foot = el('div', 'btnrow');
    if (l.status === 'active') {
      var fin = el('button', 'nextbtn', L.t('Finish this list')); fin.type = 'button';
      fin.addEventListener('click', function () { finishList(l, spent); });
      foot.appendChild(fin);
      var del = el('button', 'ghost danger', L.t('Delete list')); del.type = 'button';
      del.addEventListener('click', function () { deleteList(l); });
      foot.appendChild(del);
    } else {
      foot.appendChild(doneButtons(l));
    }
    card.appendChild(foot);
    return card;
  }
  // Hide the things (and stores) that don't match what is typed in Search the list.
  function applySearch(card) {
    var q = itemQuery.trim().toLowerCase(), hits = 0;
    card.querySelectorAll('.storegroup').forEach(function (g) {
      var any = false;
      g.querySelectorAll('.it3').forEach(function (r) { var hit = !q || r.dataset.name.indexOf(q) >= 0; r.hidden = !hit; if (hit) { any = true; hits++; } });
      g.hidden = !any;
    });
    var none = card.querySelector('.nohits');
    if (q && !hits) { if (!none) { none = el('p', 'muted nohits', L.t('Nothing matches.')); var sw = card.querySelector('.itemsearch'); sw.parentNode.insertBefore(none, sw.nextSibling); } }
    else if (none) none.remove();
  }
  // An item that is not from a meal (toilet paper, soap…). Returns false if it is already on the list.
  function addExtra(l, n, qty, store) {
    var key = 'x-' + (ingKey(n) || now().toString(36));
    if ((l.items || []).some(function (i) { return i.key === key && !i.state; })) { toast(L.t('Already on the list.')); return false; }
    var inf = infoFor(key);
    l.items = (l.items || []).filter(function (i) { return i.key !== key; });
    l.items.push({ key: key, name: n, group: guessGroup(n), qty: qty || '', meals: [], store: store || inf.store, aisle: inf.aisle, price: '', state: '', extra: true });
    return true;
  }
  // The round + on the Shopping tab: add an item to the open list (or a new one).
  function openAddItem() {
    var act = lists('active');
    var l = act.filter(function (x) { return x.id === openListId; })[0] || act[0];
    var s = makeSheet(L.t('Add an item')), box = s.box;
    box.appendChild(el('p', 'muted small', l ? L.t('Goes on') + ': ' + l.name : L.t('A new list will be started for it.')));
    var f = el('form', 'mealform'); box.appendChild(f);
    function field(label, input) { var w = el('label', 'field'); w.appendChild(el('span', 'flabel', L.t(label))); w.appendChild(input); f.appendChild(w); return input; }
    var nm = el('input'); nm.type = 'text'; nm.className = 'urlin'; nm.maxLength = 80; nm.autocomplete = 'off'; nm.placeholder = L.t('Toilet paper');
    field('What do you need?', nm);
    var q = el('input'); q.type = 'text'; q.className = 'urlin'; q.maxLength = 30; q.autocomplete = 'off'; q.placeholder = L.t('e.g. 2 packs');
    field('How much (optional)', q);
    f.appendChild(el('span', 'flabel', L.t('Store (optional)')));
    var picked = '', srow = el('div', 'storerow');
    storeNames().forEach(function (n) {
      var b = el('button', 'mealchip change storechip', n); b.type = 'button'; b.setAttribute('aria-pressed', 'false');
      b.addEventListener('click', function () {
        picked = picked === n ? '' : n;
        srow.querySelectorAll('button').forEach(function (x) { x.setAttribute('aria-pressed', x.textContent === picked ? 'true' : 'false'); });
      });
      srow.appendChild(b);
    });
    f.appendChild(srow);
    var go = el('button', 'nextbtn', L.t('Add to the list')); go.type = 'submit'; f.appendChild(go);
    f.addEventListener('submit', function (e) {
      e.preventDefault();
      var n = nm.value.trim(); if (!n) { nm.focus(); return; }
      if (!l) { l = { id: newId(), name: L.t('List') + ' ' + shortDate(now()), status: 'active', days: [], created: now(), items: [] }; }
      if (!addExtra(l, n, q.value.trim(), picked)) return;
      openListId = l.id; writeJSON('week.openList', openListId); shopView = 'current'; writeJSON('week.shopView', shopView); listTab = 'buy';
      saveList(l); toast(L.t('Added') + ': ' + n);
      nm.value = ''; q.value = ''; nm.focus();             // stays open so you can add the next one
    });
    nm.focus();
  }
  function doneButtons(l) {
    var row = el('div', 'btnrow');
    var again = el('button', 'nextbtn', '↻ ' + L.t('Use again')); again.type = 'button';
    again.addEventListener('click', function () { useAgain(l); });
    var back = el('button', 'ghost', L.t('Back to current lists')); back.type = 'button';
    back.addEventListener('click', function () { l.status = 'active'; openListId = l.id; shopView = 'current'; writeJSON('week.shopView', shopView); saveList(l); });
    var del = el('button', 'ghost danger', '🗑 ' + L.t('Delete')); del.type = 'button';
    del.addEventListener('click', function () { deleteList(l); });
    row.appendChild(again); row.appendChild(back); row.appendChild(del);
    return row;
  }
  // "Are you sure?" in the app's own style, in case a delete button was tapped by accident.
  function askSure(title, text, yesLabel, onYes) {
    var s = makeSheet(title), box = s.box;
    box.classList.add('confirm');
    box.appendChild(el('p', 'warnline', text));
    var row = el('div', 'btnrow');
    var no = el('button', 'nextbtn', L.t('No, keep it')); no.type = 'button';
    var yes = el('button', 'ghost danger', '🗑 ' + yesLabel); yes.type = 'button';
    no.addEventListener('click', s.close);
    yes.addEventListener('click', function () { s.close(); onYes(); });
    row.appendChild(no); row.appendChild(yes); box.appendChild(row);
    no.focus();
  }
  // Finishing a list: you can write what the whole trip cost (or Skip).
  function finishList(l, spent) {
    var s = makeSheet(L.t('Finish this list')), box = s.box;
    var f = el('form', 'mealform'); box.appendChild(f);
    var w = el('label', 'field'); w.appendChild(el('span', 'flabel', L.t('Total you paid (optional)')));
    var t = el('input'); t.type = 'text'; t.inputMode = 'decimal'; t.className = 'urlin'; t.maxLength = 12; t.autocomplete = 'off';
    t.placeholder = 'L 0.00'; if (l.total) t.value = l.total;
    w.appendChild(t); f.appendChild(w);
    if (spent) f.appendChild(el('p', 'muted small', L.t('The prices you wrote add up to') + ' ' + fmtMoney(spent) + '.'));
    var row = el('div', 'btnrow');
    var ok = el('button', 'nextbtn', L.t('Save and finish')); ok.type = 'submit';
    var skip = el('button', 'ghost', L.t('Skip')); skip.type = 'button';
    row.appendChild(ok); row.appendChild(skip); f.appendChild(row);
    function done(total) {
      if (total) l.total = total; else delete l.total;
      l.status = 'done'; openListId = ''; writeJSON('week.openList', '');
      s.close(); saveList(l); toast(L.t('Moved to Done ✓'));
    }
    f.addEventListener('submit', function (e) { e.preventDefault(); done(t.value.trim().replace(/[^0-9.,]/g, '').replace(',', '.')); });
    skip.addEventListener('click', function () { done(''); });
    t.focus();
  }
  function deleteList(l) {
    var n = (l.items || []).length;
    askSure(L.t('Delete this list?'), '“' + l.name + '” · ' + n + ' ' + L.t(n === 1 ? 'thing' : 'things') + '. ' + L.t('This cannot be undone.'), L.t('Yes, delete it'), function () {
      Progress.d.lists[l.id] = { id: l.id, deleted: true, updated: now() }; Progress.save(); renderShop(); toast(L.t('List deleted'));
    });
  }
  function itemRow(l, it, assigning) {
    var r = el('div', 'it3' + (it.state === 'found' ? ' done' : '') + (assigning ? ' sorting' : ''));
    r.dataset.name = String(it.name).toLowerCase();
    var id = 'li-' + l.id + '-' + it.key.replace(/[^a-z0-9-]/gi, '_');
    var txt = el('span', 'itext');
    txt.appendChild(el('span', 'iname', it.name));
    var bits = [];
    if (it.qty) bits.push('~' + it.qty);
    if (assigning && it.aisle) bits.push(L.t('Aisle') + ' ' + it.aisle);
    if (bits.length) txt.appendChild(el('span', 'qty', bits.join(' · ')));
    if (assigning) {
      // Tap the thing to put it in the picked store (tap again to take it out).
      var b = el('button', 'frow pick'); b.type = 'button';
      var inStore = !!sortStore && it.store === sortStore;
      b.setAttribute('aria-pressed', inStore ? 'true' : 'false');
      b.appendChild(el('span', 'tick', '')); b.appendChild(txt);
      b.addEventListener('click', function () {
        if (!sortStore) { toast(L.t('Pick a store first.')); return; }
        it.store = it.store === sortStore ? '' : sortStore;
        remember(it); saveList(l);
      });
      r.appendChild(b);
      return r;
    }
    // Row: [checkbox] [name, and under it: amount · Aisle/Price ✎]. Everything else opens from ✎.
    var cb = el('input'); cb.type = 'checkbox'; cb.id = id; cb.checked = it.state === 'found';
    cb.setAttribute('aria-label', L.t('In the cart') + ': ' + it.name);
    var body = el('div', 'itbody');
    var lb = el('label', 'iname', it.name); lb.setAttribute('for', id);
    body.appendChild(lb);
    var meta = el('div', 'itmeta');
    if (it.qty) meta.appendChild(el('span', 'qty', '~' + it.qty));
    var isOpen = openItems[l.id + '|' + it.key];
    var info = el('button', 'infochip' + (isOpen ? ' on' : '')); info.type = 'button';
    info.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
    info.setAttribute('aria-label', L.t('Aisle and price') + ': ' + it.name);
    var shown2 = [];
    if (it.aisle) shown2.push(L.t('Aisle') + ' ' + it.aisle);
    if (it.price) shown2.push(fmtMoney(money(it.price)));
    info.textContent = (shown2.length ? shown2.join(' · ') : '+ ' + L.t('Aisle') + ' / ' + L.t('Price')) + ' ✎';
    if (!shown2.length) info.classList.add('empty');
    info.addEventListener('click', function () {
      var k = l.id + '|' + it.key;
      if (openItems[k]) delete openItems[k]; else openItems[k] = 1;
      renderShop();
      if (openItems[k]) setTimeout(function () { var f = document.getElementById(id + '-aisle'); if (f) f.focus(); }, 30);
    });
    meta.appendChild(info);
    body.appendChild(meta);
    r.appendChild(cb); r.appendChild(body);
    cb.addEventListener('change', function () {
      it.state = cb.checked ? 'found' : ''; if (cb.checked) it.foundAt = now(); else delete it.foundAt;
      saveList(l);
    });
    if (it.state === 'missing') {
      var bk = el('button', 'ghost small', L.t('Back to list')); bk.type = 'button';
      bk.addEventListener('click', function () { it.state = ''; saveList(l); });
      r.appendChild(bk); cb.hidden = true;
    }
    if (!isOpen) return r;

    // The editor: aisle, price, which meals use it, take it off the list. Kept for the next list too.
    var more = el('div', 'itmore');
    var ai = el('input'); ai.type = 'text'; ai.maxLength = 12; ai.value = it.aisle || ''; ai.placeholder = L.t('Aisle'); ai.autocomplete = 'off'; ai.id = id + '-aisle';
    ai.setAttribute('aria-label', L.t('Aisle') + ': ' + it.name);
    var pr = el('input'); pr.type = 'text'; pr.inputMode = 'decimal'; pr.maxLength = 10; pr.value = it.price || ''; pr.autocomplete = 'off';
    var last = infoFor(it.key).price;
    pr.placeholder = last && !it.price ? L.t('Price') + ' (' + L.t('last') + ' ' + last + ')' : L.t('Price') + ' L';
    pr.setAttribute('aria-label', L.t('Price') + ': ' + it.name);
    function keep() {
      it.aisle = ai.value.trim();
      it.price = pr.value.trim().replace(/[^0-9.,]/g, '').replace(',', '.');
      remember(it);
    }
    ai.addEventListener('change', function () { keep(); Progress.d.lists[l.id] = l; l.updated = now(); Progress.save(); });
    pr.addEventListener('change', function () { keep(); Progress.d.lists[l.id] = l; l.updated = now(); Progress.save(); });
    [ai, pr].forEach(function (f) { f.addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); ok.click(); } }); });
    var ok = el('button', 'nextbtn slim', L.t('Save')); ok.type = 'button';
    ok.addEventListener('click', function () { keep(); delete openItems[l.id + '|' + it.key]; saveList(l); });
    more.appendChild(ai); more.appendChild(pr); more.appendChild(ok);
    var more2 = el('div', 'itmore');
    if (it.meals && it.meals.length) {
      var mb = el('button', 'mealchip change small', (it.meals.length === 1 ? '1 ' + L.t('meal') : it.meals.length + ' ' + L.t('meals')) + ' ›'); mb.type = 'button';
      mb.setAttribute('aria-label', L.t('Which meals use it') + ': ' + it.name);
      mb.addEventListener('click', function () { showMeals(it, l); });
      more2.appendChild(mb);
    }
    if (!it.state) {
      var nf = el('button', 'ghost small', '🚫 ' + L.t('Not found')); nf.type = 'button';
      nf.addEventListener('click', function () { it.state = 'missing'; delete openItems[l.id + '|' + it.key]; saveList(l); toast(L.t('Moved to Not found')); });
      more2.appendChild(nf);
    }
    var rx = el('button', 'ghost small danger', '✕ ' + L.t('Remove from this list')); rx.type = 'button';
    rx.addEventListener('click', function () { l.items = l.items.filter(function (x) { return x !== it; }); saveList(l); toast(L.t('Removed') + ': ' + it.name); });
    more2.appendChild(rx);
    r.appendChild(more); r.appendChild(more2);
    return r;
  }

  /* ---------- Settings ---------- */
  function renderSettings() {
    var at = readJSON('week.planAt', 0), src = Progress.d.src;
    $('#planInfo').textContent = (Plan.data ? Plan.data.name : '') + ' · ' + L.t('updated') + ' ' + when(at);
    $('#planWhere').textContent = L.t('Plan file') + ': ' + (src && src.id ? src.where + ' › ' + src.name
      : DEMO ? L.t('this device (demo)') : 'OneDrive › Apps › My Week › plan.json');
    var w = $('#planWarn');
    w.textContent = Plan.missing ? L.t('That plan file is no longer in OneDrive (moved or deleted). The app keeps using the last copy. Choose the file again.')
      : Plan.broken ? L.t('Your plan file has a mistake, so the app keeps using the last good copy.') + ' (' + Plan.broken + ')' : '';
    w.hidden = !w.textContent;
    $('#pickPlan').hidden = DEMO;
    var t = Auth.tokens;
    $('#acctInfo').textContent = DEMO ? L.t('Demo mode: nothing is sent to OneDrive.') : (L.t('Signed in as') + ' ' + ((t && t.name) || '?'));
    $('#signOut').hidden = DEMO; $('#syncNow').hidden = DEMO;
    showSync();
  }

  /* ---------- Food tab: breakfast, lunch, dinner ---------- */
  var mealType = MEAL_TYPES.indexOf(readJSON('week.mealType', 'breakfast')) >= 0 ? readJSON('week.mealType', 'breakfast') : 'breakfast';
  var ADD_LABEL = { breakfast: '+ Add a breakfast', lunch: '+ Add a lunch', dinner: '+ Add a dinner', snack: '+ Add a snack', complement: '+ Add a complement' };
  function daysLabel(days) {
    var d = (days || []).slice().sort(function (a, b) { return P.ORDER.indexOf(a) - P.ORDER.indexOf(b); });
    if (!d.length) return L.t('Any day');
    if (d.length === 7) return L.t('Every day');
    return d.map(function (x) { return L.t(LABEL[x]); }).join(', ');
  }
  function renderFood() {
    document.querySelectorAll('#mealSeg button').forEach(function (b) { b.setAttribute('aria-pressed', b.dataset.m === mealType ? 'true' : 'false'); });
    $('#addMeal').textContent = L.t(ADD_LABEL[mealType]);
    var host = $('#mealList'); host.innerHTML = '';
    var list = Meals.list(mealType);
    if (!list.length) host.appendChild(el('p', 'muted', L.t('Nothing here yet. Tap + Add above.')));
    list.forEach(function (m) {
      var card = el('div', 'card meal');
      var h = el('div', 'mealhead');
      h.appendChild(el('h2', null, m.name));
      h.appendChild(el('span', 'mealdays', daysLabel(m.days)));
      card.appendChild(h);
      if (m.notes) card.appendChild(el('p', 'muted', m.notes));
      var facts = recipeFacts(m);
      if (facts) card.appendChild(el('p', 'facts', facts));
      var ing = (m.ingredients || []).filter(function (i) { return i && i.name; });
      if (ing.length) {
        card.appendChild(el('div', 'sub', L.t('Ingredients')));
        var ul = el('ul', 'ing');
        ing.forEach(function (i) {
          var li = el('li'); li.appendChild(el('span', null, i.name));
          if (i.qty) li.appendChild(el('span', 'qty', i.qty));
          ul.appendChild(li);
        });
        card.appendChild(ul);
      } else card.appendChild(el('p', 'muted small', L.t('No ingredients yet.')));
      var row = el('div', 'btnrow');
      var eb = el('button', 'ghost', L.t('Edit')); eb.type = 'button'; eb.addEventListener('click', function () { openMealEditor(m); });
      var rb = el('button', 'ghost danger', L.t('Remove')); rb.type = 'button';
      rb.addEventListener('click', function () {
        askSure(L.t('Remove this meal?'), '“' + m.name + '”. ' + L.t('This cannot be undone.'), L.t('Yes, remove it'), function () {
          Meals.remove(m.id); renderFood(); toast(L.t('Removed'));
        });
      });
      var ob = el('button', 'ghost', L.t('Open recipe')); ob.type = 'button'; ob.addEventListener('click', function () { openRecipe(m); });
      row.appendChild(ob); row.appendChild(eb); row.appendChild(rb); card.appendChild(row);
      host.appendChild(card);
    });
  }

  // Add or edit one meal, in a sheet over the page.
  function openMealEditor(meal, after, preset) {
    var isNew = !meal;
    var m = JSON.parse(JSON.stringify(meal || Object.assign({ id: 'm-' + now().toString(36) + Math.random().toString(36).slice(2, 6), types: [mealType], name: '', days: [], notes: '', ingredients: [] }, preset || {})));
    m.types = typesOf(m); if (!m.types.length) m.types = [mealType];
    if (!m.ingredients.length) m.ingredients.push({ name: '', qty: '', group: 'Other' });
    var sheet = el('div', 'sheet'), box = el('form', 'sheetbox mealform');
    sheet.setAttribute('role', 'dialog'); sheet.setAttribute('aria-modal', 'true');
    sheet.appendChild(box); document.body.appendChild(sheet);
    function close() { sheet.remove(); document.removeEventListener('keydown', onKey); }
    function onKey(e) { if (e.key === 'Escape') close(); }
    document.addEventListener('keydown', onKey);

    var head = el('div', 'sheethead');
    head.appendChild(el('h2', null, L.t(isNew ? 'New meal' : 'Edit meal')));
    var x = el('button', 'ghost', L.t('Cancel')); x.type = 'button'; x.addEventListener('click', close); head.appendChild(x);
    box.appendChild(head);

    function field(label, input) { var w = el('label', 'field'); w.appendChild(el('span', 'flabel', L.t(label))); w.appendChild(input); box.appendChild(w); return input; }
    var name = el('input'); name.type = 'text'; name.value = m.name; name.required = true; name.maxLength = 80; name.autocomplete = 'off';
    field('Name', name);
    // Which sections it belongs to: one or more. "All 3 meals" ticks breakfast, lunch and dinner.
    box.appendChild(el('span', 'flabel', L.t('Meal')));
    var typeRow = el('div', 'daypick typepick');
    function typeChip(label, fn) { var b = el('button', 'chip', L.t(label)); b.type = 'button'; b.addEventListener('click', fn); typeRow.appendChild(b); return b; }
    var THREE = ['breakfast', 'lunch', 'dinner'];
    function pickedTypes() { return Array.prototype.filter.call(typeRow.querySelectorAll('[data-type]'), function (b) { return b.getAttribute('aria-pressed') === 'true'; }).map(function (b) { return b.dataset.type; }); }
    function syncAll() { var p = pickedTypes(); allBtn.setAttribute('aria-pressed', THREE.every(function (t) { return p.indexOf(t) >= 0; }) ? 'true' : 'false'); }
    MEAL_TYPES.forEach(function (t) {
      var b = typeChip(TYPE_LABEL[t], function () { b.setAttribute('aria-pressed', b.getAttribute('aria-pressed') === 'true' ? 'false' : 'true'); syncAll(); });
      b.dataset.type = t; b.setAttribute('aria-pressed', m.types.indexOf(t) >= 0 ? 'true' : 'false');
    });
    var allBtn = typeChip('All 3 meals', function () {
      var on = allBtn.getAttribute('aria-pressed') !== 'true';
      typeRow.querySelectorAll('[data-type]').forEach(function (b) { if (THREE.indexOf(b.dataset.type) >= 0) b.setAttribute('aria-pressed', on ? 'true' : 'false'); });
      syncAll();
    });
    allBtn.classList.add('allthree'); syncAll();
    box.appendChild(typeRow);

    box.appendChild(el('span', 'flabel', L.t('Days')));
    var dayRow = el('div', 'daypick');
    P.ORDER.forEach(function (d) {
      var b = el('button', 'chip', L.t(LABEL[d])); b.type = 'button';
      b.setAttribute('aria-pressed', m.days.indexOf(d) >= 0 ? 'true' : 'false');
      b.addEventListener('click', function () {
        var on = b.getAttribute('aria-pressed') !== 'true'; b.setAttribute('aria-pressed', on ? 'true' : 'false');
      });
      b.dataset.d = d; dayRow.appendChild(b);
    });
    box.appendChild(dayRow);

    var notes = el('textarea'); notes.rows = 2; notes.value = m.notes || '';
    field('Notes (optional)', notes);
    var stepsBox = el('textarea'); stepsBox.rows = 6; stepsBox.value = (m.steps || []).join('\n');
    field('Steps, one per line (optional)', stepsBox);
    if (m.source) { var sl = el('p', 'muted small', L.t('From') + ': ' + m.source); box.appendChild(sl); }

    box.appendChild(el('span', 'flabel', L.t('Ingredients')));
    var ingBox = el('div', 'ingedit'); box.appendChild(ingBox);
    function ingRow(i) {
      var r = el('div', 'ingrow');
      var n = el('input'); n.type = 'text'; n.placeholder = L.t('Ingredient'); n.value = i.name || ''; n.className = 'iname'; n.autocomplete = 'off';
      var q = el('input'); q.type = 'text'; q.placeholder = L.t('Amount'); q.value = i.qty || ''; q.className = 'iqty'; q.autocomplete = 'off';
      var g = el('select'); g.className = 'igroup'; g.setAttribute('aria-label', L.t('Group'));
      GROUPS.forEach(function (gr) { var o = el('option', null, L.t(gr)); o.value = gr; if (gr === (i.group || 'Other')) o.selected = true; g.appendChild(o); });
      var del = el('button', 'ghost idel', '✕'); del.type = 'button'; del.setAttribute('aria-label', L.t('Remove ingredient'));
      del.addEventListener('click', function () { r.remove(); });
      r.appendChild(n); r.appendChild(q); r.appendChild(g); r.appendChild(del);
      ingBox.appendChild(r); return n;
    }
    m.ingredients.forEach(ingRow);
    var addIng = el('button', 'ghost', L.t('+ Add ingredient')); addIng.type = 'button';
    addIng.addEventListener('click', function () { ingRow({ group: 'Other' }).focus(); });
    box.appendChild(addIng);

    var foot = el('div', 'btnrow');
    var save = el('button', 'nextbtn', L.t('Save meal')); save.type = 'submit';
    foot.appendChild(save); box.appendChild(foot);

    box.addEventListener('submit', function (e) {
      e.preventDefault();
      var nm = name.value.trim();
      if (!nm) { name.focus(); toast(L.t('Give the meal a name.')); return; }
      var types = pickedTypes();
      if (!types.length) { toast(L.t('Pick at least one: breakfast, lunch, dinner, snack or complement.')); return; }
      m.name = nm; m.types = types; m.type = types[0]; m.notes = notes.value.trim();
      m.steps = stepsBox.value.split(/\n+/).map(function (x) { return x.trim(); }).filter(Boolean);
      m.days = Array.prototype.filter.call(dayRow.children, function (b) { return b.getAttribute('aria-pressed') === 'true'; }).map(function (b) { return b.dataset.d; });
      m.ingredients = Array.prototype.map.call(ingBox.children, function (r) {
        return { name: r.querySelector('.iname').value.trim(), qty: r.querySelector('.iqty').value.trim(), group: r.querySelector('.igroup').value };
      }).filter(function (i) { return i.name; });
      Meals.put(m);
      if (types.indexOf(mealType) < 0) { mealType = types[0]; writeJSON('week.mealType', mealType); }
      close(); renderFood(); renderDay(); if (after) after(); toast(L.t('Saved ✓'));
    });
    if (isNew) name.focus();
  }

  /* ---------- draw everything ---------- */
  function renderAll() {
    $('#appname').textContent = Plan.data.name;
    document.title = Plan.data.name;
    buildChips(); renderDay(); renderWeek(); renderShop();
    renderCards('#c-work', Plan.data.tabs.work);
    renderFood();
    // Other food cards from the plan file (recipes, tips). The old breakfast rotation is now the Breakfast section.
    var tips = (Plan.data.tabs.food || []).filter(function (c) { return !Array.isArray(c.items); });
    $('#tipsHead').hidden = !tips.length;
    if (tips.length) renderCards('#c-food', tips); else $('#c-food').innerHTML = '';
    renderCards('#c-menu', Plan.data.tabs.menu);
    if (current === 'settings') renderSettings();
  }

  var wired = false;
  function wireOnce() {
    if (wired) return; wired = true;
    document.querySelectorAll('#layout button').forEach(function (b) {
      b.addEventListener('click', function () { layout = b.dataset.l; writeJSON('week.layout', { l: layout }); applyLayout(); renderDay(true); });
    });
    $('#back').addEventListener('click', function () { setPos(Math.max(0, getPos() - 1)); renderDay(true); });
    $('#resetDay').addEventListener('click', function () { setPos(0); renderDay(true); });
    $('#gearBtn').addEventListener('click', function () { show('settings'); scrollTab(); });
    document.querySelectorAll('#mealSeg button').forEach(function (b) {
      b.addEventListener('click', function () { mealType = b.dataset.m; writeJSON('week.mealType', mealType); renderFood(); });
    });
    $('#addMeal').addEventListener('click', function () { openMealEditor(null); });
    $('#importMeal').addEventListener('click', openImport);
    $('#fabAdd').addEventListener('click', function () { if (current === 'shop') openAddItem(); else openMealEditor(null); });
    $('#pickPlan').addEventListener('click', function () { openPicker(function () { renderAll(); renderSettings(); }); });
    $('#planFile').addEventListener('change', function () { readPicked($('#planFile'), function () { renderAll(); renderSettings(); }); });
    $('#downloadPlan').addEventListener('click', function () {
      var blob = new Blob([JSON.stringify(Plan.raw, null, 2)], { type: 'application/json' });
      var a = el('a'); a.href = URL.createObjectURL(blob); a.download = 'my-week-plan.json';
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function () { URL.revokeObjectURL(a.href); }, 5000);
    });
    $('#syncNow').addEventListener('click', function () {
      Sync.run().then(function (changed) { if (changed) renderAll(); toast(Sync.failed ? L.t('Not synced yet') : L.t('Synced')); });
    });
    $('#signOut').addEventListener('click', function () { Auth.signOut(); });
    document.addEventListener('visibilitychange', function () {
      if (DEMO) return;
      if (document.visibilityState === 'hidden') { if (Sync.dirty) Sync.run(); }
      else Sync.run().then(function (changed) { if (changed) renderAll(); });
    });
    window.addEventListener('online', function () { Sync.run(); });
    window.addEventListener('offline', showSync);
  }

  function openApp() {
    if (!Plan.data && !Plan.load()) return screenNeedPlan();
    $('#gate').hidden = true; $('#main').hidden = false; $('#tabsnav').hidden = false; $('#gearBtn').hidden = false;
    $('#sub').textContent = L.t('Tap through your day, one step at a time.');
    sel = Plan.data.openOn === 'today' ? todayPos : 0;
    buildTabs(); wireOnce(); applyLayout(); renderAll(); showSync();
    // Demo on your computer only: #food, #week... opens that tab; #food-edit opens the first meal in the editor.
    if (DEMO && location.hash) {
      var h = location.hash.slice(1).split('-');
      if (TABS.some(function (t) { return t[0] === h[0]; })) show(h[0]);
      if (h[1] === 'edit') setTimeout(function () { var m = Meals.list(mealType)[0]; openMealEditor(m || null); }, 300);
      if (h[1] === 'recipe') setTimeout(function () { var m = mealsFor('monday', 'dinner')[0]; if (m) openRecipe(m);
        if (h[2] === 'ticks') document.querySelectorAll('.cooksteps input').forEach(function (c, i) { if (i < 2) c.click(); });
      }, 300);
      if (h[1] === 'new' && h[0] !== 'shop') setTimeout(function () { $('#fabAdd').click(); }, 300);
      if (h[0] === 'shop' && h[1] === 'empty') setTimeout(emptyList, 300);
      if (h[0] === 'more') setTimeout(openMore, 300);
      if (h[0] === 'shop' && h[1] === 'item') setTimeout(function () { $('#fabAdd').click(); }, 300);
      if (h[0] === 'shop' && h[1] === 'new') setTimeout(function () { newListFlow(); setTimeout(function () { var g = document.querySelector('.sheetbox .nextbtn'); if (g) g.click(); }, 100); }, 300);
      if (h[0] === 'shop' && (h[1] === 'list' || h[1] === 'sort')) setTimeout(function () {
        var l = { id: 'demo', name: 'Groceries', status: 'active', days: P.ORDER.slice(), created: now(), items: buildItems(P.ORDER) };
        var sn = storeNames(); l.items.forEach(function (it, i) { if (i % 3) it.store = sn[i % sn.length] || ''; });
        l.items[2].aisle = '7'; l.items[2].price = '145'; l.items[4].aisle = '3'; openItems['demo|' + l.items[5].key] = 1;
        if (h[2] === 'search') itemQuery = 'ga';
        l.items.push({ key: 'one filling', name: 'ONE Filling of Choice, below (beef, chicken or vegetable)', group: 'Meat', qty: '', meals: [], store: '', state: '' });
        l.items.push({ key: 'chicken thigh', name: 'Chicken thighs (skinless boneless)', group: 'Meat', qty: '500 g', meals: [{ name: 'Quesadilla', qty: '500 g', times: 1 }], store: '', state: '' });
        l.items[0].state = 'found'; openListId = 'demo'; Progress.d.lists = { demo: l };
        if (h[1] === 'sort') sortStore = storeNames()[0] || '';
        renderShop();
        if (h[2] === 'close') { $('#shop .slhead').click(); }
        if (h[2] === 'finish') { var fb = Array.prototype.filter.call(document.querySelectorAll('#shop .nextbtn'), function (b) { return /Finish/.test(b.textContent); })[0]; if (fb) fb.click(); }
        if (h[2] === 'ask') { $('#shop .slhead').click(); setTimeout(function () { var d = document.querySelector('#shop .ghost.danger'); if (d) d.click(); }, 50); }
        if (h[2] === 'done') { l.status = 'done'; shopView = 'done'; openListId = '-'; renderShop(); }
      }, 300);
      if (h[1] === 'import') setTimeout(openImport, 300);
      if (h[1] === 'assign') setTimeout(function () { openAssign('monday', 'dinner'); }, 300);
    }
  }

  /* ---------- start ---------- */
  function start() {
    if ('serviceWorker' in navigator && !DEMO && (location.protocol === 'https:' || IS_LOCAL)) {
      navigator.serviceWorker.register('sw.js').catch(function () {});
    }
    if (DEMO) {
      // Demo on your computer: uses a plan picked on this device, or demo-plan.js next to the app (never uploaded).
      if (!Meals.d) {
        var ms = document.createElement('script'); ms.src = 'demo-meals.js';
        ms.onload = function () { if (window.DEMO_MEALS && !Meals.d) { Meals.d = toMap(window.DEMO_MEALS.meals); if (Plan.data) renderFood(); } };
        document.body.appendChild(ms);
      }
      if (Plan.load()) return openApp();
      var sc = document.createElement('script'); sc.src = 'demo-plan.js';
      sc.onload = function () { if (window.DEMO_PLAN) { Plan.raw = window.DEMO_PLAN; Plan.load(); } openApp(); };
      sc.onerror = function () { openApp(); };
      document.body.appendChild(sc);
      return;
    }
    if (!CFG.CLIENT_ID) return screenNeedsSetup();
    Auth.handleRedirect().then(function () {
      var t = Auth.tokens;
      if (!t || !t.oid) return screenSignIn();
      return ownerCode(t.oid).then(function (code) {
        if (!CFG.OWNER_HASH) return screenOwner(code);
        if (code !== CFG.OWNER_HASH) { Auth.tokens = null; removeKey('week.plan'); return screenBlocked(code); }
        // Open right away from the copy on this phone, then check OneDrive.
        if (Plan.load()) openApp();
        return Sync.run().then(function (changed) {
          // Sign-in ran out (or the app asks for a new permission): sign in again once.
          if (Sync.needLogin) return screenSignIn(L.t('Please sign in again. The app now also asks to save your meals next to your plan file.'));
          if (!Plan.data) {
            if (!Auth.tokens) return screenSignIn();
            return screenNeedPlan(Sync.failed ? L.t('Could not reach OneDrive. If you already loaded a plan, check your internet and reopen the app.') : '');
          }
          if ($('#main').hidden) openApp(); else if (changed) renderAll();
        });
      });
    }).catch(function (e) {
      if (e && e.needLogin) return screenSignIn(L.t('Your sign-in expired. Tap below to sign in again.'));
      screenSignIn(e && e.message);
    });
  }
  start();
})();
