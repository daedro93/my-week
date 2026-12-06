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
  // Read your files (to open the plan file you pick, wherever it is) and write only to the
  // app's own folder (Apps > My Week, for progress). It never changes or deletes your files.
  var SCOPES = 'openid profile offline_access Files.Read Files.ReadWrite.AppFolder';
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
    canRead: function () { return /(^|[\s/])Files\.Read(\s|$)/i.test((this.tokens || {}).scope || ''); },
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
        Progress.d.src = { id: item.id, name: item.name, where: drivePath(item), updated: now() };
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

  /* ---------- progress + sync ---------- */
  // pos: your place in each day, by date. shop: shopping checks. Each entry carries "updated" so
  // the newest wins when two devices meet.
  function blank() { return { pos: {}, shop: {}, src: null }; }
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
        list.appendChild(el('p', 'warnline', L.t('To browse your OneDrive, sign in again and allow the app to read your files. It only reads; it never changes them.')));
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
  function buildTabs() {
    var tabsEl = $('#tabs'); tabsEl.innerHTML = '';
    TABS.forEach(function (t) {
      var b = el('button', 'tab', L.t(t[1])); b.type = 'button'; b.setAttribute('role', 'tab'); b.dataset.v = t[0];
      b.setAttribute('aria-selected', t[0] === current ? 'true' : 'false');
      b.addEventListener('click', function () { show(t[0]); });
      tabsEl.appendChild(b);
    });
  }
  function show(v) {
    current = v;
    document.querySelectorAll('.view').forEach(function (s) { s.classList.toggle('on', s.id === 'v-' + v); });
    document.querySelectorAll('.tab').forEach(function (b) { b.setAttribute('aria-selected', b.dataset.v === v ? 'true' : 'false'); });
    if (v === 'settings') renderSettings();
    window.scrollTo(0, 0);
    scrollTab();
  }
  // Keep the chosen tab visible in the tab row (it scrolls sideways on phones).
  function scrollTab() {
    var b = document.querySelector('.tab[aria-selected="true"]');
    if (b) try { b.scrollIntoView({ inline: 'nearest', block: 'nearest' }); } catch (e) {}
  }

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
        c.appendChild(el('div', 'big', L.pick(it.text, it.es)));
        var btn = el('button', 'nextbtn', L.t(i === total - 1 ? 'Finish the day' : 'Done, next step')); btn.type = 'button';
        btn.addEventListener('click', function () { setPos(i + 1); renderDay(true); });
        c.appendChild(btn); li.appendChild(c); curEl = c;
      } else {
        var m = el('div', 'mini'); m.tabIndex = 0; m.setAttribute('role', 'button');
        m.appendChild(el('span', 't', L.time(it.time)));
        m.appendChild(el('span', 'x', L.pick(it.text, it.es)));
        var go = function () { setPos(i); renderDay(true); };
        m.addEventListener('click', go);
        m.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); go(); } });
        li.appendChild(m);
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

  /* ---------- Shopping ---------- */
  function renderShop() {
    var s = Plan.data.shopping || {};
    $('#shopIntro').textContent = s.intro ? pk(s, 'intro') : '';
    var host = $('#shop'); host.innerHTML = '';
    (s.stores || []).forEach(function (st, si) {
      var card = el('div', 'card store');
      var h = el('h2'); h.appendChild(el('span', null, pk(st, 'store'))); h.appendChild(el('span', 'ord', pk(st, 'note'))); card.appendChild(h);
      var lastGroup = '';
      (st.items || []).forEach(function (it, ii) {
        if (it.group && it.group !== lastGroup) { card.appendChild(el('div', 'sub', pk(it, 'group'))); lastGroup = it.group; }
        var id = 's' + si + '-' + ii, on = !!(Progress.d.shop[id] && Progress.d.shop[id].on);
        var r = el('div', 'it2' + (on ? ' done' : ''));
        var cb = el('input'); cb.type = 'checkbox'; cb.id = 'sh-' + id; cb.checked = on;
        var lb = el('label', null, pk(it, 'item')); lb.setAttribute('for', 'sh-' + id);
        r.appendChild(cb); r.appendChild(lb); card.appendChild(r);
        cb.addEventListener('change', function () { Progress.d.shop[id] = { on: cb.checked ? 1 : 0, updated: now() }; Progress.save(); renderShop(); });
      });
      host.appendChild(card);
    });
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

  /* ---------- draw everything ---------- */
  function renderAll() {
    $('#appname').textContent = Plan.data.name;
    document.title = Plan.data.name;
    buildChips(); renderDay(); renderWeek(); renderShop();
    renderCards('#c-work', Plan.data.tabs.work);
    renderCards('#c-food', Plan.data.tabs.food);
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
    $('#resetShop').addEventListener('click', function () {
      Object.keys(Progress.d.shop).forEach(function (k) { Progress.d.shop[k] = { on: 0, updated: now() }; });
      Progress.save(); renderShop();
    });
    $('#gearBtn').addEventListener('click', function () { show('settings'); scrollTab(); });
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
  }

  /* ---------- start ---------- */
  function start() {
    if ('serviceWorker' in navigator && !DEMO && (location.protocol === 'https:' || IS_LOCAL)) {
      navigator.serviceWorker.register('sw.js').catch(function () {});
    }
    if (DEMO) {
      // Demo on your computer: uses a plan picked on this device, or demo-plan.js next to the app (never uploaded).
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
          if (Sync.needLogin) return screenSignIn(L.t('Please sign in again. The app now also asks to read the plan file you pick.'));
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
