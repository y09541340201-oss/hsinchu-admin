/* store.js — 資料層
   依序嘗試三種儲存方式：
   1. cloud    在 Claude 裡開啟時使用本頁的雲端資料庫
   2. firebase 在 GitHub Pages 等一般網站開啟、且 firebase-config.js 已填好時使用 Firestore（需 Google 登入）
   3. local    以上都沒有時，退回這台裝置的瀏覽器儲存 */
(function (global) {
  'use strict';

  var LS = { teams: 'hsi.teams.v1', records: 'hsi.records.v1', config: 'hsi.config.v1' };
  var FS = { teams: 'adminTeams', records: 'adminRecords', config: 'adminConfig' };

  var DEFAULT_CONFIG = {
    orgName: '新竹社會創新基地',
    orgOwner: '',
    orgRep: '',
    orgId: '',
    orgAddr: '',
    orgTel: '',
    contractTerms: ''
  };

  var state = {
    mode: 'local',          // 'cloud' | 'firebase' | 'local'
    ready: false,
    readOnly: false,
    loadingTimedOut: false,
    teams: [],
    records: [],
    config: null,
    userName: '',
    uid: null,
    db: null,               // Claude 雲端資料庫
    fs: null,               // Firestore
    auth: null,
    authKnown: false,       // Firebase 是否已回報登入狀態
    authUser: null,         // { name, email, uid }
    authError: ''
  };

  var listeners = [];
  function emit() { for (var i = 0; i < listeners.length; i++) { try { listeners[i](state); } catch (e) { console.error(e); } } }
  function on(fn) { listeners.push(fn); return function () { listeners = listeners.filter(function (f) { return f !== fn; }); }; }

  function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }
  function nowIso() { return new Date().toISOString(); }

  /* ---------------- 本機儲存 ---------------- */
  function lsGet(key, fallback) {
    try { var raw = localStorage.getItem(key); return raw ? JSON.parse(raw) : fallback; }
    catch (e) { return fallback; }
  }
  function lsSet(key, val) {
    try { localStorage.setItem(key, JSON.stringify(val)); return true; } catch (e) { return false; }
  }
  function loadLocal() {
    state.teams = lsGet(LS.teams, []) || [];
    state.records = lsGet(LS.records, []) || [];
    state.config = Object.assign({}, DEFAULT_CONFIG, lsGet(LS.config, {}) || {});
    sortAll();
  }
  function sortAll() {
    state.teams.sort(function (a, b) { return String(b.updatedAt || '').localeCompare(String(a.updatedAt || '')); });
    state.records.sort(function (a, b) { return String(b.createdAt || '').localeCompare(String(a.createdAt || '')); });
  }

  function cleanse(obj) {
    var out = {};
    Object.keys(obj || {}).forEach(function (k) {
      if (k === 'id') return;
      if (obj[k] === undefined) return;
      out[k] = obj[k];
    });
    return out;
  }

  function withTimeout(promise, ms) {
    return new Promise(function (resolve) {
      var done = false;
      var t = setTimeout(function () { if (!done) { done = true; resolve(null); } }, ms);
      Promise.resolve(promise).then(
        function (v) { if (!done) { done = true; clearTimeout(t); resolve(v); } },
        function () { if (!done) { done = true; clearTimeout(t); resolve(null); } });
    });
  }

  function snapToList(snap) {
    var out = [];
    snap.docs.forEach(function (doc) {
      var o = Object.assign({}, doc.data());
      o.id = doc.id;
      out.push(o);
    });
    return out;
  }

  /* ---------------- Claude 雲端資料庫 ---------------- */
  function subscribeClaudeDb(db) {
    var seen = { teams: false, records: false, config: false };
    var timer = setTimeout(function () {
      if (!seen.teams || !seen.records) { state.loadingTimedOut = true; emit(); }
    }, 10000);
    function settle() {
      if (seen.teams && seen.records && seen.config) {
        clearTimeout(timer);
        if (state.loadingTimedOut) { state.loadingTimedOut = false; emit(); }
      }
    }
    db.collection('teams').onSnapshot(function (snap) {
      state.teams = snapToList(snap); sortAll();
      if (!snap.metadata.fromCache) { seen.teams = true; settle(); }
      state.ready = true; emit();
    }, function (e) { console.warn('teams listener ended', e && e.code); clearTimeout(timer); state.loadingTimedOut = false; emit(); });

    db.collection('records').onSnapshot(function (snap) {
      state.records = snapToList(snap); sortAll();
      if (!snap.metadata.fromCache) { seen.records = true; settle(); }
      emit();
    }, function (e) { console.warn('records listener ended', e && e.code); });

    db.doc('config/org').onSnapshot(function (snap) {
      state.config = Object.assign({}, DEFAULT_CONFIG, snap.exists ? snap.data() : {});
      if (!snap.metadata.fromCache) { seen.config = true; settle(); }
      emit();
    }, function (e) { console.warn('config listener ended', e && e.code); });
  }

  /* ---------------- Firebase / Firestore ---------------- */
  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = src; s.async = false;
      s.onload = function () { resolve(); };
      s.onerror = function () { reject(new Error('載入失敗：' + src)); };
      document.head.appendChild(s);
    });
  }

  function firebaseConfigured() {
    var c = global.FIREBASE_CONFIG;
    return !!(c && c.apiKey && c.projectId && c.appId);
  }

  function initFirebase() {
    var ver = global.FIREBASE_SDK_VERSION || '10.14.1';
    var base = global.FIREBASE_SDK_BASE || ('https://www.gstatic.com/firebasejs/' + ver + '/');
    return loadScript(base + 'firebase-app-compat.js')
      .then(function () {
        return Promise.all([
          loadScript(base + 'firebase-auth-compat.js'),
          loadScript(base + 'firebase-firestore-compat.js')
        ]);
      })
      .then(function () {
        var firebase = global.firebase;
        if (!firebase) throw new Error('Firebase SDK 未載入');
        if (!firebase.apps.length) firebase.initializeApp(global.FIREBASE_CONFIG);
        state.auth = firebase.auth();
        state.fs = firebase.firestore();
        state.mode = 'firebase';
        state.teams = []; state.records = [];
        state.config = Object.assign({}, DEFAULT_CONFIG);
        emit();
        state.auth.onAuthStateChanged(function (user) {
          state.authKnown = true;
          if (user) {
            state.authUser = { name: user.displayName || user.email, email: user.email, uid: user.uid };
            state.userName = user.displayName || user.email || '';
            state.uid = user.uid;
            state.authError = '';
            subscribeFirestore();
          } else {
            state.authUser = null; state.userName = ''; state.uid = null;
            state.teams = []; state.records = [];
            state.config = Object.assign({}, DEFAULT_CONFIG);
          }
          state.ready = true;
          emit();
        });
      })
      .catch(function (err) {
        console.warn('Firebase 初始化失敗，改用本機儲存', err);
        state.mode = 'local';
        state.authKnown = true;
        loadLocal();
        state.ready = true;
        emit();
      });
  }

  var fsSubscribed = false;
  function subscribeFirestore() {
    if (fsSubscribed) return;
    fsSubscribed = true;
    var fs = state.fs;
    function onErr(where) {
      return function (err) {
        console.warn('firestore ' + where, err && err.code);
        if (err && err.code === 'permission-denied') {
          state.authError = '這個帳號還沒有被加入權限清單，請在 Firestore 規則的 allowedEmails 加入後再試。';
        } else {
          state.authError = '讀取雲端資料時發生問題：' + ((err && err.code) || '未知錯誤');
        }
        emit();
      };
    }
    fs.collection(FS.teams).onSnapshot(function (snap) {
      state.teams = snapToList(snap); sortAll(); state.authError = ''; emit();
    }, onErr('teams'));
    fs.collection(FS.records).onSnapshot(function (snap) {
      state.records = snapToList(snap); sortAll(); emit();
    }, onErr('records'));
    fs.collection(FS.config).doc('org').onSnapshot(function (snap) {
      state.config = Object.assign({}, DEFAULT_CONFIG, snap.exists ? snap.data() : {});
      emit();
    }, onErr('config'));
  }

  function signIn() {
    if (!state.auth) return Promise.reject(new Error('尚未啟用雲端登入'));
    var provider = new global.firebase.auth.GoogleAuthProvider();
    provider.setCustomParameters({ prompt: 'select_account' });
    return state.auth.signInWithPopup(provider).catch(function (err) {
      var code = err && err.code;
      if (code === 'auth/popup-blocked' || code === 'auth/operation-not-supported-in-this-environment' ||
          code === 'auth/cancelled-popup-request') {
        return state.auth.signInWithRedirect(provider);
      }
      if (code === 'auth/unauthorized-domain') {
        state.authError = '這個網域還沒加入 Firebase 的授權網域清單（Authentication > Settings > Authorized domains）。';
        emit();
      }
      throw err;
    });
  }

  function signOut() {
    if (!state.auth) return Promise.resolve();
    return state.auth.signOut();
  }

  /* ---------------- 啟動 ---------------- */
  var readyPromise = (function boot() {
    loadLocal();
    var claudeDb = (global.claude && global.claude.use) ? global.claude.use('db') : null;
    return withTimeout(claudeDb, claudeDb ? 12000 : 1)
      .then(function (db) {
        if (db) {
          state.db = db;
          state.mode = 'cloud';
          return withTimeout(global.claude.use('user'), 6000).then(function (user) {
            var tasks = [];
            if (user) {
              if (user.id) tasks.push(withTimeout(user.id(), 4000).then(function (v) { state.uid = v; }));
              if (user.name) tasks.push(withTimeout(user.name(), 4000).then(function (v) { state.userName = v || ''; }));
              if (user.can) tasks.push(withTimeout(user.can('data.write'), 4000).then(function (v) {
                if (v === false) state.readOnly = true;
              }));
            }
            return Promise.all(tasks).catch(function () {});
          }).then(function () {
            state.config = Object.assign({}, DEFAULT_CONFIG, state.config || {});
            subscribeClaudeDb(db);
            emit();
            return state;
          });
        }
        if (firebaseConfigured()) return initFirebase().then(function () { return state; });
        state.mode = 'local';
        state.authKnown = true;
        state.ready = true;
        emit();
        return state;
      })
      .catch(function (e) {
        console.warn('store boot fallback', e);
        state.mode = 'local'; state.authKnown = true; state.ready = true; emit();
        return state;
      });
  })();

  /* ---------------- 寫入 ---------------- */
  function persist(kind, id, body, remove) {
    if (state.mode === 'cloud' && state.db) {
      var path = (kind === 'config' ? 'config/org' : kind + '/' + id);
      var ref = state.db.doc(path);
      return (remove ? ref.delete() : ref.set(body)).catch(function (err) {
        if (err && (err.code === 'invalid_argument' || err.code === 'not_granted')) { state.readOnly = true; emit(); }
        throw err;
      });
    }
    if (state.mode === 'firebase' && state.fs) {
      var col = kind === 'teams' ? FS.teams : kind === 'records' ? FS.records : FS.config;
      var fref = state.fs.collection(col).doc(kind === 'config' ? 'org' : id);
      return (remove ? fref.delete() : fref.set(body)).catch(function (err) {
        if (err && err.code === 'permission-denied') {
          state.authError = '這個帳號沒有寫入權限，請確認 Firestore 規則的 allowedEmails。';
          emit();
        }
        throw err;
      });
    }
    if (kind === 'teams') lsSet(LS.teams, state.teams);
    else if (kind === 'records') lsSet(LS.records, state.records);
    else lsSet(LS.config, state.config);
    return Promise.resolve();
  }

  function saveTeam(team) {
    var t = Object.assign({}, team);
    if (!t.id) t.id = uid();
    t.updatedAt = nowIso();
    if (!t.createdAt) t.createdAt = t.updatedAt;
    var idx = -1;
    for (var i = 0; i < state.teams.length; i++) if (state.teams[i].id === t.id) idx = i;
    if (idx >= 0) state.teams[idx] = t; else state.teams.unshift(t);
    sortAll(); emit();
    return persist('teams', t.id, cleanse(t)).then(function () { return t; });
  }

  function removeTeam(id) {
    state.teams = state.teams.filter(function (t) { return t.id !== id; });
    emit();
    return persist('teams', id, null, true).catch(function (e) { console.warn(e); });
  }

  function saveRecord(rec) {
    var r = Object.assign({}, rec);
    if (!r.id) r.id = uid();
    r.updatedAt = nowIso();
    if (!r.createdAt) r.createdAt = r.updatedAt;
    if (!r.author && state.userName) r.author = state.userName;
    var idx = -1;
    for (var i = 0; i < state.records.length; i++) if (state.records[i].id === r.id) idx = i;
    if (idx >= 0) state.records[idx] = r; else state.records.unshift(r);
    sortAll(); emit();
    return persist('records', r.id, cleanse(r)).then(function () { return r; });
  }

  function removeRecord(id) {
    state.records = state.records.filter(function (r) { return r.id !== id; });
    emit();
    return persist('records', id, null, true).catch(function (e) { console.warn(e); });
  }

  function saveConfig(cfg) {
    state.config = Object.assign({}, DEFAULT_CONFIG, state.config || {}, cfg || {});
    emit();
    return persist('config', 'org', cleanse(state.config));
  }

  /* ---------------- 備份 ---------------- */
  function exportJson() {
    return JSON.stringify({
      app: 'hsinchu-admin-document-system',
      version: 1,
      exportedAt: nowIso(),
      config: state.config,
      teams: state.teams,
      records: state.records
    }, null, 2);
  }

  function importJson(text, mergeMode) {
    var data;
    try { data = JSON.parse(text); } catch (e) { return Promise.reject(new Error('檔案不是有效的 JSON')); }
    if (!data || (!data.teams && !data.records)) return Promise.reject(new Error('檔案內沒有可匯入的資料'));
    var teams = data.teams || [], records = data.records || [], tasks = [];
    if (mergeMode === 'replace') {
      state.teams.slice().forEach(function (t) {
        if (!teams.some(function (x) { return x.id === t.id; })) tasks.push(removeTeam(t.id));
      });
      state.records.slice().forEach(function (r) {
        if (!records.some(function (x) { return x.id === r.id; })) tasks.push(removeRecord(r.id));
      });
    }
    teams.forEach(function (t) { tasks.push(saveTeam(t)); });
    records.forEach(function (r) { tasks.push(saveRecord(r)); });
    if (data.config) tasks.push(saveConfig(data.config));
    return Promise.all(tasks).then(function () { return { teams: teams.length, records: records.length }; });
  }

  global.Store = {
    state: state,
    ready: readyPromise,
    on: on,
    uid: uid,
    defaults: DEFAULT_CONFIG,
    firebaseConfigured: firebaseConfigured,
    signIn: signIn,
    signOut: signOut,
    saveTeam: saveTeam,
    removeTeam: removeTeam,
    saveRecord: saveRecord,
    removeRecord: removeRecord,
    saveConfig: saveConfig,
    exportJson: exportJson,
    importJson: importJson
  };
})(window);
