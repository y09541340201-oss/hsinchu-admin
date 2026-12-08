/* store.js — 資料層
   有雲端資料庫時（登入後）資料跨裝置共用；沒有時自動退回本機瀏覽器儲存。 */
(function (global) {
  'use strict';

  var LS = { teams: 'hsi.teams.v1', records: 'hsi.records.v1', config: 'hsi.config.v1' };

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
    mode: 'local',          // 'cloud' | 'local'
    ready: false,
    readOnly: false,
    loadingTimedOut: false,
    teams: [],
    records: [],
    config: null,
    userName: '',
    db: null,
    uid: null
  };

  var listeners = [];
  function emit() { for (var i = 0; i < listeners.length; i++) { try { listeners[i](state); } catch (e) { console.error(e); } } }
  function on(fn) { listeners.push(fn); return function () { listeners = listeners.filter(function (f) { return f !== fn; }); }; }

  function uid() {
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  }

  /* ---------------- 本機儲存 ---------------- */
  function lsGet(key, fallback) {
    try {
      var raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch (e) { return fallback; }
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

  /* ---------------- 雲端（db capability） ---------------- */
  function withTimeout(promise, ms) {
    return new Promise(function (resolve) {
      var done = false;
      var t = setTimeout(function () { if (!done) { done = true; resolve(null); } }, ms);
      Promise.resolve(promise).then(function (v) {
        if (!done) { done = true; clearTimeout(t); resolve(v); }
      }, function () { if (!done) { done = true; clearTimeout(t); resolve(null); } });
    });
  }

  function subscribeCloud(db) {
    var firstSeen = { teams: false, records: false, config: false };
    var timer = setTimeout(function () {
      if (!firstSeen.teams || !firstSeen.records) { state.loadingTimedOut = true; emit(); }
    }, 10000);

    function clearTimer() {
      if (firstSeen.teams && firstSeen.records && firstSeen.config) {
        clearTimeout(timer);
        if (state.loadingTimedOut) { state.loadingTimedOut = false; emit(); }
      }
    }

    db.collection('teams').onSnapshot(function (snap) {
      var out = [];
      for (var i = 0; i < snap.docs.length; i++) {
        var o = Object.assign({}, snap.docs[i].data());
        o.id = snap.docs[i].id;
        out.push(o);
      }
      state.teams = out;
      sortAll();
      if (!snap.metadata.fromCache) { firstSeen.teams = true; clearTimer(); }
      state.ready = true;
      emit();
    }, function (err) {
      console.warn('teams listener ended', err && err.code);
      clearTimeout(timer);
      state.loadingTimedOut = false;
      emit();
    });

    db.collection('records').onSnapshot(function (snap) {
      var out = [];
      for (var i = 0; i < snap.docs.length; i++) {
        var o = Object.assign({}, snap.docs[i].data());
        o.id = snap.docs[i].id;
        out.push(o);
      }
      state.records = out;
      sortAll();
      if (!snap.metadata.fromCache) { firstSeen.records = true; clearTimer(); }
      emit();
    }, function (err) { console.warn('records listener ended', err && err.code); });

    db.doc('config/org').onSnapshot(function (snap) {
      state.config = Object.assign({}, DEFAULT_CONFIG, snap.exists ? snap.data() : {});
      if (!snap.metadata.fromCache) { firstSeen.config = true; clearTimer(); }
      emit();
    }, function (err) { console.warn('config listener ended', err && err.code); });
  }

  /* ---------------- 啟動 ---------------- */
  var readyPromise = (function boot() {
    loadLocal();                       // 先用本機資料把畫面撐起來
    return withTimeout(global.claude && global.claude.use ? global.claude.use('db') : null, 12000)
      .then(function (db) {
        if (!db) { state.mode = 'local'; state.ready = true; emit(); return state; }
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
          subscribeCloud(db);
          emit();
          return state;
        });
      })
      .catch(function (e) {
        console.warn('store boot fallback', e);
        state.mode = 'local'; state.ready = true; emit();
        return state;
      });
  })();

  /* ---------------- 寫入 ---------------- */
  function nowIso() { return new Date().toISOString(); }

  function cleanse(obj) {
    var out = {};
    Object.keys(obj || {}).forEach(function (k) {
      if (k === 'id') return;
      var v = obj[k];
      if (v === undefined) return;
      out[k] = v;
    });
    return out;
  }

  function writeDoc(path, body) {
    if (state.mode === 'cloud' && state.db) {
      return state.db.doc(path).set(body).catch(function (err) {
        if (err && (err.code === 'invalid_argument' || err.code === 'not_granted')) state.readOnly = true;
        emit();
        throw err;
      });
    }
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
    if (state.mode === 'cloud') return writeDoc('teams/' + t.id, cleanse(t)).then(function () { return t; });
    lsSet(LS.teams, state.teams);
    return Promise.resolve(t);
  }

  function removeTeam(id) {
    state.teams = state.teams.filter(function (t) { return t.id !== id; });
    emit();
    if (state.mode === 'cloud' && state.db) return state.db.doc('teams/' + id).delete().catch(function (e) { console.warn(e); });
    lsSet(LS.teams, state.teams);
    return Promise.resolve();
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
    if (state.mode === 'cloud') return writeDoc('records/' + r.id, cleanse(r)).then(function () { return r; });
    lsSet(LS.records, state.records);
    return Promise.resolve(r);
  }

  function removeRecord(id) {
    state.records = state.records.filter(function (r) { return r.id !== id; });
    emit();
    if (state.mode === 'cloud' && state.db) return state.db.doc('records/' + id).delete().catch(function (e) { console.warn(e); });
    lsSet(LS.records, state.records);
    return Promise.resolve();
  }

  function saveConfig(cfg) {
    state.config = Object.assign({}, DEFAULT_CONFIG, state.config || {}, cfg || {});
    emit();
    if (state.mode === 'cloud') return writeDoc('config/org', cleanse(state.config));
    lsSet(LS.config, state.config);
    return Promise.resolve();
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
    var teams = data.teams || [], records = data.records || [];
    var tasks = [];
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
    return Promise.all(tasks).then(function () {
      return { teams: teams.length, records: records.length };
    });
  }

  global.Store = {
    state: state,
    ready: readyPromise,
    on: on,
    uid: uid,
    defaults: DEFAULT_CONFIG,
    saveTeam: saveTeam,
    removeTeam: removeTeam,
    saveRecord: saveRecord,
    removeRecord: removeRecord,
    saveConfig: saveConfig,
    exportJson: exportJson,
    importJson: importJson
  };
})(window);
