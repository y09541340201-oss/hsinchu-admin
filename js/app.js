/* app.js — 介面、路由與 Word 匯出 */
(function (global) {
  'use strict';

  var U = global.DocTemplates.util;
  var T = global.DocTemplates;
  var APP_VERSION = 'v0.2.0';

  /* ---------------- 小工具 ---------------- */
  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  function nl2br(s) { return esc(s).replace(/\n/g, '<br>'); }
  function $(sel, root) { return (root || document).querySelector(sel); }
  function $$(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }

  var toastTimer = null;
  function toast(msg) {
    var old = $('.toast');
    if (old) old.remove();
    var n = document.createElement('div');
    n.className = 'toast';
    n.textContent = msg;
    document.body.appendChild(n);
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { if (n.parentNode) n.remove(); }, 3200);
  }

  function daysUntil(iso) {
    if (!iso) return null;
    var d = new Date(iso + 'T00:00:00');
    if (isNaN(d)) return null;
    var now = new Date();
    now.setHours(0, 0, 0, 0);
    return Math.round((d - now) / 86400000);
  }

  /* ---------------- 下載 ---------------- */
  function saveFile(filename, blob) {
    var cap = global.claude && global.claude.use ? global.claude.use('downloads') : null;
    if (!cap) { legacySave(filename, blob); return; }
    Promise.resolve(cap).then(function (dl) {
      if (!dl) { legacySave(filename, blob); return; }
      dl.save({ filename: filename, data: blob }).then(function () {
        toast('已下載：' + filename);
      }, function (err) {
        var code = err && err.code;
        if (code === 'declined') return;
        if (code === 'rate_limited') { toast('下載太頻繁，請稍候再試'); return; }
        toast('下載未成功（' + (code || '未知原因') + '），請改在瀏覽器開啟本頁再下載');
      });
    }, function () { legacySave(filename, blob); });
  }

  function legacySave(filename, blob) {
    try {
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url; a.download = filename;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
      toast('已下載：' + filename);
    } catch (e) {
      toast('此環境無法下載檔案，請在瀏覽器中開啟本頁');
    }
  }

  /* ---------------- 欄位渲染（團隊與文件共用） ---------------- */
  function fieldHtml(f, value) {
    var id = 'f_' + f.k;
    var wide = f.span || f.type === 'textarea' || f.type === 'checks' ? ' wide' : '';
    var h = '<label class="f' + wide + '" for="' + id + '">' + esc(f.label) + (f.required ? ' <span style="color:var(--danger)">*</span>' : '');
    if (f.type === 'textarea') {
      h += '<textarea id="' + id + '" data-k="' + esc(f.k) + '" rows="' + (f.rows || 4) + '" placeholder="' +
        esc(f.placeholder || '') + '">' + esc(value || '') + '</textarea>';
    } else if (f.type === 'select') {
      h += '<select id="' + id + '" data-k="' + esc(f.k) + '"><option value=""></option>';
      (f.options || []).forEach(function (o) {
        h += '<option value="' + esc(o) + '"' + (String(value || '') === o ? ' selected' : '') + '>' + esc(o) + '</option>';
      });
      h += '</select>';
    } else if (f.type === 'checks') {
      var sel = Array.isArray(value) ? value : [];
      h += '<div class="checks">';
      (f.options || []).forEach(function (o, i) {
        h += '<label><input type="checkbox" data-k="' + esc(f.k) + '" data-opt="' + esc(o) + '"' +
          (sel.indexOf(o) >= 0 ? ' checked' : '') + '> <span>' + esc(o) + '</span></label>';
      });
      h += '</div>';
    } else {
      var type = f.type === 'date' ? 'date' : (f.type === 'number' ? 'number' : 'text');
      h += '<input id="' + id + '" type="' + type + '" data-k="' + esc(f.k) + '" value="' + esc(value == null ? '' : value) +
        '" placeholder="' + esc(f.placeholder || '') + '"' + (f.type === 'number' ? ' min="0" step="1"' : '') + '>';
    }
    if (f.note) h += '<span class="f-note">' + esc(f.note) + '</span>';
    return h + '</label>';
  }

  function bindFields(root, data, onChange) {
    root.addEventListener('input', handler);
    root.addEventListener('change', handler);
    function handler(ev) {
      var t = ev.target;
      var k = t.getAttribute && t.getAttribute('data-k');
      if (!k) return;
      if (t.type === 'checkbox') {
        var opt = t.getAttribute('data-opt');
        var arr = Array.isArray(data[k]) ? data[k].slice() : [];
        if (t.checked) { if (arr.indexOf(opt) < 0) arr.push(opt); }
        else { arr = arr.filter(function (x) { return x !== opt; }); }
        data[k] = arr;
      } else {
        data[k] = t.value;
      }
      if (onChange) onChange(k, data);
    }
  }

  /* ---------------- block → HTML 預覽 ---------------- */
  function blocksToHtml(blocks) {
    var out = '';
    blocks.forEach(function (b) {
      if (!b) return;
      switch (b.type) {
        case 'title': out += '<h1>' + esc(b.text) + '</h1>'; break;
        case 'sub': out += '<p class="p-sub">' + esc(b.text) + '</p>'; break;
        case 'h': out += '<h2>' + esc(b.text) + '</h2>'; break;
        case 'p':
          out += '<p style="' + (b.indent ? 'text-indent:2em;' : '') + (b.bold ? 'font-weight:700;' : '') +
            (b.align === 'center' ? 'text-align:center;' : b.align === 'right' ? 'text-align:right;' : '') + '">' +
            nl2br(b.text) + '</p>';
          break;
        case 'pre': out += '<p class="pre">' + nl2br(b.text) + '</p>'; break;
        case 'spacer': out += '<div style="height:' + (b.after === 120 ? 10 : 14) + 'px"></div>'; break;
        case 'pagebreak': out += '<hr style="border:0;border-top:1px dashed #bbb;margin:22px 0">'; break;
        case 'signs':
          out += '<div class="sign">';
          (b.items || []).forEach(function (it) { out += '<div>' + nl2br(it) + '</div>'; });
          out += '</div>';
          break;
        case 'table': {
          out += '<table' + (b.borderless ? ' style="border:0"' : '') + '>';
          var widths = b.widths;
          (b.rows || []).forEach(function (row) {
            out += '<tr>';
            row.forEach(function (cell) {
              cell = cell || {};
              var tag = cell.head ? 'th' : 'td';
              var style = '';
              if (b.borderless) style += 'border:0;padding:4px 0;';
              if (cell.align === 'right') style += 'text-align:right;';
              if (cell.align === 'center') style += 'text-align:center;';
              if (cell.bold) style += 'font-weight:700;';
              out += '<' + tag + (cell.span > 1 ? ' colspan="' + cell.span + '"' : '') +
                (style ? ' style="' + style + '"' : '') + '>' + nl2br(cell.text) + '</' + tag + '>';
            });
            out += '</tr>';
          });
          out += '</table>';
          break;
        }
      }
    });
    return out;
  }

  /* ---------------- 團隊欄位 ---------------- */
  var TEAM_FIELDS = [
    { k: 'name', label: '團隊名稱', type: 'text', required: true },
    { k: 'type', label: '團隊類型', type: 'select', options: ['公司', '商號／工作室', '非營利組織', '學生團隊', '個人', '其他'] },
    { k: 'taxId', label: '統一編號／立案字號', type: 'text' },
    { k: 'owner', label: '負責人', type: 'text' },
    { k: 'contact', label: '聯絡人', type: 'text' },
    { k: 'phone', label: '聯絡電話', type: 'text' },
    { k: 'email', label: '電子郵件', type: 'text' },
    { k: 'addr', label: '通訊地址', type: 'text', span: true },
    { k: 'field', label: '領域／主題', type: 'text', placeholder: '例：地方創生、循環經濟、長照' },
    { k: 'space', label: '進駐空間', type: 'text', placeholder: '例：2樓 A-03 辦公室' },
    { k: 'members', label: '進駐人數', type: 'number' },
    { k: 'startDate', label: '進駐起日', type: 'date' },
    { k: 'endDate', label: '進駐迄日', type: 'date' },
    { k: 'fee', label: '每月使用費（元）', type: 'number' },
    { k: 'deposit', label: '保證金（元）', type: 'number' },
    { k: 'depositStatus', label: '保證金狀態', type: 'select', options: ['已繳', '未繳', '已退還', '部分退還', '不適用'] },
    { k: 'status', label: '進駐狀態', type: 'select', options: ['申請中', '進駐中', '已續約', '已退場'] },
    { k: 'note', label: '備註', type: 'textarea', span: true }
  ];

  var CONFIG_FIELDS = [
    { k: 'orgName', label: '單位名稱', type: 'text', placeholder: '新竹社會創新基地' },
    { k: 'orgOwner', label: '主辦／指導單位', type: 'text' },
    { k: 'orgRep', label: '代表人（職稱 姓名）', type: 'text', placeholder: '例：主任 王小明' },
    { k: 'orgId', label: '統一編號', type: 'text' },
    { k: 'orgTel', label: '聯絡電話', type: 'text' },
    { k: 'orgAddr', label: '地址', type: 'text', span: true },
    { k: 'contractTerms', label: '合約條款預設文字', type: 'textarea', rows: 14, span: true,
      note: '留空時會使用系統內建條款範本。製作合約時仍可逐案修改。' }
  ];

  /* ---------------- UI 狀態 ---------------- */
  var ui = {
    view: 'dashboard',
    teamForm: null,      // 正在編輯的團隊（物件）
    make: null,          // { typeId, teamId, data, recordId }
    confirm: null
  };

  var VIEWS = [
    { id: 'dashboard', ico: '◆', label: '總覽與提醒' },
    { id: 'teams', ico: '▣', label: '進駐團隊名冊' },
    { id: 'make', ico: '✎', label: '文件製作' },
    { id: 'records', ico: '▤', label: '文件紀錄' },
    { id: 'settings', ico: '⚙', label: '設定與備份' }
  ];

  /* ---------------- 版面 ---------------- */
  function modeText(s) {
    if (s.mode === 'cloud') return s.readOnly ? '雲端資料（唯讀）' : 'Claude 雲端資料庫．可跨裝置';
    if (s.mode === 'firebase') return 'Firebase 雲端資料庫．可跨裝置';
    return '本機瀏覽器儲存';
  }

  function footHtml(s) {
    return esc(modeText(s)) +
      (s.userName ? '<br>' + esc(s.userName) : '') +
      (s.mode === 'firebase' && s.authUser ?
        '<br><button class="btn sm" style="margin-top:8px" data-signout="1">登出</button>' : '');
  }

  function renderShell() {
    var s = global.Store.state;
    var nav = VIEWS.map(function (v) {
      return '<button class="nav' + (ui.view === v.id ? ' active' : '') + '" data-view="' + v.id + '">' +
        '<span class="nav-ico">' + v.ico + '</span>' + esc(v.label) + '</button>';
    }).join('');
    return '<aside class="sidebar">' +
      '<div class="brand"><b>' + esc((s.config && s.config.orgName) || '新竹社會創新基地') + '</b><span>行政文書系統 ' + APP_VERSION + '</span></div>' +
      nav +
      '<div class="spacer"></div>' +
      '<div class="side-foot">' + footHtml(s) + '</div>' +
      '</aside><main class="main" id="main"></main>';
  }

  function renderLogin(app, s) {
    var waiting = !s.authKnown;
    app.innerHTML = '<div class="login-wrap"><div class="login-card">' +
      '<b>' + esc((s.config && s.config.orgName) || '新竹社會創新基地') + '</b>' +
      '<span>行政文書系統 ' + esc(APP_VERSION) + '</span>' +
      (waiting
        ? '<div class="boot-dot" style="margin:22px auto 6px"></div><p class="hint">連線中…</p>'
        : '<p class="hint" style="margin:14px 0 18px">這套系統的資料存在雲端，請用已開通權限的 Google 帳號登入。</p>' +
          '<button class="btn primary" id="loginBtn">使用 Google 登入</button>') +
      (s.authError ? '<div class="banner" style="margin:18px 0 0;text-align:left">' + esc(s.authError) + '</div>' : '') +
      '</div></div>';
    if (!waiting) {
      $('#loginBtn').onclick = function () {
        var btn = this;
        btn.disabled = true; btn.textContent = '登入中…';
        global.Store.signIn().catch(function (err) {
          btn.disabled = false; btn.textContent = '使用 Google 登入';
          var code = (err && err.code) || '';
          if (code === 'auth/popup-closed-by-user') return;
          toast('登入失敗：' + (code || (err && err.message) || '未知原因'));
          render();
        });
      };
    }
  }

  function render() {
    var app = $('#app');
    var st = global.Store.state;
    if (st.mode === 'firebase' && !st.authUser) { renderLogin(app, st); return; }
    if (global.Store.firebaseConfigured() && !st.authKnown && st.mode !== 'cloud') { renderLogin(app, st); return; }
    if (!app.querySelector('.sidebar')) app.innerHTML = renderShell();
    $$('.nav', app).forEach(function (b) {
      b.classList.toggle('active', b.getAttribute('data-view') === ui.view);
    });
    var brand = $('.brand b', app);
    var cfgName = (global.Store.state.config && global.Store.state.config.orgName) || '新竹社會創新基地';
    if (brand && brand.textContent !== cfgName) brand.textContent = cfgName;
    var foot = $('.side-foot', app);
    if (foot) foot.innerHTML = footHtml(st);
    var main = $('#main');
    main.innerHTML = '';
    if (ui.view === 'dashboard') viewDashboard(main);
    else if (ui.view === 'teams') viewTeams(main);
    else if (ui.view === 'make') viewMake(main);
    else if (ui.view === 'records') viewRecords(main);
    else viewSettings(main);
    renderConfirm();
  }

  function go(view) {
    ui.view = view;
    if (view !== 'make') ui.make = null;
    if (view !== 'teams') ui.teamForm = null;
    if (location.hash.replace('#', '') !== view) location.hash = view;
    else render();
    window.scrollTo(0, 0);
  }

  /* ---------------- 總覽 ---------------- */
  function viewDashboard(main) {
    var s = global.Store.state;
    var active = s.teams.filter(function (t) { return t.status === '進駐中' || t.status === '已續約'; });
    var soon = s.teams.filter(function (t) {
      var d = daysUntil(t.endDate);
      return d != null && d >= 0 && d <= 60 && t.status !== '已退場';
    }).sort(function (a, b) { return daysUntil(a.endDate) - daysUntil(b.endDate); });
    var expired = s.teams.filter(function (t) {
      var d = daysUntil(t.endDate);
      return d != null && d < 0 && t.status !== '已退場';
    });
    var depositOpen = s.teams.filter(function (t) {
      return t.status === '已退場' && t.deposit && t.depositStatus !== '已退還' && t.depositStatus !== '不適用';
    });

    var html = '<div class="page-head"><div><h1>總覽與提醒</h1>' +
      '<p class="sub">進駐狀況、即將到期的合約與待辦事項。</p></div>' +
      '<button class="btn primary" data-view="make">製作文件</button></div>';

    if (s.loadingTimedOut) {
      html += '<div class="banner">雲端資料目前連不上，畫面上的內容可能不是最新的。稍後會自動恢復，不需重新整理。</div>';
    }
    if (s.mode === 'local') {
      html += '<div class="banner info">目前資料存在這台裝置的瀏覽器裡，不會跨裝置共用。要改成雲端，請填好 js/firebase-config.js 的 Firebase 設定；在那之前請到「設定與備份」定期匯出 JSON 保存。</div>';
    }
    if (s.authError) {
      html += '<div class="banner">' + esc(s.authError) + '</div>';
    }
    if (s.readOnly) {
      html += '<div class="banner">你對這份文件的權限是唯讀，可以製作與下載文件，但資料不會存回雲端。</div>';
    }

    html += '<div class="grid-stats">' +
      stat(active.length, '進駐中團隊') +
      stat(soon.length, '60 日內到期', soon.length > 0) +
      stat(expired.length, '已逾期未處理', expired.length > 0) +
      stat(depositOpen.length, '保證金待退還', depositOpen.length > 0) +
      stat(s.records.length, '已建立文件') +
      '</div>';

    html += '<div class="card"><h2>到期提醒</h2><p class="hint">進駐迄日在 60 日內或已逾期的團隊。</p>';
    var list = expired.concat(soon);
    if (!list.length) html += '<div class="empty">目前沒有即將到期的進駐期限。</div>';
    else {
      html += '<div class="table-wrap" style="margin-top:12px"><table class="list"><thead><tr>' +
        '<th>團隊</th><th>進駐空間</th><th>進駐迄日</th><th>狀態</th><th class="right">操作</th></tr></thead><tbody>';
      list.forEach(function (t) {
        var d = daysUntil(t.endDate);
        var tag = d < 0 ? '<span class="tag warn">已逾期 ' + Math.abs(d) + ' 天</span>'
          : '<span class="tag ' + (d <= 30 ? 'warn' : '') + '">剩 ' + d + ' 天</span>';
        html += '<tr><td><b>' + esc(t.name) + '</b><br><span class="f-note">' + esc(t.owner || '') + '</span></td>' +
          '<td>' + esc(t.space || '—') + '</td><td>' + esc(U.roc(t.endDate)) + '</td><td>' + tag + '</td>' +
          '<td class="right"><button class="btn sm" data-make="renewal" data-team="' + esc(t.id) + '">辦續約</button> ' +
          '<button class="btn sm" data-make="exit" data-team="' + esc(t.id) + '">辦退場</button></td></tr>';
      });
      html += '</tbody></table></div>';
    }
    html += '</div>';

    if (depositOpen.length) {
      html += '<div class="card"><h2>保證金待退還</h2><div class="table-wrap" style="margin-top:12px"><table class="list"><thead><tr>' +
        '<th>團隊</th><th>保證金</th><th>保證金狀態</th><th class="right">操作</th></tr></thead><tbody>';
      depositOpen.forEach(function (t) {
        html += '<tr><td>' + esc(t.name) + '</td><td>' + esc(U.money(t.deposit)) + ' 元</td>' +
          '<td><span class="tag warn">' + esc(t.depositStatus || '未註記') + '</span></td>' +
          '<td class="right"><button class="btn sm" data-make="deposit" data-team="' + esc(t.id) + '">辦退還</button></td></tr>';
      });
      html += '</tbody></table></div></div>';
    }

    html += '<div class="card"><h2>最近建立的文件</h2>';
    if (!s.records.length) html += '<div class="empty">還沒有文件紀錄。到「文件製作」建立第一份。</div>';
    else {
      html += '<div class="table-wrap" style="margin-top:12px"><table class="list"><thead><tr>' +
        '<th>文件</th><th>對象</th><th>建立時間</th><th class="right">操作</th></tr></thead><tbody>';
      s.records.slice(0, 6).forEach(function (r) {
        html += recordRow(r);
      });
      html += '</tbody></table></div>';
    }
    html += '</div>';

    main.innerHTML = html;
  }

  function stat(n, label, warn) {
    return '<div class="stat' + (warn ? ' warn' : '') + '"><b>' + n + '</b><span>' + esc(label) + '</span></div>';
  }

  function recordRow(r) {
    var type = T.byId(r.typeId);
    return '<tr><td><b>' + esc(type ? type.name : r.typeId) + '</b>' +
      (r.docNo ? '<br><span class="f-note">' + esc(r.docNo) + '</span>' : '') + '</td>' +
      '<td>' + esc(r.title || '—') + '</td>' +
      '<td>' + esc(String(r.createdAt || '').slice(0, 10)) + (r.author ? '<br><span class="f-note">' + esc(r.author) + '</span>' : '') + '</td>' +
      '<td class="right"><button class="btn sm" data-open-record="' + esc(r.id) + '">開啟</button> ' +
      '<button class="btn sm" data-dl-record="' + esc(r.id) + '">Word</button></td></tr>';
  }

  /* ---------------- 團隊名冊 ---------------- */
  function viewTeams(main) {
    var s = global.Store.state;
    var html = '<div class="page-head"><div><h1>進駐團隊名冊</h1>' +
      '<p class="sub">共 ' + s.teams.length + ' 筆。文件製作時會自動帶入這裡的資料。</p></div>' +
      '<button class="btn primary" id="newTeam">新增團隊</button></div>';

    if (ui.teamForm) {
      var t = ui.teamForm;
      html += '<div class="card" id="teamFormCard"><h2>' + (t.id ? '編輯團隊' : '新增團隊') + '</h2>' +
        '<p class="hint">團隊名稱為必填，其餘可之後補。</p>' +
        '<div class="fields" style="margin-top:14px" id="teamFields">' +
        TEAM_FIELDS.map(function (f) { return fieldHtml(f, t[f.k]); }).join('') +
        '</div><div class="actions"><button class="btn primary" id="saveTeam">儲存</button>' +
        '<button class="btn" id="cancelTeam">取消</button>' +
        (t.id ? '<button class="btn danger" id="delTeam">刪除這個團隊</button>' : '') +
        '</div></div>';
    }

    if (!s.teams.length) {
      html += '<div class="card"><div class="empty">名冊還是空的。先按右上角「新增團隊」建立第一個進駐團隊。</div></div>';
    } else {
      html += '<div class="table-wrap"><table class="list"><thead><tr>' +
        '<th>團隊</th><th>進駐空間</th><th>進駐期間</th><th>使用費／保證金</th><th>狀態</th><th class="right">操作</th>' +
        '</tr></thead><tbody>';
      s.teams.forEach(function (t) {
        var d = daysUntil(t.endDate);
        var statusTag = t.status === '已退場' ? '<span class="tag off">已退場</span>'
          : t.status === '申請中' ? '<span class="tag">申請中</span>'
            : (d != null && d < 0 ? '<span class="tag warn">期限已過</span>' : '<span class="tag ok">' + esc(t.status || '進駐中') + '</span>');
        html += '<tr><td><b>' + esc(t.name) + '</b><br><span class="f-note">' +
          esc([t.type, t.field, t.owner].filter(Boolean).join('／') || '—') + '</span></td>' +
          '<td>' + esc(t.space || '—') + (t.members ? '<br><span class="f-note">' + esc(t.members) + ' 人</span>' : '') + '</td>' +
          '<td>' + (t.startDate ? esc(U.roc(t.startDate)) : '—') + '<br><span class="f-note">至 ' + (t.endDate ? esc(U.roc(t.endDate)) : '—') + '</span></td>' +
          '<td>' + (t.fee ? esc(U.money(t.fee)) + ' 元/月' : '—') + '<br><span class="f-note">保證金 ' +
          (t.deposit ? esc(U.money(t.deposit)) + ' 元' : '—') + (t.depositStatus ? '（' + esc(t.depositStatus) + '）' : '') + '</span></td>' +
          '<td>' + statusTag + '</td>' +
          '<td class="right"><button class="btn sm" data-edit-team="' + esc(t.id) + '">編輯</button> ' +
          '<button class="btn sm" data-make-for="' + esc(t.id) + '">製作文件</button></td></tr>';
      });
      html += '</tbody></table></div>';
    }
    main.innerHTML = html;

    if (ui.teamForm) {
      bindFields($('#teamFields'), ui.teamForm);
      $('#saveTeam').onclick = function () {
        if (!String(ui.teamForm.name || '').trim()) { toast('請先填團隊名稱'); return; }
        global.Store.saveTeam(ui.teamForm).then(function () {
          ui.teamForm = null; toast('已儲存'); render();
        }, function () { toast('儲存失敗，資料僅保留在畫面上'); });
      };
      $('#cancelTeam').onclick = function () { ui.teamForm = null; render(); };
      if ($('#delTeam')) {
        $('#delTeam').onclick = function () {
          var id = ui.teamForm.id, name = ui.teamForm.name;
          askConfirm('刪除團隊「' + name + '」？', '名冊資料會刪除，已建立的文件紀錄不受影響。', function () {
            global.Store.removeTeam(id).then(function () { ui.teamForm = null; toast('已刪除'); render(); });
          });
        };
      }
      $('#teamFormCard').scrollIntoView({ block: 'nearest' });
    }
    $('#newTeam').onclick = function () {
      ui.teamForm = { status: '進駐中', depositStatus: '已繳' };
      render();
    };
  }

  /* ---------------- 文件製作 ---------------- */
  function viewMake(main) {
    var s = global.Store.state;
    if (!ui.make) {
      var html = '<div class="page-head"><div><h1>文件製作</h1>' +
        '<p class="sub">選一種文件，系統會帶入團隊資料，填完可直接下載 Word。</p></div></div>' +
        '<div class="doc-grid">';
      T.types.forEach(function (t) {
        html += '<button class="doc-card" data-pick-type="' + esc(t.id) + '">' +
          '<span class="badge">' + esc(t.badge) + '</span>' +
          '<b>' + esc(t.name) + '</b><span>' + esc(t.desc) + '</span></button>';
      });
      html += '</div>';
      main.innerHTML = html;
      return;
    }

    var type = T.byId(ui.make.typeId);
    if (!type) { ui.make = null; render(); return; }

    // 需要團隊但還沒選
    if (!type.noTeam && !ui.make.teamId) {
      var h = '<div class="page-head"><div><h1>' + esc(type.name) + '</h1>' +
        '<p class="sub">選擇這份文件的對象團隊。</p></div>' +
        '<button class="btn" data-back-type="1">換文件類型</button></div>';
      if (!s.teams.length) {
        h += '<div class="card"><div class="empty">名冊裡還沒有團隊。<br><br>' +
          '<button class="btn primary" data-view="teams">先去建立團隊</button></div></div>';
      } else {
        h += '<div class="card"><div class="fields one"><label class="f">選擇團隊<select id="pickTeam"><option value="">— 請選擇 —</option>' +
          s.teams.map(function (t) {
            return '<option value="' + esc(t.id) + '">' + esc(t.name) + (t.space ? '（' + esc(t.space) + '）' : '') + '</option>';
          }).join('') + '</select></label></div>' +
          '<div class="actions"><button class="btn primary" id="useTeam">下一步</button>' +
          '<button class="btn" id="noTeam">不綁定團隊，直接填</button></div></div>';
      }
      main.innerHTML = h;
      if ($('#useTeam')) {
        $('#useTeam').onclick = function () {
          var id = $('#pickTeam').value;
          if (!id) { toast('請先選團隊'); return; }
          startMake(type.id, id);
        };
        $('#noTeam').onclick = function () { startMake(type.id, '__none__'); };
      }
      return;
    }

    var d = ui.make.data;
    var html2 = '<div class="page-head"><div><h1>' + esc(type.name) + '</h1>' +
      '<p class="sub">' + esc(d.teamName ? '對象：' + d.teamName : type.desc) + '</p></div>' +
      '<div style="display:flex;gap:8px;flex-wrap:wrap">' +
      '<button class="btn" data-back-type="1">換文件類型</button>' +
      '<button class="btn primary" id="dlDoc">下載 Word</button></div></div>';

    if (type.id === 'contract') {
      html2 += '<div class="banner">合約條款為範本文字，正式簽約前請依基地管理規定與法務意見確認；本系統不提供法律意見。</div>';
    }

    html2 += '<div class="card"><h2>填寫內容</h2><div class="fields" style="margin-top:14px" id="docFields">' +
      type.fields.map(function (f) { return fieldHtml(f, d[f.k]); }).join('') + '</div>';

    if (type.id === 'deposit') {
      html2 += '<div class="inline-note" id="depositCalc"></div>';
    }
    html2 += '<div class="actions"><button class="btn primary" id="dlDoc2">下載 Word</button>' +
      '<button class="btn" id="saveRec">' + (ui.make.recordId ? '更新文件紀錄' : '存成文件紀錄') + '</button>' +
      '<button class="btn" id="copyText">複製文字</button>' +
      (type.noTeam ? '' : '<button class="btn" id="syncTeam">把日期／金額寫回團隊名冊</button>') +
      '</div></div>';

    html2 += '<div class="card"><h2>文件預覽</h2><p class="hint">下方為 Word 版面的內容預覽，實際排版以下載的 .docx 為準。</p>' +
      '<div class="paper" id="paper"></div></div>';

    main.innerHTML = html2;

    var paper = $('#paper');
    function refresh() {
      paper.innerHTML = blocksToHtml(type.blocks(d, s.config || {}));
      if (type.id === 'deposit') {
        var c = type.compute(d);
        $('#depositCalc').textContent = '扣款合計 ' + U.money(c.deductTotal || 0) + ' 元，應退金額 ' +
          U.money(c.refund) + ' 元' + (c.refund < 0 ? '（金額為負，請確認扣款數字）' : '');
      }
    }
    refresh();
    bindFields($('#docFields'), d, refresh);

    function doDownload() {
      var blob = global.DocxEngine.build(type.blocks(d, s.config || {}), {
        title: type.name + ' ' + (d.teamName || d.studentName || ''),
        footer: '本文件由 ' + ((s.config && s.config.orgName) || '新竹社會創新基地') + ' 行政文書系統產生'
      });
      saveFile(T.fileName(type, d), blob);
      saveRecord(true);
    }
    $('#dlDoc').onclick = doDownload;
    $('#dlDoc2').onclick = doDownload;

    function saveRecord(silent) {
      var rec = {
        id: ui.make.recordId || undefined,
        typeId: type.id,
        teamId: ui.make.teamId === '__none__' ? '' : ui.make.teamId,
        title: d.teamName || d.studentName || type.name,
        docNo: d.docNo || '',
        data: d
      };
      return global.Store.saveRecord(rec).then(function (saved) {
        ui.make.recordId = saved.id;
        if (!silent) { toast('已存成文件紀錄'); render(); }
      }, function () { if (!silent) toast('紀錄儲存失敗'); });
    }
    $('#saveRec').onclick = function () { saveRecord(false); };

    $('#copyText').onclick = function () {
      var text = blocksToText(type.blocks(d, s.config || {}));
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(function () { toast('已複製文件文字'); },
          function () { toast('複製失敗，請手動選取預覽內容'); });
      } else toast('此環境不支援複製，請手動選取預覽內容');
    };

    if ($('#syncTeam')) {
      $('#syncTeam').onclick = function () {
        var team = null;
        s.teams.forEach(function (t) { if (t.id === ui.make.teamId) team = t; });
        if (!team) { toast('這份文件沒有綁定名冊中的團隊'); return; }
        var patch = Object.assign({}, team);
        if (type.id === 'contract') {
          if (d.startDate) patch.startDate = d.startDate;
          if (d.endDate) patch.endDate = d.endDate;
          if (d.fee) patch.fee = d.fee;
          if (d.deposit) patch.deposit = d.deposit;
          if (d.space) patch.space = d.space;
          patch.status = '進駐中';
        } else if (type.id === 'renewal') {
          if (d.newStart) patch.startDate = d.newStart;
          if (d.newEnd) patch.endDate = d.newEnd;
          if (d.fee) patch.fee = d.fee;
          if (d.result === '同意續約' || d.result === '同意續約（附條件）') patch.status = '已續約';
        } else if (type.id === 'exit') {
          patch.status = '已退場';
          if (d.exitDate) patch.exitDate = d.exitDate;
        } else if (type.id === 'deposit') {
          patch.depositStatus = type.compute(d).refund > 0 ? '已退還' : patch.depositStatus;
        }
        global.Store.saveTeam(patch).then(function () { toast('已寫回團隊名冊'); });
      };
    }
  }

  function blocksToText(blocks) {
    var out = [];
    blocks.forEach(function (b) {
      if (!b) return;
      if (b.type === 'table') {
        (b.rows || []).forEach(function (row) {
          out.push(row.map(function (c) { return String((c && c.text) || '').replace(/\n/g, ' '); }).join('\t'));
        });
        out.push('');
      } else if (b.type === 'signs') {
        out.push((b.items || []).join('\t'));
      } else if (b.type === 'spacer' || b.type === 'pagebreak') {
        out.push('');
      } else if (b.text != null) {
        out.push(b.text);
      }
    });
    return out.join('\n');
  }

  function startMake(typeId, teamId, record) {
    var type = T.byId(typeId);
    var s = global.Store.state;
    var team = null;
    if (teamId && teamId !== '__none__') s.teams.forEach(function (t) { if (t.id === teamId) team = t; });
    ui.make = {
      typeId: typeId,
      teamId: teamId || '',
      recordId: record ? record.id : null,
      data: record ? Object.assign(T.prefill(type, team, s.config || {}), record.data || {})
        : T.prefill(type, team, s.config || {})
    };
    ui.view = 'make';
    if (location.hash.replace('#', '') !== 'make') location.hash = 'make';
    else render();
    window.scrollTo(0, 0);
  }

  /* ---------------- 文件紀錄 ---------------- */
  function viewRecords(main) {
    var s = global.Store.state;
    var html = '<div class="page-head"><div><h1>文件紀錄</h1>' +
      '<p class="sub">共 ' + s.records.length + ' 筆。可重新開啟修改或再次下載。</p></div>' +
      '<button class="btn primary" data-view="make">製作新文件</button></div>';
    if (!s.records.length) {
      html += '<div class="card"><div class="empty">還沒有文件紀錄。</div></div>';
    } else {
      html += '<div class="card"><div class="fields" style="grid-template-columns:repeat(auto-fit,minmax(170px,1fr))">' +
        '<label class="f">文件類型<select id="fType"><option value="">全部</option>' +
        T.types.map(function (t) { return '<option value="' + esc(t.id) + '">' + esc(t.name) + '</option>'; }).join('') +
        '</select></label>' +
        '<label class="f">關鍵字<input id="fQ" placeholder="團隊名稱、案號"></label></div></div>';
      html += '<div class="table-wrap" id="recTable"></div>';
    }
    main.innerHTML = html;

    function paint() {
      var ty = $('#fType') ? $('#fType').value : '';
      var q = $('#fQ') ? $('#fQ').value.trim() : '';
      var rows = s.records.filter(function (r) {
        if (ty && r.typeId !== ty) return false;
        if (q) {
          var hay = [r.title, r.docNo, (T.byId(r.typeId) || {}).name].join(' ');
          if (hay.indexOf(q) < 0) return false;
        }
        return true;
      });
      var h = '<table class="list"><thead><tr><th>文件</th><th>對象</th><th>建立時間</th><th class="right">操作</th></tr></thead><tbody>';
      if (!rows.length) h += '<tr><td colspan="4"><div class="empty">沒有符合條件的紀錄。</div></td></tr>';
      rows.forEach(function (r) {
        h += '<tr><td><b>' + esc((T.byId(r.typeId) || {}).name || r.typeId) + '</b>' +
          (r.docNo ? '<br><span class="f-note">' + esc(r.docNo) + '</span>' : '') + '</td>' +
          '<td>' + esc(r.title || '—') + '</td>' +
          '<td>' + esc(String(r.createdAt || '').slice(0, 10)) + (r.author ? '<br><span class="f-note">' + esc(r.author) + '</span>' : '') + '</td>' +
          '<td class="right"><button class="btn sm" data-open-record="' + esc(r.id) + '">開啟</button> ' +
          '<button class="btn sm" data-dl-record="' + esc(r.id) + '">Word</button> ' +
          '<button class="btn sm danger" data-del-record="' + esc(r.id) + '">刪除</button></td></tr>';
      });
      $('#recTable').innerHTML = h + '</tbody></table>';
    }
    if ($('#recTable')) {
      paint();
      $('#fType').onchange = paint;
      $('#fQ').oninput = paint;
    }
  }

  /* ---------------- 設定與備份 ---------------- */
  function viewSettings(main) {
    var s = global.Store.state;
    var cfg = Object.assign({}, global.Store.defaults, s.config || {});
    var draft = Object.assign({}, cfg);
    var html = '<div class="page-head"><div><h1>設定與備份</h1>' +
      '<p class="sub">單位資料會自動帶入每一份文件的表頭與用印欄。</p></div></div>' +
      '<div class="card"><h2>單位資料</h2><div class="fields" style="margin-top:14px" id="cfgFields">' +
      CONFIG_FIELDS.map(function (f) { return fieldHtml(f, cfg[f.k]); }).join('') +
      '</div><div class="actions"><button class="btn primary" id="saveCfg">儲存設定</button>' +
      '<button class="btn" id="fillTerms">填入內建合約條款範本</button></div></div>';

    html += '<div class="card"><h2>資料備份</h2><p class="hint">匯出的 JSON 含團隊名冊、文件紀錄與單位設定，可用於換裝置或留存。</p>' +
      '<div class="actions"><button class="btn primary" id="expBtn">匯出 JSON</button>' +
      '<label class="btn" style="display:inline-flex;align-items:center;cursor:pointer">匯入 JSON（合併）' +
      '<input type="file" id="impFile" accept=".json,application/json" hidden></label></div>' +
      '<p class="inline-note">匯入採合併方式：相同 id 會被覆蓋，其餘資料保留。</p></div>';

    html += '<div class="card"><h2>關於這套系統</h2>' +
      '<p class="hint">' + esc(APP_VERSION) + '｜文件類型 ' + T.types.length + ' 種｜' +
      '程式碼分為 index.html 外殼與 js/docx.js、js/templates.js、js/store.js、js/app.js。' +
      'Word 匯出不依賴外部套件，可直接部署到 GitHub Pages。</p>' +
      '<p class="inline-note">資料儲存：' + esc(
        s.mode === 'cloud' ? 'Claude 雲端資料庫（登入者可跨裝置共用）'
          : s.mode === 'firebase' ? 'Firebase Firestore（' + (s.authUser ? s.authUser.email : '') + '）'
            : '本機瀏覽器 localStorage'
      ) + '。</p>' +
      (s.mode === 'local' && !global.Store.firebaseConfigured()
        ? '<p class="inline-note">要改用雲端：在 Firebase Console 建專案 → 啟用 Google 登入與 Firestore → 把設定貼進 <code>js/firebase-config.js</code> → 把 <code>firestore.rules</code> 的 allowedEmails 換成承辦人信箱並發布 → 在 Authentication 的授權網域加入本站網域。</p>'
        : '') + '</div>';

    main.innerHTML = html;
    bindFields($('#cfgFields'), draft);
    $('#saveCfg').onclick = function () {
      global.Store.saveConfig(draft).then(function () { toast('設定已儲存'); render(); },
        function () { toast('設定儲存失敗'); });
    };
    $('#fillTerms').onclick = function () {
      draft.contractTerms = T.defaultTerms;
      var ta = $('#f_contractTerms');
      if (ta) ta.value = T.defaultTerms;
      toast('已填入範本，記得按儲存');
    };
    $('#expBtn').onclick = function () {
      var blob = new Blob([global.Store.exportJson()], { type: 'application/json' });
      saveFile('行政文書系統備份_' + U.roc(U.todayISO(), 'slash').replace(/\//g, '') + '.json', blob);
    };
    $('#impFile').onchange = function (ev) {
      var file = ev.target.files && ev.target.files[0];
      if (!file) return;
      var fr = new FileReader();
      fr.onload = function () {
        global.Store.importJson(String(fr.result), 'merge').then(function (r) {
          toast('已匯入 ' + r.teams + ' 個團隊、' + r.records + ' 筆文件');
          render();
        }, function (err) { toast(err.message || '匯入失敗'); });
      };
      fr.readAsText(file, 'utf-8');
      ev.target.value = '';
    };
  }

  /* ---------------- 確認視窗 ---------------- */
  function askConfirm(title, body, onYes) {
    ui.confirm = { title: title, body: body, onYes: onYes };
    renderConfirm();
  }
  function renderConfirm() {
    var old = $('.modal-back');
    if (old) old.remove();
    if (!ui.confirm) return;
    var wrap = document.createElement('div');
    wrap.className = 'modal-back';
    wrap.innerHTML = '<div class="modal"><h3>' + esc(ui.confirm.title) + '</h3><p>' + esc(ui.confirm.body) + '</p>' +
      '<div class="actions"><button class="btn danger" id="cfYes">確定</button><button class="btn" id="cfNo">取消</button></div></div>';
    document.body.appendChild(wrap);
    $('#cfYes', wrap).onclick = function () {
      var fn = ui.confirm.onYes; ui.confirm = null; renderConfirm(); if (fn) fn();
    };
    $('#cfNo', wrap).onclick = function () { ui.confirm = null; renderConfirm(); };
    wrap.addEventListener('click', function (e) { if (e.target === wrap) { ui.confirm = null; renderConfirm(); } });
  }

  /* ---------------- 全域事件 ---------------- */
  document.addEventListener('click', function (ev) {
    if (ev.target.closest && ev.target.closest('[data-signout]')) {
      global.Store.signOut().then(function () { ui.make = null; ui.teamForm = null; toast('已登出'); });
      return;
    }
    var t = ev.target.closest ? ev.target.closest('[data-view],[data-pick-type],[data-edit-team],[data-make-for],[data-make],[data-open-record],[data-dl-record],[data-del-record],[data-back-type]') : null;
    if (!t) return;
    var s = global.Store.state;

    if (t.hasAttribute('data-view')) { go(t.getAttribute('data-view')); return; }
    if (t.hasAttribute('data-pick-type')) { startMake(t.getAttribute('data-pick-type'), ''); return; }
    if (t.hasAttribute('data-back-type')) { ui.make = null; render(); return; }
    if (t.hasAttribute('data-edit-team')) {
      var id = t.getAttribute('data-edit-team');
      s.teams.forEach(function (x) { if (x.id === id) ui.teamForm = Object.assign({}, x); });
      ui.view = 'teams'; render(); return;
    }
    if (t.hasAttribute('data-make-for')) { ui.make = null; ui.view = 'make'; render();
      var pending = t.getAttribute('data-make-for');
      ui.pendingTeam = pending; toast('請選擇要製作的文件類型'); return; }
    if (t.hasAttribute('data-make')) { startMake(t.getAttribute('data-make'), t.getAttribute('data-team')); return; }
    if (t.hasAttribute('data-open-record')) {
      var rid = t.getAttribute('data-open-record'), rec = null;
      s.records.forEach(function (r) { if (r.id === rid) rec = r; });
      if (rec) startMake(rec.typeId, rec.teamId || '__none__', rec);
      return;
    }
    if (t.hasAttribute('data-dl-record')) {
      var rid2 = t.getAttribute('data-dl-record'), rec2 = null;
      s.records.forEach(function (r) { if (r.id === rid2) rec2 = r; });
      if (!rec2) return;
      var type = T.byId(rec2.typeId);
      if (!type) return;
      var data = Object.assign({}, rec2.data || {});
      var blob = global.DocxEngine.build(type.blocks(data, s.config || {}), {
        title: type.name, footer: '本文件由 ' + ((s.config && s.config.orgName) || '新竹社會創新基地') + ' 行政文書系統產生'
      });
      saveFile(T.fileName(type, data), blob);
      return;
    }
    if (t.hasAttribute('data-del-record')) {
      var rid3 = t.getAttribute('data-del-record');
      askConfirm('刪除這筆文件紀錄？', '刪除後無法復原，已下載的 Word 檔不受影響。', function () {
        global.Store.removeRecord(rid3).then(function () { toast('已刪除'); render(); });
      });
      return;
    }
  });

  // 從名冊按「製作文件」後，選了類型要自動帶團隊
  var origStartMake = startMake;
  startMake = function (typeId, teamId, record) {
    if (!teamId && ui.pendingTeam) { teamId = ui.pendingTeam; ui.pendingTeam = null; }
    return origStartMake(typeId, teamId, record);
  };

  window.addEventListener('hashchange', function () {
    var h = location.hash.replace('#', '');
    if (VIEWS.some(function (v) { return v.id === h; })) { ui.view = h; render(); }
  });

  /* ---------------- 啟動 ---------------- */
  function boot() {
    var h = location.hash.replace('#', '');
    if (VIEWS.some(function (v) { return v.id === h; })) ui.view = h;
    $('#boot').hidden = true;
    $('#app').hidden = false;
    render();
    global.Store.on(function () {
      // 正在填表時不重畫表單，避免打斷輸入
      if (ui.view === 'make' && ui.make) {
        var foot = $('.side-foot');
        if (foot) foot.innerHTML = footHtml(global.Store.state);
        return;
      }
      if (ui.teamForm) return;
      render();
    });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})(window);
