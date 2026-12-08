/* templates.js — 文件類型定義（欄位 + 文件內容）
   每一種文件回傳中性的 block 陣列，網頁預覽與 Word 匯出共用同一份內容。 */
(function (global) {
  'use strict';

  /* ---------------- 小工具 ---------------- */
  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function todayISO() {
    var d = new Date();
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
  }

  /* 西元 yyyy-mm-dd → 民國 115年01月01日 */
  function roc(iso, opt) {
    if (!iso) return '　　年　　月　　日';
    var m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) return String(iso);
    var y = Number(m[1]) - 1911;
    if (opt === 'slash') return y + '/' + m[2] + '/' + m[3];
    return y + '年' + m[2] + '月' + m[3] + '日';
  }

  function rocYear(iso) {
    var m = String(iso || '').match(/^(\d{4})/);
    return m ? Number(m[1]) - 1911 : '';
  }

  function money(v) {
    var n = Number(String(v == null ? '' : v).replace(/[^\d.-]/g, ''));
    if (!isFinite(n) || !n) return n === 0 ? '0' : '';
    return n.toLocaleString('en-US');
  }

  function num(v) {
    var n = Number(String(v == null ? '' : v).replace(/[^\d.-]/g, ''));
    return isFinite(n) ? n : 0;
  }

  function or(v, fallback) {
    var s = (v == null ? '' : String(v)).trim();
    return s || (fallback == null ? '　' : fallback);
  }

  /* 勾選清單 → ■ / □ 文字 */
  function checkText(all, selected) {
    selected = selected || [];
    var lines = [];
    for (var i = 0; i < all.length; i++) {
      lines.push((selected.indexOf(all[i]) >= 0 ? '■ ' : '□ ') + all[i]);
    }
    return lines.join('\n');
  }

  function checkRows(all, selected, perRow) {
    selected = selected || []; perRow = perRow || 2;
    var rows = [], row = [];
    for (var i = 0; i < all.length; i++) {
      row.push({ text: (selected.indexOf(all[i]) >= 0 ? '■ ' : '□ ') + all[i] });
      if (row.length === perRow) { rows.push(row); row = []; }
    }
    if (row.length) {
      while (row.length < perRow) row.push({ text: '' });
      rows.push(row);
    }
    return rows;
  }

  function orgLine(cfg) {
    var bits = [];
    if (cfg.orgAddr) bits.push('地址：' + cfg.orgAddr);
    if (cfg.orgTel) bits.push('電話：' + cfg.orgTel);
    return bits.join('　　');
  }

  function footer(cfg, d, label) {
    var bits = [];
    if (label) bits.push(label);
    bits.push('列印日期：' + roc(todayISO()));
    bits.push(cfg.orgName || '新竹社會創新基地');
    return bits.join('　|　');
  }

  var SPACE_OPTIONS = ['獨立辦公空間', '共享辦公座位', '共創工作桌', '會議室使用權', '活動場地使用權', '倉儲空間'];
  var EXIT_ITEMS = ['空間已清空並恢復原狀', '鑰匙／門禁卡已繳回', '設備器材清點無缺損', '水電費用已結清', '場地使用費已結清', '網路設備已歸還', '個人物品已全數帶離', '垃圾已清運完畢'];
  var DEPOSIT_CHECK = ['空間已點交完成', '無積欠使用費', '無設備損壞賠償', '退場點交單已簽署', '帳戶資料已確認'];

  function computeDeposit(d) {
    var deduct = num(d.deduct1Amt) + num(d.deduct2Amt) + num(d.deduct3Amt);
    return { deductTotal: deduct, refund: num(d.depositAmount) - deduct };
  }

  var DEFAULT_TERMS =
    '第一條　甲方同意提供本基地前列空間供乙方於進駐期間內作為營運、辦公及團隊活動使用，乙方不得轉租、轉借或變更使用目的。\n' +
    '第二條　乙方應於每月繳款日前繳納空間使用費，逾期經通知仍未繳納者，甲方得終止本合約。\n' +
    '第三條　乙方應於簽約時繳交保證金，於進駐期間屆滿、空間點交完成且無欠費及損壞賠償情形後，依甲方作業程序無息退還。\n' +
    '第四條　乙方應遵守本基地管理規定、公共區域使用規範及門禁與消防安全規定，並負責維護所使用空間之整潔與安全。\n' +
    '第五條　乙方使用空間期間，因故意或過失致設備、設施損壞者，應負修復或賠償責任。\n' +
    '第六條　乙方應配合甲方辦理進駐成果填報、訪視、成果發表及相關推廣活動。\n' +
    '第七條　進駐期間屆滿如需續約，乙方應於期滿一個月前提出續約申請，經甲方審核同意後另行簽訂。\n' +
    '第八條　本合約未規定事項，依本基地管理規定及相關法令辦理；如有爭議，雙方同意本於誠信協商解決。';

  /* ---------------- 文件類型 ---------------- */
  var TYPES = [];

  /* 1. 進駐合約書 ------------------------------------------------ */
  TYPES.push({
    id: 'contract',
    name: '進駐合約書',
    badge: '進駐必備',
    desc: '進駐空間使用合約，含合約基本資料、使用範圍與合約條款。',
    fields: [
      { k: 'docNo', label: '合約編號', type: 'text', placeholder: '例：HSI-115-001' },
      { k: 'signDate', label: '簽約日期', type: 'date', required: true },
      { k: 'startDate', label: '進駐起日', type: 'date', required: true },
      { k: 'endDate', label: '進駐迄日', type: 'date', required: true },
      { k: 'space', label: '進駐空間', type: 'text', placeholder: '例：2樓 A-03 辦公室' },
      { k: 'useScope', label: '使用範圍', type: 'checks', options: SPACE_OPTIONS, span: true },
      { k: 'fee', label: '每月使用費（元）', type: 'number' },
      { k: 'deposit', label: '保證金（元）', type: 'number' },
      { k: 'payDay', label: '每月繳款日', type: 'text', placeholder: '例：每月 5 日前' },
      { k: 'members', label: '進駐人數', type: 'number' },
      { k: 'terms', label: '合約條款', type: 'textarea', rows: 14, span: true, fromConfig: 'contractTerms',
        note: '條款為範本文字，請依基地實際管理規定與法務意見調整後再用於正式簽約。' },
      { k: 'note', label: '其他約定事項', type: 'textarea', span: true }
    ],
    blocks: function (d, cfg) {
      return [
        { type: 'title', text: '進駐空間使用合約書' },
        { type: 'sub', text: (cfg.orgName || '新竹社會創新基地') + (d.docNo ? '　合約編號：' + d.docNo : '') },
        { type: 'p', indent: 480, text:
          '立合約書人：甲方　' + or(cfg.orgName, '新竹社會創新基地') + '（以下簡稱甲方）' },
        { type: 'p', indent: 480, text: '　　　　　　乙方　' + or(d.teamName) + '（以下簡稱乙方）' },
        { type: 'p', indent: 480, text:
          '雙方就甲方所管理之進駐空間使用事項，本於平等互惠原則，訂立本合約，條款如下：' },
        { type: 'h', text: '一、合約基本資料' },
        { type: 'table', widths: [22, 28, 22, 28], rows: [
          [{ text: '團隊名稱', head: true }, { text: or(d.teamName) }, { text: '團隊類型', head: true }, { text: or(d.teamType) }],
          [{ text: '統一編號', head: true }, { text: or(d.taxId, '—') }, { text: '負責人', head: true }, { text: or(d.owner) }],
          [{ text: '聯絡人', head: true }, { text: or(d.contact) }, { text: '聯絡電話', head: true }, { text: or(d.phone) }],
          [{ text: '電子郵件', head: true }, { text: or(d.email), span: 3 }],
          [{ text: '通訊地址', head: true }, { text: or(d.addr), span: 3 }],
          [{ text: '進駐空間', head: true }, { text: or(d.space) }, { text: '進駐人數', head: true }, { text: d.members ? d.members + ' 人' : '—' }],
          [{ text: '進駐期間', head: true }, { text: roc(d.startDate) + ' 至 ' + roc(d.endDate), span: 3 }],
          [{ text: '每月使用費', head: true }, { text: d.fee ? '新臺幣 ' + money(d.fee) + ' 元' : '—' }, { text: '繳款期限', head: true }, { text: or(d.payDay, '—') }],
          [{ text: '保證金', head: true }, { text: d.deposit ? '新臺幣 ' + money(d.deposit) + ' 元' : '—' }, { text: '簽約日期', head: true }, { text: roc(d.signDate) }]
        ] },
        { type: 'h', text: '二、使用範圍' },
        { type: 'table', widths: [50, 50], rows: checkRows(SPACE_OPTIONS, d.useScope, 2) },
        { type: 'h', text: '三、合約條款' },
        { type: 'pre', text: or(d.terms || cfg.contractTerms || DEFAULT_TERMS, '') },
        d.note ? { type: 'h', text: '四、其他約定事項' } : null,
        d.note ? { type: 'pre', text: d.note } : null,
        { type: 'spacer' },
        { type: 'p', indent: 480, text: '本合約壹式貳份，由甲、乙雙方各執壹份為憑。' },
        { type: 'spacer' },
        { type: 'table', widths: [50, 50], borderless: true, rows: [[
          { text: '甲方：' + or(cfg.orgName, '新竹社會創新基地') + '\n代表人：' + or(cfg.orgRep, '　　　　　') +
            '\n統一編號：' + or(cfg.orgId, '　　　　　') + '\n地址：' + or(cfg.orgAddr, '　　　　　') +
            '\n\n簽章：＿＿＿＿＿＿＿＿' },
          { text: '乙方：' + or(d.teamName) + '\n負責人：' + or(d.owner, '　　　　　') +
            '\n統一編號：' + or(d.taxId, '　　　　　') + '\n地址：' + or(d.addr, '　　　　　') +
            '\n\n簽章：＿＿＿＿＿＿＿＿' }
        ]] },
        { type: 'spacer', after: 120 },
        { type: 'p', align: 'center', text: '中華民國　' + or(rocYear(d.signDate), '　　') + '　年　' +
          (d.signDate ? Number(d.signDate.slice(5, 7)) : '　　') + '　月　' +
          (d.signDate ? Number(d.signDate.slice(8, 10)) : '　　') + '　日' }
      ];
    }
  });

  /* 2. 續約同意書 ------------------------------------------------ */
  TYPES.push({
    id: 'renewal',
    name: '續約申請暨同意書',
    badge: '期滿前辦理',
    desc: '團隊續約申請與審核意見，含原進駐期間與新期間對照。',
    fields: [
      { k: 'docNo', label: '案號', type: 'text' },
      { k: 'applyDate', label: '申請日期', type: 'date', required: true },
      { k: 'oldStart', label: '原進駐起日', type: 'date' },
      { k: 'oldEnd', label: '原進駐迄日', type: 'date' },
      { k: 'newStart', label: '續約起日', type: 'date', required: true },
      { k: 'newEnd', label: '續約迄日', type: 'date', required: true },
      { k: 'space', label: '進駐空間', type: 'text' },
      { k: 'fee', label: '續約後每月使用費（元）', type: 'number' },
      { k: 'deposit', label: '保證金處理', type: 'select', options: ['原保證金續用', '補繳差額', '重新繳交', '不適用'] },
      { k: 'reason', label: '續約理由與本期成果', type: 'textarea', rows: 6, span: true,
        placeholder: '例：本期完成○○計畫、累積服務○○人次，續約後將推動…' },
      { k: 'plan', label: '續約後營運計畫重點', type: 'textarea', rows: 6, span: true },
      { k: 'review', label: '審核意見', type: 'textarea', rows: 4, span: true },
      { k: 'result', label: '審核結果', type: 'select', options: ['同意續約', '同意續約（附條件）', '不同意續約', '待補件'] }
    ],
    blocks: function (d, cfg) {
      return [
        { type: 'title', text: '進駐團隊續約申請暨同意書' },
        { type: 'sub', text: (cfg.orgName || '新竹社會創新基地') + (d.docNo ? '　案號：' + d.docNo : '') },
        { type: 'h', text: '一、申請團隊資料' },
        { type: 'table', widths: [22, 28, 22, 28], rows: [
          [{ text: '團隊名稱', head: true }, { text: or(d.teamName) }, { text: '負責人', head: true }, { text: or(d.owner) }],
          [{ text: '聯絡人', head: true }, { text: or(d.contact) }, { text: '聯絡電話', head: true }, { text: or(d.phone) }],
          [{ text: '電子郵件', head: true }, { text: or(d.email) }, { text: '申請日期', head: true }, { text: roc(d.applyDate) }],
          [{ text: '進駐空間', head: true }, { text: or(d.space), span: 3 }]
        ] },
        { type: 'h', text: '二、進駐期間' },
        { type: 'table', widths: [22, 28, 22, 28], rows: [
          [{ text: '原進駐期間', head: true }, { text: roc(d.oldStart) + ' 至 ' + roc(d.oldEnd), span: 3 }],
          [{ text: '申請續約期間', head: true }, { text: roc(d.newStart) + ' 至 ' + roc(d.newEnd), span: 3 }],
          [{ text: '每月使用費', head: true }, { text: d.fee ? '新臺幣 ' + money(d.fee) + ' 元' : '—' },
           { text: '保證金處理', head: true }, { text: or(d.deposit, '原保證金續用') }]
        ] },
        { type: 'h', text: '三、續約理由與本期成果' },
        { type: 'pre', text: or(d.reason, '（略）') },
        { type: 'h', text: '四、續約後營運計畫重點' },
        { type: 'pre', text: or(d.plan, '（略）') },
        { type: 'h', text: '五、審核' },
        { type: 'table', widths: [22, 78], rows: [
          [{ text: '審核意見', head: true }, { text: or(d.review, '') }],
          [{ text: '審核結果', head: true }, { text: or(d.result, '　') }]
        ] },
        { type: 'spacer' },
        { type: 'table', widths: [25, 25, 25, 25], rows: [
          [{ text: '申請團隊簽章', head: true, align: 'center' }, { text: '承辦人', head: true, align: 'center' },
           { text: '單位主管', head: true, align: 'center' }, { text: '核定', head: true, align: 'center' }],
          [{ text: '\n\n' }, { text: '\n\n' }, { text: '\n\n' }, { text: '\n\n' }]
        ] },
        { type: 'spacer', after: 100 },
        { type: 'p', align: 'right', text: '填表日期：' + roc(d.applyDate) }
      ];
    }
  });

  /* 3. 保證金退還申請單 ----------------------------------------- */
  TYPES.push({
    id: 'deposit',
    name: '保證金退還申請單',
    badge: '退場辦理',
    desc: '保證金退還、扣款明細與應退金額自動計算，含簽核欄。',
    fields: [
      { k: 'docNo', label: '案號', type: 'text' },
      { k: 'applyDate', label: '申請日期', type: 'date', required: true },
      { k: 'exitDate', label: '退場日期', type: 'date' },
      { k: 'space', label: '原進駐空間', type: 'text' },
      { k: 'depositAmount', label: '原繳保證金（元）', type: 'number', required: true },
      { k: 'deduct1Item', label: '扣款項目 1', type: 'text', placeholder: '例：場地使用費欠繳' },
      { k: 'deduct1Amt', label: '扣款金額 1（元）', type: 'number' },
      { k: 'deduct2Item', label: '扣款項目 2', type: 'text' },
      { k: 'deduct2Amt', label: '扣款金額 2（元）', type: 'number' },
      { k: 'deduct3Item', label: '扣款項目 3', type: 'text' },
      { k: 'deduct3Amt', label: '扣款金額 3（元）', type: 'number' },
      { k: 'checks', label: '退還前檢核', type: 'checks', options: DEPOSIT_CHECK, span: true },
      { k: 'bankName', label: '受款銀行／分行', type: 'text' },
      { k: 'acctName', label: '戶名', type: 'text' },
      { k: 'acctNo', label: '帳號', type: 'text', note: '如不需在系統留存帳號，可留空，僅於紙本填寫。' },
      { k: 'note', label: '備註', type: 'textarea', span: true }
    ],
    compute: computeDeposit,
    blocks: function (d, cfg) {
      var c = computeDeposit(d);
      var rows = [[{ text: '項目', head: true, align: 'center' }, { text: '說明', head: true, align: 'center' }, { text: '金額（元）', head: true, align: 'center' }]];
      rows.push([{ text: '原繳保證金' }, { text: '進駐時繳交' }, { text: money(d.depositAmount), align: 'right' }]);
      var any = false;
      for (var i = 1; i <= 3; i++) {
        var item = d['deduct' + i + 'Item'], amt = d['deduct' + i + 'Amt'];
        if (item || num(amt)) {
          any = true;
          rows.push([{ text: '扣款 ' + i }, { text: or(item, '—') }, { text: '-' + money(amt || 0), align: 'right' }]);
        }
      }
      if (!any) rows.push([{ text: '扣款' }, { text: '無' }, { text: '0', align: 'right' }]);
      rows.push([{ text: '應退金額', bold: true }, { text: '原繳保證金扣除上列扣款後金額', bold: true },
        { text: money(c.refund), align: 'right', bold: true }]);

      return [
        { type: 'title', text: '進駐保證金退還申請單' },
        { type: 'sub', text: (cfg.orgName || '新竹社會創新基地') + (d.docNo ? '　案號：' + d.docNo : '') },
        { type: 'h', text: '一、申請人資料' },
        { type: 'table', widths: [22, 28, 22, 28], rows: [
          [{ text: '團隊名稱', head: true }, { text: or(d.teamName) }, { text: '負責人', head: true }, { text: or(d.owner) }],
          [{ text: '統一編號', head: true }, { text: or(d.taxId, '—') }, { text: '聯絡電話', head: true }, { text: or(d.phone) }],
          [{ text: '電子郵件', head: true }, { text: or(d.email) }, { text: '申請日期', head: true }, { text: roc(d.applyDate) }],
          [{ text: '原進駐空間', head: true }, { text: or(d.space) }, { text: '退場日期', head: true }, { text: roc(d.exitDate) }]
        ] },
        { type: 'h', text: '二、保證金計算' },
        { type: 'table', widths: [22, 54, 24], rows: rows },
        { type: 'p', text: '應退金額合計：新臺幣 ' + money(c.refund) + ' 元整。', bold: true },
        { type: 'h', text: '三、退還前檢核' },
        { type: 'table', widths: [50, 50], rows: checkRows(DEPOSIT_CHECK, d.checks, 2) },
        { type: 'h', text: '四、受款帳戶' },
        { type: 'table', widths: [22, 28, 22, 28], rows: [
          [{ text: '銀行／分行', head: true }, { text: or(d.bankName, '　') }, { text: '戶名', head: true }, { text: or(d.acctName, '　') }],
          [{ text: '帳號', head: true }, { text: or(d.acctNo, '　'), span: 3 }]
        ] },
        d.note ? { type: 'h', text: '五、備註' } : null,
        d.note ? { type: 'pre', text: d.note } : null,
        { type: 'spacer' },
        { type: 'table', widths: [25, 25, 25, 25], rows: [
          [{ text: '申請人簽章', head: true, align: 'center' }, { text: '承辦人', head: true, align: 'center' },
           { text: '會計／出納', head: true, align: 'center' }, { text: '單位主管', head: true, align: 'center' }],
          [{ text: '\n\n' }, { text: '\n\n' }, { text: '\n\n' }, { text: '\n\n' }]
        ] }
      ];
    }
  });

  /* 4. 進駐證明書 ------------------------------------------------ */
  TYPES.push({
    id: 'certificate',
    name: '進駐證明書',
    badge: '可用印',
    desc: '證明團隊進駐事實，供投標、申請補助或銀行開戶使用。',
    fields: [
      { k: 'docNo', label: '證明書字號', type: 'text', placeholder: '例：新社創字第115001號' },
      { k: 'issueDate', label: '開立日期', type: 'date', required: true },
      { k: 'startDate', label: '進駐起日', type: 'date', required: true },
      { k: 'endDate', label: '進駐迄日', type: 'date' },
      { k: 'space', label: '進駐空間', type: 'text' },
      { k: 'purpose', label: '用途', type: 'text', placeholder: '例：供申請政府補助計畫使用' },
      { k: 'extra', label: '補充說明', type: 'textarea', span: true }
    ],
    blocks: function (d, cfg) {
      return [
        { type: 'title', text: '進　駐　證　明　書' },
        { type: 'sub', text: d.docNo ? d.docNo : '' },
        { type: 'spacer' },
        { type: 'p', indent: 480, text:
          '茲證明「' + or(d.teamName) + '」' + (d.taxId ? '（統一編號：' + d.taxId + '）' : '') +
          '　負責人 ' + or(d.owner) + '，自中華民國 ' + roc(d.startDate) +
          (d.endDate ? ' 起至 ' + roc(d.endDate) + ' 止' : ' 起') +
          '，進駐於本單位所管理之 ' + or(cfg.orgName, '新竹社會創新基地') +
          (d.space ? '（' + d.space + '）' : '') + '，確為本基地進駐團隊，特此證明。' },
        d.purpose ? { type: 'p', indent: 480, text: '本證明書用途：' + d.purpose + '，不得作為其他用途使用。' } : null,
        d.extra ? { type: 'pre', text: d.extra } : null,
        { type: 'spacer' },
        { type: 'table', widths: [22, 78], rows: [
          [{ text: '進駐團隊', head: true }, { text: or(d.teamName) }],
          [{ text: '負責人', head: true }, { text: or(d.owner) }],
          [{ text: '進駐期間', head: true }, { text: roc(d.startDate) + (d.endDate ? ' 至 ' + roc(d.endDate) : ' 起') }],
          [{ text: '進駐空間', head: true }, { text: or(d.space, '—') }]
        ] },
        { type: 'spacer' },
        { type: 'p', align: 'right', text: or(cfg.orgName, '新竹社會創新基地') },
        { type: 'p', align: 'right', text: '代表人：' + or(cfg.orgRep, '　　　　　') + '　（蓋章）' },
        orgLine(cfg) ? { type: 'p', align: 'right', text: orgLine(cfg) } : null,
        { type: 'spacer', after: 120 },
        { type: 'p', align: 'center', text: '中華民國　' + or(rocYear(d.issueDate), '　　') + '　年　' +
          (d.issueDate ? Number(d.issueDate.slice(5, 7)) : '　　') + '　月　' +
          (d.issueDate ? Number(d.issueDate.slice(8, 10)) : '　　') + '　日' }
      ];
    }
  });

  /* 5. 退場點交確認單 -------------------------------------------- */
  TYPES.push({
    id: 'exit',
    name: '退場點交確認單',
    badge: '退場必填',
    desc: '退場點交項目勾選、設備損壞與費用結清紀錄，保證金退還前使用。',
    fields: [
      { k: 'docNo', label: '案號', type: 'text' },
      { k: 'exitDate', label: '退場日期', type: 'date', required: true },
      { k: 'space', label: '原進駐空間', type: 'text' },
      { k: 'keyCount', label: '繳回鑰匙／門禁卡數量', type: 'text', placeholder: '例：鑰匙 2 支、門禁卡 3 張' },
      { k: 'items', label: '點交項目', type: 'checks', options: EXIT_ITEMS, span: true },
      { k: 'damage', label: '設備損壞或待處理事項', type: 'textarea', rows: 4, span: true },
      { k: 'feeNote', label: '費用結清情形', type: 'textarea', rows: 3, span: true,
        placeholder: '例：115年10月前使用費已結清，水電分攤費已繳。' },
      { k: 'handoverBy', label: '團隊點交人', type: 'text' },
      { k: 'receiveBy', label: '基地接收人', type: 'text' },
      { k: 'note', label: '備註', type: 'textarea', span: true }
    ],
    blocks: function (d, cfg) {
      return [
        { type: 'title', text: '進駐空間退場點交確認單' },
        { type: 'sub', text: (cfg.orgName || '新竹社會創新基地') + (d.docNo ? '　案號：' + d.docNo : '') },
        { type: 'table', widths: [22, 28, 22, 28], rows: [
          [{ text: '團隊名稱', head: true }, { text: or(d.teamName) }, { text: '負責人', head: true }, { text: or(d.owner) }],
          [{ text: '原進駐空間', head: true }, { text: or(d.space) }, { text: '退場日期', head: true }, { text: roc(d.exitDate) }],
          [{ text: '繳回鑰匙／門禁卡', head: true }, { text: or(d.keyCount, '—'), span: 3 }]
        ] },
        { type: 'h', text: '一、點交項目' },
        { type: 'table', widths: [50, 50], rows: checkRows(EXIT_ITEMS, d.items, 2) },
        { type: 'h', text: '二、設備損壞或待處理事項' },
        { type: 'pre', text: or(d.damage, '無') },
        { type: 'h', text: '三、費用結清情形' },
        { type: 'pre', text: or(d.feeNote, '已全數結清') },
        d.note ? { type: 'h', text: '四、備註' } : null,
        d.note ? { type: 'pre', text: d.note } : null,
        { type: 'spacer' },
        { type: 'p', indent: 480, text: '以上點交事項經雙方確認無誤，團隊於本單據簽署後完成退場程序，保證金退還另依退還申請單辦理。' },
        { type: 'spacer' },
        { type: 'table', widths: [50, 50], borderless: true, rows: [[
          { text: '團隊點交人：' + or(d.handoverBy, '　　　　　') + '\n\n簽章：＿＿＿＿＿＿＿＿\n\n日期：' + roc(d.exitDate) },
          { text: '基地接收人：' + or(d.receiveBy, '　　　　　') + '\n\n簽章：＿＿＿＿＿＿＿＿\n\n日期：' + roc(d.exitDate) }
        ]] }
      ];
    }
  });

  /* 6. 課程學習單 ------------------------------------------------ */
  TYPES.push({
    id: 'worksheet',
    name: '課程學習單',
    badge: '課程作業',
    desc: 'IP 產品市場分析與商品化等課程用學習單，可列印或線上填寫後匯出。',
    noTeam: true,
    fields: [
      { k: 'courseName', label: '課程名稱', type: 'text', required: true, defaultValue: 'IP產品市場分析與商品化' },
      { k: 'unit', label: '單元／週次', type: 'text', placeholder: '例：第 3 週　IP 授權與通路' },
      { k: 'topic', label: '學習單主題', type: 'text', required: true },
      { k: 'studentName', label: '姓名', type: 'text' },
      { k: 'studentId', label: '學號／班級', type: 'text' },
      { k: 'dueDate', label: '繳交期限', type: 'date' },
      { k: 'q1', label: '一、題目與作答', type: 'textarea', rows: 7, span: true },
      { k: 'q2', label: '二、題目與作答', type: 'textarea', rows: 7, span: true },
      { k: 'q3', label: '三、題目與作答', type: 'textarea', rows: 7, span: true },
      { k: 'q4', label: '四、心得與反思', type: 'textarea', rows: 6, span: true },
      { k: 'ref', label: '參考資料', type: 'textarea', rows: 3, span: true }
    ],
    blocks: function (d, cfg) {
      var out = [
        { type: 'title', text: or(d.courseName, '課程') + '　學習單' },
        { type: 'sub', text: or(d.topic, '') },
        { type: 'table', widths: [18, 32, 18, 32], rows: [
          [{ text: '單元／週次', head: true }, { text: or(d.unit, '—') }, { text: '繳交期限', head: true }, { text: roc(d.dueDate) }],
          [{ text: '姓名', head: true }, { text: or(d.studentName) }, { text: '學號／班級', head: true }, { text: or(d.studentId) }]
        ] }
      ];
      var qs = [
        ['一、' + or(d.topic, '題目') + '（分析與說明）', d.q1],
        ['二、市場與通路分析', d.q2],
        ['三、商品化規劃', d.q3],
        ['四、心得與反思', d.q4]
      ];
      for (var i = 0; i < qs.length; i++) {
        out.push({ type: 'h', text: qs[i][0] });
        out.push({ type: 'pre', text: or(qs[i][1], '　\n　\n　') });
      }
      if (d.ref) { out.push({ type: 'h', text: '參考資料' }); out.push({ type: 'pre', text: d.ref }); }
      return out;
    }
  });

  /* ---------------- 對外 ---------------- */
  function byId(id) {
    for (var i = 0; i < TYPES.length; i++) if (TYPES[i].id === id) return TYPES[i];
    return null;
  }

  /* 從團隊資料帶入文件欄位 */
  function prefill(type, team, cfg) {
    var d = {};
    var i, f;
    for (i = 0; i < type.fields.length; i++) {
      f = type.fields[i];
      if (f.defaultValue != null) d[f.k] = f.defaultValue;
      if (f.fromConfig && cfg && cfg[f.fromConfig]) d[f.k] = cfg[f.fromConfig];
      if (f.type === 'checks') d[f.k] = [];
    }
    if (team) {
      d.teamId = team.id;
      d.teamName = team.name;
      d.teamType = team.type;
      d.taxId = team.taxId;
      d.owner = team.owner;
      d.contact = team.contact;
      d.phone = team.phone;
      d.email = team.email;
      d.addr = team.addr;
      if ('space' in d || type.fields.some(function (x) { return x.k === 'space'; })) d.space = team.space || '';
      if (type.fields.some(function (x) { return x.k === 'fee'; })) d.fee = team.fee || '';
      if (type.fields.some(function (x) { return x.k === 'deposit'; }) && type.id !== 'renewal') d.deposit = team.deposit || '';
      if (type.id === 'deposit') d.depositAmount = team.deposit || '';
      if (type.fields.some(function (x) { return x.k === 'startDate'; })) d.startDate = team.startDate || '';
      if (type.fields.some(function (x) { return x.k === 'endDate'; })) d.endDate = team.endDate || '';
      if (type.id === 'renewal') {
        d.oldStart = team.startDate || '';
        d.oldEnd = team.endDate || '';
      }
      if (type.fields.some(function (x) { return x.k === 'members'; })) d.members = team.members || '';
    }
    var t = todayISO();
    ['signDate', 'applyDate', 'issueDate'].forEach(function (k) {
      if (type.fields.some(function (x) { return x.k === k; }) && !d[k]) d[k] = t;
    });
    if (type.id === 'contract' && !d.terms) d.terms = DEFAULT_TERMS;
    return d;
  }

  function fileName(type, d) {
    var who = d.teamName || d.studentName || '未命名';
    return (type.name + '_' + who + '_' + roc(todayISO(), 'slash').replace(/\//g, '')).replace(/[\\\/:*?"<>|]/g, '') + '.docx';
  }

  global.DocTemplates = {
    types: TYPES,
    byId: byId,
    prefill: prefill,
    fileName: fileName,
    defaultTerms: DEFAULT_TERMS,
    spaceOptions: SPACE_OPTIONS,
    util: { roc: roc, rocYear: rocYear, money: money, num: num, todayISO: todayISO, or: or, checkText: checkText, pad2: pad2 }
  };
})(window);
