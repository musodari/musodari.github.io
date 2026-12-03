/* 한밥 발주 프로그램 — 브라우저 안에서만 동작 */
(function () {
  'use strict';

  const hasDOM = typeof document !== 'undefined';
  const XLSX = typeof window !== 'undefined' ? window.XLSX : undefined;
  const V = typeof window !== 'undefined' ? window.HanbabVendor : undefined;
  const $ = (sel, root) => (root || document).querySelector(sel);
  const $$ = (sel, root) => Array.prototype.slice.call((root || document).querySelectorAll(sel));

  /* ───────────── 쇼핑몰 정의 ───────────── */
  const FIELD_ORDER = ['주문일', '구매자명', '구매자연락처', '수취인명', '수취인연락처1', '수취인연락처2',
    '상품명', '옵션정보', '수량', '결제금액', '배송비', '우편번호', '통합배송지', '배송메세지'];

  const MALLS = [
    {
      key: 'ss', label: '스마트스토어', code: '한밥스스', detect: /스마트\s*스토어/i, hint: '스마트스토어', headerRow: 2,
      cols: {
        '주문일': '결제일', '구매자명': '구매자명', '구매자연락처': '구매자연락처', '수취인명': '수취인명',
        '수취인연락처1': '수취인연락처1', '수취인연락처2': '수취인연락처2', '상품명': '상품명', '옵션정보': '옵션정보',
        '수량': '수량', '결제금액': '최종 상품별 총 주문금액', '배송비': '배송비 합계', '우편번호': '우편번호',
        '통합배송지': '통합배송지', '배송메세지': '배송메세지'
      }
    },
    {
      key: 'cp', label: '쿠팡', code: '한밥쿠팡', detect: /DeliveryList/i, hint: 'DeliveryList', headerRow: 1,
      cols: {
        '주문일': '주문일', '구매자명': '구매자', '구매자연락처': '구매자전화번호', '수취인명': '수취인이름',
        '수취인연락처1': '수취인전화번호', '수취인연락처2': '', '상품명': '등록상품명', '옵션정보': '등록옵션명',
        '수량': '구매수(수량)', '결제금액': '결제액', '배송비': '배송비', '우편번호': '우편번호',
        '통합배송지': '수취인 주소', '배송메세지': '배송메세지'
      }
    },
    {
      key: 'eleven', label: '11번가', code: '한밥십일', detect: /orderingConfirm/i, hint: 'orderingConfirm', headerRow: 2,
      cols: {
        '주문일': '결제일시', '구매자명': '구매자', '구매자연락처': '', '수취인명': '수취인',
        '수취인연락처1': '휴대폰번호', '수취인연락처2': '전화번호', '상품명': '상품명', '옵션정보': '옵션',
        '수량': '수량', '결제금액': '주문금액', '배송비': '고객결제배송비', '우편번호': '우편번호',
        '통합배송지': '주소', '배송메세지': '배송메시지'
      }
    },
    {
      key: 'auction', label: '옥션', code: '한밥옥션', detect: /GeneralDelivery/i, hint: 'GeneralDelivery', headerRow: 1,
      cols: {
        '주문일': '주문일자(결제확인전)', '구매자명': '구매자명', '구매자연락처': '구매자 휴대폰', '수취인명': '수령인명',
        '수취인연락처1': '수령인 휴대폰', '수취인연락처2': '수령인 전화번호', '상품명': '상품명', '옵션정보': '주문옵션',
        '수량': '수량', '결제금액': '판매금액', '배송비': '배송비 금액', '우편번호': '우편번호',
        '통합배송지': '주소', '배송메세지': '배송시 요구사항'
      }
    },
    {
      key: 'gmarket', label: '지마켓', code: '한밥지마', detect: /지마켓/, hint: '지마켓', headerRow: 1,
      cols: {
        '주문일': '주문일자(결제확인전)', '구매자명': '구매자명', '구매자연락처': '구매자 휴대폰', '수취인명': '수령인명',
        '수취인연락처1': '수령인 휴대폰', '수취인연락처2': '수령인 전화번호', '상품명': '상품명', '옵션정보': '주문옵션',
        '수량': '수량', '결제금액': '판매금액', '배송비': '배송비 금액', '우편번호': '우편번호',
        '통합배송지': '주소', '배송메세지': '배송시 요구사항'
      }
    },
    {
      key: 'ts', label: '톡스토어', code: '한밥톡스', detect: /톡/, hint: '톡', headerRow: 1,
      cols: {
        '주문일': '주문일', '구매자명': '', '구매자연락처': '', '수취인명': '수령인명',
        '수취인연락처1': '수령인연락처1', '수취인연락처2': '수령인연락처2', '상품명': '상품명', '옵션정보': '옵션',
        '수량': '수량', '결제금액': '옵션금액', '배송비': '배송비금액', '우편번호': '우편번호',
        '통합배송지': '배송지주소', '배송메세지': '배송메세지'
      }
    }
  ];
  const MALL_BY_KEY = {};
  MALLS.forEach(m => { MALL_BY_KEY[m.key] = m; });

  /* ───────────── 출력 열 정의 ───────────── */
  const DEFAULT_COLS = ['쇼핑몰', '발주일', '구매자명', '수취인명', '옵션정보', '수량',
    '수취인연락처1', '수취인연락처2', '우편번호', '통합배송지', '배송메세지'];

  const SUPPLIER_COLS = {
    '자연지락': ['쇼핑몰', '발주일', '옵션정보', '수량', '수취인명', '수취인연락처1', '우편번호', '통합배송지', '배송메세지'],
    '아침에떡': ['쇼핑몰', '발주일', '구매자명', '수취인명', '수취인연락처1', '수취인연락처2', '우편번호', '통합배송지', '배송메세지', '옵션정보', '수량'],
    '빛고을장터': ['쇼핑몰', '발주일', '옵션정보', '수량', '구매자명', '수취인명', '수취인연락처1', '수취인연락처2', '우편번호', '통합배송지', '배송메세지'],
    '구구수산유통': ['쇼핑몰', '발주일', '수취인명', '우편번호', '통합배송지', '수취인연락처1', '수취인연락처2',
      '사용안함1', '사용안함2', '사용안함3', '옵션정보', '배송메세지',
      '사용안함4', '사용안함5', '사용안함6', '사용안함7', '사용안함8', '수량'],
    '해남풍경': ['쇼핑몰', '발주일', '수취인명', '수취인연락처1', '받는분', '받는분연락처', '우편번호', '통합배송지',
      '해남풍경', '업체연락처', '업체명', '업체연락처2', '공란', '보내는 분 주소', '수량', '옵션정보', '배송메세지'],
    '늘찬': ['쇼핑몰', '발주일', '구매자명', '구매자연락처', '수취인명', '통합배송지', '우편번호',
      '수취인연락처1', '수취인연락처2', '옵션정보', '수량', '배송메세지'],
    '서정식품': ['쇼핑몰', '발주일', '구매자명', '수취인명', '옵션정보', '수량', '수취인연락처1', '수취인연락처2', '우편번호', '통합배송지', '배송메세지'],
    '지리산로컬마켓': ['쇼핑몰', '발주일', '구매자명', '수취인명', '옵션정보', '수량', '수취인연락처1', '수취인연락처2', '우편번호', '통합배송지', '배송메세지']
  };

  /* 구글시트 '한국인의밥상.주문자명단' A~K열 순서 (수량이 옵션정보 뒤 6번째) */
  const LIST_COLS = ['쇼핑몰', '발주일', '구매자명', '수취인명', '옵션정보', '수량',
    '수취인연락처1', '수취인연락처2', '우편번호', '통합배송지', '배송메세지'];

  const UNMATCHED = '미매칭';
  const LS = { overrides: 'hanbab.overrides.v1', colmap: 'hanbab.colmap.v1', suppliers: 'hanbab.suppliers.v1' };

  /* ───────────── 상태 ───────────── */
  const state = {
    suppliers: Object.assign({}, (typeof window !== 'undefined' && window.HANBAB_SUPPLIERS) || {}),
    supplierSource: '기본 내장 매핑',
    overrides: {},
    colmap: {},
    files: [],
    orders: [],
    selected: new Set(),
    headersByMall: {},
    seq: 1
  };

  function loadLS() {
    try {
      const ov = localStorage.getItem(LS.overrides);
      if (ov) state.overrides = JSON.parse(ov) || {};
      const cm = localStorage.getItem(LS.colmap);
      if (cm) state.colmap = JSON.parse(cm) || {};
      const sp = localStorage.getItem(LS.suppliers);
      if (sp) {
        const obj = JSON.parse(sp);
        if (obj && obj.map && Object.keys(obj.map).length) {
          state.suppliers = obj.map;
          state.supplierSource = '저장된 매핑 (' + (obj.at || '') + ')';
        }
      }
    } catch (e) { /* 저장소를 못 쓰면 기본값으로 */ }
    normalizeColmap();
  }
  function saveLS(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch (e) { /* ignore */ }
  }
  function normalizeColmap() {
    // 저장된 매핑이 일부만 있어도 기본값과 합쳐서 사용
    const out = {};
    MALLS.forEach(m => {
      const saved = state.colmap[m.key] || {};
      out[m.key] = {
        headerRow: Math.max(1, parseInt(saved.headerRow, 10) || m.headerRow),
        cols: Object.assign({}, m.cols, saved.cols || {})
      };
    });
    state.colmap = out;
  }
  function mallMap(key) {
    return state.colmap[key] || { headerRow: MALL_BY_KEY[key].headerRow, cols: MALL_BY_KEY[key].cols };
  }

  /* ───────────── 값 정리 ───────────── */
  const pad2 = n => (n < 10 ? '0' : '') + n;
  function todayMD() { const d = new Date(); return pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
  function yymmdd() { const d = new Date(); return String(d.getFullYear()).slice(2) + pad2(d.getMonth() + 1) + pad2(d.getDate()); }

  function str(v) {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return pad2(v.getMonth() + 1) + '-' + pad2(v.getDate());
    return String(v).trim();
  }
  function toMD(v) {
    if (v instanceof Date) return pad2(v.getMonth() + 1) + '-' + pad2(v.getDate());
    const t = str(v);
    if (!t) return '';
    let m = t.match(/(\d{4})\s*[-.\/년]\s*(\d{1,2})\s*[-.\/월]\s*(\d{1,2})/);
    if (m) return pad2(+m[2]) + '-' + pad2(+m[3]);
    m = t.match(/^(\d{4})(\d{2})(\d{2})/);
    if (m) return m[2] + '-' + m[3];
    m = t.match(/^(\d{2})[-.\/](\d{1,2})[-.\/](\d{1,2})/);
    if (m) return pad2(+m[2]) + '-' + pad2(+m[3]);
    return t;
  }
  function phone(v) {
    if (v === null || v === undefined || v === '') return '';
    let raw;
    if (typeof v === 'number') raw = String(Math.round(v));
    else raw = String(v).trim();
    if (!raw) return '';
    const digitsRaw = raw.replace(/[^0-9]/g, '');
    if (!digitsRaw) return raw;
    let digits = digitsRaw;
    if (digits.length >= 12 && digits.slice(0, 2) === '82') digits = '0' + digits.slice(2);
    else if (digits[0] !== '0') digits = '0' + digits;           // 엑셀이 앞 0을 지운 경우
    const hadSep = /[-\s]/.test(raw);
    if (hadSep && digitsRaw[0] === '0') return raw.replace(/\s+/g, ' '); // 이미 0으로 시작하면 원형 유지
    return digits;
  }
  function toNum(v) {
    if (v === null || v === undefined || v === '') return '';
    if (typeof v === 'number') return v;
    const n = Number(String(v).replace(/[,원\s]/g, ''));
    return isNaN(n) ? String(v).trim() : n;
  }
  function toQty(v) {
    if (v === null || v === undefined || v === '') return '';
    if (typeof v === 'number') return v;
    const n = Number(String(v).replace(/[,개\s]/g, ''));
    return isNaN(n) ? String(v).trim() : n;
  }
  function cleanOption(v) {
    return str(v).replace(/^선택하세요\s*\.?\s*[:：]\s*/, '').trim();
  }
  function normHeader(h) { return String(h === null || h === undefined ? '' : h).replace(/\s+/g, '').trim(); }

  /* ───────────── 엑셀 읽기 ───────────── */
  function isCFB(u8) {
    return u8 && u8.length > 8 && u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0 &&
      u8[4] === 0xA1 && u8[5] === 0xB1 && u8[6] === 0x1A && u8[7] === 0xE1;
  }
  function isZip(u8) { return u8 && u8.length > 4 && u8[0] === 0x50 && u8[1] === 0x4B; }

  function sheetRows(bytes) {
    const wb = XLSX.read(bytes, { type: 'array', cellDates: true });
    const name = wb.SheetNames[0];
    const ws = wb.Sheets[name];
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: false });
  }

  function parseRows(rows, mall, map) {
    const cfg = map || mallMap(mall.key);
    const hr = Math.max(1, parseInt(cfg.headerRow, 10) || mall.headerRow);
    const headerRaw = (rows[hr - 1] || []).map(v => str(v));
    const header = headerRaw.map(normHeader);
    const idx = {};
    const missing = [];
    FIELD_ORDER.forEach(f => {
      const colName = cfg.cols[f];
      if (!colName) { idx[f] = -1; return; }
      let i = header.indexOf(normHeader(colName));
      if (i < 0) { idx[f] = -1; missing.push(f + '→' + colName); }
      else idx[f] = i;
    });
    const orders = [];
    for (let r = hr; r < rows.length; r++) {
      const row = rows[r] || [];
      const get = f => (idx[f] >= 0 ? row[idx[f]] : '');
      const product = str(get('상품명'));
      const receiver = str(get('수취인명'));
      if (!product && !receiver) continue;
      orders.push({
        쇼핑몰: mall.code,
        발주일: todayMD(),
        주문일: toMD(get('주문일')),
        구매자명: str(get('구매자명')),
        구매자연락처: phone(get('구매자연락처')),
        수취인명: receiver,
        수취인연락처1: phone(get('수취인연락처1')),
        수취인연락처2: phone(get('수취인연락처2')),
        상품명: product,
        옵션정보: cleanOption(get('옵션정보')),
        수량: toQty(get('수량')),
        결제금액: toNum(get('결제금액')),
        배송비: toNum(get('배송비')),
        우편번호: str(get('우편번호')),
        통합배송지: str(get('통합배송지')),
        배송메세지: str(get('배송메세지'))
      });
    }
    return { orders, header, headerRaw, headerRow: hr, missing };
  }

  function detectMall(filename) {
    const name = String(filename || '');
    const lower = name.toLowerCase();
    if (/\.xls$/.test(lower) && !/\.xlsx$/.test(lower)) { /* 구형 엑셀도 허용 */ }
    for (let i = 0; i < MALLS.length; i++) {
      if (MALLS[i].detect.test(name)) return MALLS[i].key;
    }
    return '';
  }

  /* ───────────── 발주사 묶기 ───────────── */
  function supplierOf(product) {
    return state.overrides[product] || state.suppliers[product] || UNMATCHED;
  }
  function groupOrders(orders) {
    const map = new Map();
    (orders || []).forEach(o => {
      const sup = supplierOf(o['상품명']);
      if (!map.has(sup)) map.set(sup, []);
      map.get(sup).push(o);
    });
    map.forEach(arr => arr.sort((a, b) =>
      String(a['옵션정보']).localeCompare(String(b['옵션정보']), 'ko') ||
      String(a['수취인명']).localeCompare(String(b['수취인명']), 'ko')));
    const names = Array.from(map.keys()).sort((a, b) => {
      if (a === UNMATCHED) return 1;
      if (b === UNMATCHED) return -1;
      return a.localeCompare(b, 'ko');
    });
    const out = new Map();
    names.forEach(n => out.set(n, map.get(n)));
    return out;
  }
  function supplierCols(name) { return SUPPLIER_COLS[name] || DEFAULT_COLS; }

  /* ───────────── 출력 만들기 ───────────── */
  const cleanCell = v => String(v === null || v === undefined ? '' : v).replace(/[\t\r\n]+/g, ' ').trim();

  function toTSV(cols, arr, withHeader) {
    const lines = [];
    if (withHeader) lines.push(cols.join('\t'));
    arr.forEach(o => lines.push(cols.map(c => cleanCell(o[c])).join('\t')));
    return lines.join('\n');
  }

  function toText(sup, arr) {
    const lines = ['■ ' + sup + ' | ' + arr.length + '건 (' + todayMD() + ' 발주)', ''];
    arr.forEach((o, i) => {
      const name = o['수취인명'] || '수취인 미기재';
      const tel = [o['수취인연락처1'], o['수취인연락처2']].filter(Boolean).join(' / ');
      lines.push((i + 1) + '. ' + name + (tel ? ' ' + tel : ''));
      lines.push('   (' + (o['우편번호'] || '') + ') ' + (o['통합배송지'] || ''));
      const opt = [o['옵션정보'], o['수량'] ? o['수량'] + '개' : ''].filter(Boolean).join(' · ');
      if (opt) lines.push('   ' + opt);
      if (o['배송메세지']) lines.push('   ※ ' + o['배송메세지']);
      lines.push('');
    });
    lines.push('합계 ' + arr.length + '건');
    return lines.join('\n');
  }

  function visualWidth(v) {
    const t = String(v === null || v === undefined ? '' : v);
    let w = 0;
    for (let i = 0; i < t.length; i++) w += t.charCodeAt(i) > 127 ? 1.9 : 1;
    return w;
  }
  function buildSheet(cols, arr) {
    const aoa = [cols.slice()];
    arr.forEach(o => aoa.push(cols.map(c => (o[c] === undefined ? '' : o[c]))));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = cols.map(c => {
      let w = visualWidth(c) + 3;
      arr.forEach(o => { w = Math.max(w, visualWidth(o[c]) + 3); });
      return { wch: Math.max(8, Math.min(48, Math.round(w))) };
    });
    return ws;
  }
  function safeSheetName(name, used) {
    let base = String(name || '시트').replace(/[\\\/\?\*\[\]:]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 31) || '시트';
    let n = base, i = 2;
    while (used.has(n)) { const suf = '(' + i + ')'; n = base.slice(0, 31 - suf.length) + suf; i++; }
    used.add(n);
    return n;
  }
  function saveWorkbook(wb, filename) {
    const out = XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true });
    const blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    toast('⬇ ' + filename + ' 저장했습니다');
  }
  function buildWorkbook(groups, mode) {
    const wb = XLSX.utils.book_new();
    const used = new Set();
    groups.forEach((arr, sup) => {
      const cols = mode === 'list' ? LIST_COLS : supplierCols(sup);
      const sheet = buildSheet(cols, arr);
      XLSX.utils.book_append_sheet(wb, sheet, safeSheetName(sup, used));
    });
    return wb;
  }

  /* ═════════════ 이하 UI ═════════════ */
  function init() {
    loadLS();
    renderSupCount();
    renderColSettings();
    bind();
    if (state.suppliers && Object.keys(state.suppliers).length) {
      setText($('#supStatus'), state.supplierSource + ' · 상품 ' + Object.keys(state.suppliers).length + '개');
    }
  }

  function toast(msg) {
    const el = $('#toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => el.classList.remove('show'), 2400);
  }
  function setText(el, s) { if (el) el.textContent = s; }
  function esc(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  /* ── 비밀번호 해제 진행 표시 ── */
  function busy(text) {
    let el = $('#busy');
    if (!el) {
      el = document.createElement('div');
      el.id = 'busy';
      el.style.cssText = 'position:fixed;inset:0;background:rgba(31,42,36,.35);display:flex;align-items:center;justify-content:center;z-index:100;backdrop-filter:blur(1px)';
      el.innerHTML = '<div style="background:#fff;border-radius:16px;padding:22px 30px;font-weight:700;font-size:1.05rem;box-shadow:0 10px 30px rgba(0,0,0,.18);display:flex;gap:12px;align-items:center"><span class="spin" style="width:20px;height:20px;border-width:3px"></span><span id="busyText"></span></div>';
      document.body.appendChild(el);
    }
    $('#busyText', el).textContent = text || '처리 중…';
    el.style.display = 'flex';
  }
  function busyOff() { const el = $('#busy'); if (el) el.style.display = 'none'; }
  const sleep = ms => new Promise(r => setTimeout(r, ms));

  /* ── 파일 처리 ── */
  async function addFiles(fileList) {
    const files = Array.prototype.slice.call(fileList || []);
    for (const f of files) {
      const entry = {
        id: state.seq++, file: f, name: f.name,
        mallKey: detectMall(f.name) || MALLS[0].key,
        detected: !!detectMall(f.name),
        status: 'wait', message: '대기 중', orders: [], headers: [], missing: []
      };
      state.files.push(entry);
      renderFiles();
      await processEntry(entry);
    }
    recompute();
  }

  async function processEntry(entry, opts) {
    const password = ($('#pw') && $('#pw').value) || '';
    entry.status = 'reading';
    entry.message = '읽는 중…';
    entry.orders = [];
    entry.missing = [];
    renderFiles();
    try {
      let bytes = new Uint8Array(await entry.file.arrayBuffer());
      let rows = null;
      if (isCFB(bytes)) {
        try { rows = sheetRows(bytes); } catch (e0) { rows = null; } // 암호 없는 구형 .xls
        if (!rows) {
          if (!password) {
            entry.status = 'locked';
            entry.message = '비밀번호 필요';
            renderFiles();
            return;
          }
          busy('🔓 엑셀 암호를 푸는 중… (수 초 걸립니다)');
          await sleep(60);
          const t0 = (typeof performance !== 'undefined' ? performance.now() : Date.now());
          try {
            const office = V.OfficeFile(bytes);
            const enc = typeof office.isEncrypted === 'function' ? office.isEncrypted() : true;
            if (enc) {
              office.loadKey({ password: password, verifyPassword: true });
              const dec = office.decrypt();
              bytes = dec instanceof Uint8Array ? dec : new Uint8Array(dec);
            }
            rows = sheetRows(bytes);
          } catch (e) {
            const nm = (e && e.name) || '';
            const msg = (e && e.message) || '';
            if (/InvalidKey|Key verification|password|비밀번호/i.test(nm + ' ' + msg)) {
              entry.status = 'wrongpw';
              entry.message = '비밀번호가 맞지 않습니다';
              renderFiles(); busyOff();
              return;
            }
            throw e;
          }
          entry.decMs = Math.round((typeof performance !== 'undefined' ? performance.now() : Date.now()) - t0);
        }
      } else if (isZip(bytes)) {
        rows = sheetRows(bytes);
      } else {
        throw new Error('엑셀 파일이 아닙니다 (.xlsx / .xls)')
      }
      const mall = MALL_BY_KEY[entry.mallKey];
      const parsed = parseRows(rows, mall);
      entry.orders = parsed.orders;
      entry.headers = parsed.headerRaw.filter(Boolean);
      entry.missing = parsed.missing;
      entry.headerRow = parsed.headerRow;
      state.headersByMall[entry.mallKey] = parsed.headerRaw.filter(Boolean);
      if (!parsed.orders.length) {
        entry.status = 'warn';
        entry.message = '주문 0건 (머리글 행·열 이름 확인)';
      } else {
        entry.status = 'ok';
        entry.message = parsed.orders.length + '건' + (entry.decMs ? ' · 암호 해제 ' + (entry.decMs / 1000).toFixed(1) + '초' : '');
      }
    } catch (err) {
      entry.status = 'error';
      entry.message = '읽기 실패: ' + ((err && err.message) || err);
    } finally {
      busyOff();
      renderFiles();
      renderColSettings();
    }
    if (opts && opts.quiet) return;
  }

  function renderFiles() {
    const box = $('#fileList');
    if (!box) return;
    if (!state.files.length) { box.innerHTML = ''; return; }
    box.innerHTML = state.files.map(f => {
      const st = {
        wait: ['wait', '대기'], reading: ['wait', '읽는 중'],
        ok: ['ok', ''], locked: ['warn', ''], wrongpw: ['err', ''], warn: ['warn', ''], error: ['err', '']
      }[f.status] || ['wait', ''];
      const statusHtml = f.status === 'reading'
        ? '<span class="status wait"><span class="spin"></span> 읽는 중</span>'
        : '<span class="status ' + st[0] + '">' + esc(f.message) + '</span>';
      return '<div class="file-row" data-id="' + f.id + '">' +
        '<div class="file-name">📄 ' + esc(f.name) + '</div>' +
        statusHtml +
        '<select class="mall-sel" aria-label="쇼핑몰 선택">' +
        MALLS.map(m => '<option value="' + m.key + '"' + (m.key === f.mallKey ? ' selected' : '') + '>' + esc(m.label) + '</option>').join('') +
        '</select>' +
        (f.status === 'locked' || f.status === 'wrongpw'
          ? '<button type="button" class="btn small" data-act="unlock">비밀번호로 열기</button>' : '') +
        '<button type="button" class="x-btn" data-act="remove" title="파일 빼기">✕</button>' +
        '</div>';
    }).join('');
  }

  function recompute() {
    state.orders = [];
    state.files.forEach(f => { if (f.status === 'ok' && f.orders) state.orders = state.orders.concat(f.orders); });
    const groups = groupOrders(state.orders);
    // 사용자가 선택을 직접 건드리기 전까지는 항상 전체 선택
    if (!state.selectedTouched) {
      state.selected.clear();
      groups.forEach((v, k) => state.selected.add(k));
    }
    // 사라진 발주사 정리
    const names = new Set(groups.keys());
    Array.from(state.selected).forEach(k => { if (!names.has(k)) state.selected.delete(k); });
    renderResults(groups);
  }

  function renderResults(groups) {
    const sec = $('#step2');
    if (!sec) return;
    if (!state.orders.length) {
      sec.hidden = true;
      return;
    }
    sec.hidden = false;
    const total = state.orders.length;
    const supCount = groups.size - (groups.has(UNMATCHED) ? 1 : 0);
    const unmatchedOrders = (groups.get(UNMATCHED) || []).length;
    $('#stats').innerHTML =
      '<div class="stat"><b>' + total + '</b><span>총 주문</span></div>' +
      '<div class="stat"><b>' + supCount + '</b><span>발주사</span></div>' +
      '<div class="stat"><b style="color:' + (unmatchedOrders ? 'var(--red)' : 'var(--green-d)') + '">' + unmatchedOrders + '</b><span>미매칭</span></div>' +
      '<div class="stat"><b>' + state.files.filter(f => f.status === 'ok').length + '</b><span>읽은 파일</span></div>';

    const unm = $('#unmatched');
    if (unmatchedOrders) {
      unm.hidden = false;
      unm.innerHTML = '<h4>⚠ 미매칭 상품 ' + unmatchedOrders + '건 — 아래 <b>미매칭</b> 카드에서 발주사를 지정하면 바로 정리됩니다.</h4>';
    } else { unm.hidden = true; unm.innerHTML = ''; }

    renderCards(groups);
    updateSelectionUI(groups);
  }

  function renderCards(groups) {
    const box = $('#cards');
    if (!box) return;
    box.innerHTML = Array.from(groups.entries()).map(([sup, arr]) => {
      const isUn = sup === UNMATCHED;
      const cols = supplierCols(sup);
      const head = '<div class="sup-head">' +
        '<input type="checkbox" class="pick" ' + (state.selected.has(sup) ? 'checked' : '') + ' aria-label="' + esc(sup) + ' 선택">' +
        '<h3>' + esc(sup) + '</h3><span class="badge">' + arr.length + '건</span>' +
        '<span class="sp"></span>' +
        '<button type="button" class="btn ghost small" data-act="preview">내용 보기</button>' +
        '</div>';
      const actions = '<div class="actions">' +
        '<button type="button" class="btn copy" data-act="tsv-order">📋 발주서 표 복사</button>' +
        '<button type="button" class="btn copy" data-act="tsv-list">📋 명단 표 복사</button>' +
        '<button type="button" class="btn copy" data-act="text">💬 카톡·문자 복사</button>' +
        '<button type="button" class="btn ghost" data-act="xlsx-order">⬇ 발주서 엑셀</button>' +
        '<button type="button" class="btn ghost" data-act="xlsx-list">⬇ 명단 엑셀</button>' +
        '</div>';
      let extra = '';
      if (isUn) {
        const byProduct = new Map();
        arr.forEach(o => byProduct.set(o['상품명'], (byProduct.get(o['상품명']) || 0) + 1));
        const rows = Array.from(byProduct.entries()).map(([p, c]) =>
          '<div class="um-row"><span class="um-name">' + esc(p) + ' <span class="muted small">(' + c + '건)</span></span>' +
          '<input type="text" class="um-input" list="supList" placeholder="발주사 이름" aria-label="' + esc(p) + ' 발주사">' +
          '<button type="button" class="btn small" data-act="assign" data-product="' + esc(p) + '">지정</button></div>'
        ).join('');
        extra = '<datalist id="supList">' + Object.keys(state.suppliers).sort((a, b) => a.localeCompare(b, 'ko'))
          .map(s => '<option value="' + esc(s) + '">').join('') + '</datalist>' +
          '<div class="unmatched" style="margin:10px 0 12px"><h4>발주사를 지정해 주세요</h4>' + rows + '</div>';
      }
      const preview = '<div class="preview" hidden>' + previewTable(cols, arr) + '</div>';
      return '<article class="sup-card' + (state.selected.has(sup) ? ' sel' : '') + '" data-sup="' + esc(sup) + '">' +
        head + '<div class="sup-body">' + extra + actions + preview + '</div></article>';
    }).join('');
    $('#noOrders').hidden = groups.size > 0;
  }

  function previewTable(cols, arr) {
    const max = 60;
    const head = '<tr>' + cols.map(c => '<th>' + esc(c) + '</th>').join('') + '</tr>';
    const body = arr.slice(0, max).map(o => '<tr>' + cols.map(c => {
      const v = o[c];
      const numeric = typeof v === 'number';
      return '<td' + (numeric ? ' class="num-cell"' : '') + '>' + esc(v) + '</td>';
    }).join('') + '</tr>').join('');
    const more = arr.length > max ? '<tr><td colspan="' + cols.length + '">… 외 ' + (arr.length - max) + '건</td></tr>' : '';
    return '<table>' + head + body + more + '</table>';
  }

  function updateSelectionUI(groups) {
    const total = groups ? groups.size : 0;
    const n = state.selected.size;
    const all = $('#selAll');
    if (all) { all.checked = total > 0 && n === total; all.indeterminate = n > 0 && n < total; }
    const label = k => (n === total ? '전체 ' : '선택 ' + n + '곳 ');
    const b1 = $('#btnAllOrder'), b2 = $('#btnAllList'), b3 = $('#btnAllText');
    if (b1) b1.textContent = label() + '발주서 엑셀';
    if (b2) b2.textContent = label() + '주문자명단 엑셀';
    if (b3) b3.textContent = label() + '카톡 텍스트 복사';
  }

  function selectedGroups(groups) {
    const out = new Map();
    groups.forEach((arr, sup) => { if (state.selected.has(sup)) out.set(sup, arr); });
    return out.size ? out : groups;
  }

  /* ── 복사 ── */
  async function copyText(text, label) {
    let ok = false;
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        ok = true;
      }
    } catch (e) { ok = false; }
    if (!ok) {
      try {
        const ta = document.createElement('textarea');
        ta.value = text;
        ta.style.cssText = 'position:fixed;top:-1000px;left:-1000px;opacity:0';
        document.body.appendChild(ta);
        ta.select();
        ok = document.execCommand('copy');
        ta.remove();
      } catch (e) { ok = false; }
    }
    toast(ok ? '✅ ' + label + ' 복사했습니다' : '복사하지 못했습니다. 표를 길게 눌러 직접 복사해 주세요.');
  }

  /* ── 이벤트 ── */
  function bind() {
    const drop = $('#drop'), input = $('#fileInput');
    if (!drop) return;
    drop.addEventListener('click', e => { if (e.target.closest('button')) return; input.click(); });
    drop.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
    $('#btnPick').addEventListener('click', e => { e.stopPropagation(); input.click(); });
    input.addEventListener('change', () => { addFiles(input.files); input.value = ''; });
    ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', e => {
      if (e.dataTransfer && e.dataTransfer.files.length) addFiles(e.dataTransfer.files);
    });
    // 페이지 어디로든 끌어다 놓아도 받기
    window.addEventListener('dragover', e => e.preventDefault());
    window.addEventListener('drop', e => {
      if (e.dataTransfer && e.dataTransfer.files.length && !e.target.closest('#drop')) {
        e.preventDefault(); addFiles(e.dataTransfer.files);
      }
    });

    $('#fileList').addEventListener('click', async e => {
      const row = e.target.closest('.file-row'); if (!row) return;
      const entry = state.files.find(f => f.id === +row.dataset.id);
      if (!entry) return;
      if (e.target.closest('[data-act="remove"]')) {
        state.files = state.files.filter(f => f !== entry);
        renderFiles(); recompute();
      }
      if (e.target.closest('[data-act="unlock"]')) {
        await processEntry(entry);
        recompute();
      }
    });
    $('#fileList').addEventListener('change', async e => {
      const sel = e.target.closest('.mall-sel'); if (!sel) return;
      const row = e.target.closest('.file-row');
      const entry = state.files.find(f => f.id === +row.dataset.id);
      if (!entry) return;
      entry.mallKey = sel.value;
      entry.detected = false;
      await processEntry(entry);
      recompute();
    });

    $('#selAll').addEventListener('change', e => {
      state.selectedTouched = true;
      const groups = groupOrders(state.orders);
      if (e.target.checked) groups.forEach((v, k) => state.selected.add(k));
      else state.selected.clear();
      renderCards(groups);
      updateSelectionUI(groups);
    });

    $('#cards').addEventListener('click', handleCardClick);
    $('#cards').addEventListener('change', e => {
      const pick = e.target.closest('.pick'); if (!pick) return;
      state.selectedTouched = true;
      const card = pick.closest('.sup-card');
      const sup = card.dataset.sup;
      if (pick.checked) state.selected.add(sup); else state.selected.delete(sup);
      card.classList.toggle('sel', pick.checked);
      updateSelectionUI(groupOrders(state.orders));
    });

    $('#btnAllOrder').addEventListener('click', () => exportSelected('order'));
    $('#btnAllList').addEventListener('click', () => exportSelected('list'));
    $('#btnAllText').addEventListener('click', () => {
      const g = selectedGroups(groupOrders(state.orders));
      const text = Array.from(g.entries()).map(([sup, arr]) => toText(sup, arr)).join('\n\n──────────\n\n');
      copyText(text, g.size + '곳 발주 텍스트');
    });
    $('#btnReread').addEventListener('click', async () => {
      busy('파일을 다시 읽는 중…');
      for (const f of state.files) { await processEntry(f, { quiet: true }); }
      busyOff(); recompute();
    });
    $('#supFile').addEventListener('change', async e => {
      const f = e.target.files[0]; e.target.value = '';
      if (f) await loadSupplierFile(f);
    });
    $('#btnSupReset').addEventListener('click', () => {
      state.suppliers = Object.assign({}, window.HANBAB_SUPPLIERS || {});
      state.supplierSource = '기본 내장 매핑';
      try { localStorage.removeItem(LS.suppliers); } catch (e) {}
      renderSupCount(); recompute();
      setText($('#supStatus'), '기본 내장 매핑으로 되돌렸습니다 · 상품 ' + Object.keys(state.suppliers).length + '개');
      toast('기본 매핑으로 되돌렸습니다');
    });
    $('#btnOverrideReset').addEventListener('click', () => {
      state.overrides = {};
      saveLS(LS.overrides, {});
      recompute();
      toast('임시 지정을 모두 지웠습니다');
    });
    $('#btnColResetAll').addEventListener('click', () => {
      state.colmap = {};
      try { localStorage.removeItem(LS.colmap); } catch (e) {}
      normalizeColmap();
      renderColSettings(); recompute();
      toast('모든 쇼핑몰을 기본값으로 되돌렸습니다');
    });

    $('#colSettings').addEventListener('click', async e => {
      const btn = e.target.closest('button[data-act]'); if (!btn) return;
      const box = btn.closest('.mallset');
      const key = box.dataset.mall;
      if (btn.dataset.act === 'save-map') {
        const hr = Math.max(1, parseInt($('[data-hr]', box).value, 10) || 1);
        const cols = {};
        FIELD_ORDER.forEach(f => { cols[f] = $('[data-field="' + f + '"]', box).value.trim(); });
        state.colmap[key] = { headerRow: hr, cols: cols };
        saveLS(LS.colmap, state.colmap);
        toast(MALL_BY_KEY[key].label + ' 열 설정을 저장했습니다');
        renderColSettings();
        busy('파일을 다시 읽는 중…');
        for (const f of state.files) { if (f.mallKey === key) await processEntry(f, { quiet: true }); }
        busyOff(); recompute();
      }
      if (btn.dataset.act === 'reset-map') {
        state.colmap[key] = { headerRow: MALL_BY_KEY[key].headerRow, cols: Object.assign({}, MALL_BY_KEY[key].cols) };
        saveLS(LS.colmap, state.colmap);
        renderColSettings();
        busy('파일을 다시 읽는 중…');
        for (const f of state.files) { if (f.mallKey === key) await processEntry(f, { quiet: true }); }
        busyOff(); recompute();
        toast(MALL_BY_KEY[key].label + ' 기본값으로 되돌렸습니다');
      }
    });
  }

  async function handleCardClick(e) {
    const btn = e.target.closest('button[data-act]');
    if (!btn) return;
    const card = btn.closest('.sup-card');
    if (!card) return;
    const sup = card.dataset.sup;
    const groups = groupOrders(state.orders);
    const arr = groups.get(sup);
    if (!arr) return;
    const act = btn.dataset.act;
    const withHeader = $('#tsvHeader') ? $('#tsvHeader').checked : false;

    if (act === 'preview') {
      const pv = $('.preview', card);
      pv.hidden = !pv.hidden;
      btn.textContent = pv.hidden ? '내용 보기' : '접기';
      return;
    }
    if (act === 'tsv-order') {
      await copyText(toTSV(supplierCols(sup), arr, withHeader), sup + ' 발주서 표(' + arr.length + '건)');
      return;
    }
    if (act === 'tsv-list') {
      await copyText(toTSV(LIST_COLS, arr, withHeader), sup + ' 주문자명단 표(' + arr.length + '건)');
      return;
    }
    if (act === 'text') {
      await copyText(toText(sup, arr), sup + ' 카톡 텍스트(' + arr.length + '건)');
      return;
    }
    if (act === 'xlsx-order' || act === 'xlsx-list') {
      const one = new Map([[sup, arr]]);
      const wb = buildWorkbook(one, act === 'xlsx-order' ? 'order' : 'list');
      const name = yymmdd() + (act === 'xlsx-order' ? '_발주서_' : '_주문자명단_') + sup + '.xlsx';
      saveWorkbook(wb, name);
      return;
    }
    if (act === 'assign') {
      const row = btn.closest('.um-row');
      const input = $('.um-input', row);
      const val = (input.value || '').trim();
      if (!val) { input.focus(); toast('발주사 이름을 적어 주세요'); return; }
      state.overrides[btn.dataset.product] = val;
      saveLS(LS.overrides, state.overrides);
      recompute();
      toast('"' + btn.dataset.product.slice(0, 18) + '…" → ' + val + ' 지정');
    }
  }

  function exportSelected(mode) {
    const g = selectedGroups(groupOrders(state.orders));
    if (!g.size) { toast('발주할 주문이 없습니다'); return; }
    const wb = buildWorkbook(g, mode);
    const suffix = g.size === 1 ? Array.from(g.keys())[0] : (state.selected.size && state.selected.size < groupOrders(state.orders).size ? '선택' + g.size + '곳' : '전체');
    const name = yymmdd() + (mode === 'order' ? '_발주서-한밥_' : '_주문자명단_') + suffix + '.xlsx';
    saveWorkbook(wb, name);
  }

  /* ── 설정 화면 ── */
  function renderSupCount() {
    const el = $('#supCount');
    if (el) el.textContent = Object.keys(state.suppliers).length + '개 상품';
  }

  async function loadSupplierFile(file) {
    try {
      busy('매핑표를 읽는 중…');
      let bytes = new Uint8Array(await file.arrayBuffer());
      if (isCFB(bytes) && V) {
        const pw = ($('#pw') && $('#pw').value) || '';
        const office = V.OfficeFile(bytes);
        if (office.isEncrypted()) {
          if (!pw) { busyOff(); toast('암호가 걸린 매핑표입니다. 비밀번호를 입력해 주세요'); return; }
          office.loadKey({ password: pw, verifyPassword: true });
          bytes = office.decrypt();
        }
      }
      const rows = sheetRows(bytes);
      let hIdx = rows.findIndex(r => r.some(c => normHeader(c) === '상품명'));
      if (hIdx < 0) hIdx = 0;
      const header = (rows[hIdx] || []).map(normHeader);
      const pi = header.indexOf('상품명');
      let si = header.indexOf('발주사');
      if (si < 0) si = header.length - 1;
      const map = {};
      for (let r = hIdx + 1; r < rows.length; r++) {
        const row = rows[r] || [];
        const p = str(row[pi]); const sup = str(row[si]);
        if (p && sup) map[p] = sup;
      }
      if (!Object.keys(map).length) { busyOff(); toast('상품명·발주사 열을 찾지 못했습니다'); return; }
      state.suppliers = map;
      state.supplierSource = file.name;
      saveLS(LS.suppliers, { map: map, at: new Date().toISOString().slice(0, 10), name: file.name });
      renderSupCount(); recompute();
      setText($('#supStatus'), file.name + ' · 상품 ' + Object.keys(map).length + '개로 갱신했습니다');
      toast('매핑표를 ' + Object.keys(map).length + '개 상품으로 갱신했습니다');
    } catch (err) {
      toast('매핑표를 읽지 못했습니다: ' + ((err && err.message) || err));
    } finally { busyOff(); }
  }

  function renderColSettings() {
    const box = $('#colSettings');
    if (!box) return;
    box.innerHTML = MALLS.map(m => {
      const cfg = mallMap(m.key);
      const headers = state.headersByMall[m.key] || [];
      const chips = headers.length
        ? '<div class="chips">' + headers.slice(0, 24).map(h => '<span class="chip">' + esc(h) + '</span>').join('') + '</div>'
        : '';
      const fields = FIELD_ORDER.map(f =>
        '<label>' + esc(f) + '<input data-field="' + esc(f) + '" value="' + esc(cfg.cols[f] || '') + '" placeholder="(사용 안 함)"></label>'
      ).join('');
      return '<div class="mallset" data-mall="' + m.key + '">' +
        '<h5>' + esc(m.label) + ' <span class="muted small">파일 이름에 "' + esc(m.hint) + '" 포함</span></h5>' +
        chips +
        '<div class="hr-row">머리글 행 <input type="number" min="1" value="' + cfg.headerRow + '" data-hr> <span class="muted small">엑셀에서 열 이름이 있는 줄 번호</span></div>' +
        '<div class="mapgrid">' + fields + '</div>' +
        '<div class="row"><button type="button" class="btn small" data-act="save-map">저장</button>' +
        '<button type="button" class="btn ghost small" data-act="reset-map">기본값</button></div>' +
        '</div>';
    }).join('');
  }

  /* ── 바깥에서 시험할 수 있게 노출 ── */
  if (typeof window !== 'undefined') {
    window.Hanbab = {
      MALLS, SUPPLIER_COLS, LIST_COLS, DEFAULT_COLS, parseRows, groupOrders, toTSV, toText,
      buildSheet, buildWorkbook, detectMall, phone, toMD, cleanOption, state, supplierOf, setSuppliers(map) {
        state.suppliers = Object.assign({}, map);
      }
    };
  }

  if (hasDOM) {
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
    else init();
  }
})();
