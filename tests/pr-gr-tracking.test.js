// ระบบ PR → สั่งซื้อ → รับของ (GR) — รันฟังก์ชันจริงของ Backend.gs บนชีตจำลองในหน่วยความจำ
// ครอบคลุม: ก่อนเปิดระบบทำงานแบบเดิม / เลข PR รันต่อเนื่อง / อนุมัติแล้วไม่เขียน Purchase History /
// รับของต้องเลือก PR / รับบางส่วน-รับเกิน / คืนรายการแล้วหักยอดรับกลับ / ปิดยอดค้าง / ยกเลิกทั้งใบ
const { backend, grabFn, grabVar, grabScalar, assert } = require('./_export-extract');

function makeSheet(rows) {
  const data = rows || [];
  return {
    rows: data,
    getLastRow: function() { return data.length; },
    getLastColumn: function() { return data.reduce(function(m, r) { return Math.max(m, r.length); }, 0); },
    appendRow: function(row) { data.push(row.slice()); },
    getDataRange: function() {
      return { getValues: function() { return data.map(function(r) { return r.slice(); }); } };
    },
    getRange: function(row, col, numRows, numCols) {
      return {
        getValues: function() {
          const out = [];
          for (let r = 0; r < (numRows || 1); r += 1) {
            const src = data[row - 1 + r] || [];
            const line = [];
            for (let c = 0; c < (numCols || 1); c += 1) line.push(src[col - 1 + c] === undefined ? '' : src[col - 1 + c]);
            out.push(line);
          }
          return out;
        },
        setValues: function(values) {
          for (let r = 0; r < (numRows || 1); r += 1) {
            data[row - 1 + r] = data[row - 1 + r] || [];
            for (let c = 0; c < (numCols || 1); c += 1) data[row - 1 + r][col - 1 + c] = values[r][c];
          }
        },
        setValue: function(v) { data[row - 1] = data[row - 1] || []; data[row - 1][col - 1] = v; }
      };
    }
  };
}

function makeBackend(stock) {
  const clock = { now: Date.parse('2026-10-07T03:00:00Z') }; // 10:00 เวลาไทย
  const sheets = {};
  const props = {};
  const phWrites = [];
  const requestLinks = [];
  const ADMIN_PERMS = { view: true, pr_create: true, pr_view_own: true, pr_view_all: true, pr_approve: true, manage_users: true };
  const users = {
    admin: { username: 'admin', role: 'admin', isActive: true, line: '', permissions: ADMIN_PERMS },
    tech: { username: 'tech', role: 'user', isActive: true, line: 'STAR', permissions: { view: true, pr_create: true, transact: true } }
  };
  const tokens = { 'tok-admin': 'admin', 'tok-tech': 'tech' };

  class FakeDate extends Date {
    constructor(...args) { if (args.length) super(...args); else super(clock.now); }
    static now() { return clock.now; }
    static [Symbol.hasInstance](v) { return Object.prototype.toString.call(v) === '[object Date]'; }
  }
  const p = function(n) { return ('0' + n).slice(-2); };
  const Utilities = {
    formatDate: function(date, tz, fmt) {
      const t = new Date(new Date(date).getTime() + 7 * 3600000);
      const y = String(t.getUTCFullYear()), mo = p(t.getUTCMonth() + 1), d = p(t.getUTCDate());
      const hh = p(t.getUTCHours()), mi = p(t.getUTCMinutes()), ss = p(t.getUTCSeconds());
      if (fmt === 'yyMM') return y.slice(2) + mo;
      if (fmt === 'yyyyMMdd-HHmmss') return y + mo + d + '-' + hh + mi + ss;
      return y + '-' + mo + '-' + d + ' ' + hh + ':' + mi + ':' + ss;
    }
  };
  function getSessionUser(payload) {
    const name = tokens[payload && payload.authToken];
    if (!name) throw new Error('กรุณาเข้าสู่ระบบ');
    return { user: { username: name } };
  }
  function requirePermission(payload, perm) {
    const u = users[getSessionUser(payload).user.username];
    if (!u.permissions[perm]) throw new Error('ไม่มีสิทธิ์ใช้งานฟังก์ชันนี้ (' + perm + ')');
    return u;
  }
  function requireAdminUser(payload) {
    const u = requirePermission(payload, 'manage_users');
    if (u.role !== 'admin') throw new Error('เฉพาะ Admin');
    return u;
  }
  const env = {
    SPARE_APP_CONFIG: { prHeaderSheetName: 'PRHeaders', prLinesSheetName: 'PRLines', prAuditSheetName: 'PRAudit', grLogSheetName: 'GRLog', itemAuditSheetName: 'ItemAudit' },
    SpreadsheetApp: { getActiveSpreadsheet: function() { return {}; } },
    getOrCreateSheet: function(ss, name) { sheets[name] = sheets[name] || makeSheet([]); return sheets[name]; },
    LockService: { getScriptLock: function() { return { waitLock: function() {}, releaseLock: function() {} }; } },
    PropertiesService: { getScriptProperties: function() { return { getProperty: function(k) { return props[k] || null; }, setProperty: function(k, v) { props[k] = v; } }; } },
    Utilities: Utilities,
    Logger: { log: function() {} },
    getSessionUser: getSessionUser,
    requirePermission: requirePermission,
    requireAdminUser: requireAdminUser,
    findUserByUsername: function(name) { return users[name] || null; },
    upsertPurchaseHistoryRecord: function(rec) { phWrites.push(rec); },
    // ชุด stub สำหรับ Auto-PR (อ่านสต็อกทุกไลน์ / สถิติการเบิก) — ค่าคงที่พอสำหรับทดสอบการสร้างใบ
    readAllStockItemsLean: function() { return (stock || []).map(function(it) { return Object.assign({}, it); }); },
    computeIssueUsageStats: function() { return {}; },
    getAllUsers: function() { return []; },
    getLogRows: function() { return []; },
    computeSuggestedOrderQty: function(it) { return Math.max(it.min * 2 - it.stock, 1); },
    findCrossLineStockMatches: function() { return []; },
    sanitizeDrivePathSegment: function(v) { return String(v || '').replace(/[^A-Za-z0-9]/g, ''); },
    partKeyOf: function(name, model) { return String(name || '').toLowerCase() + '|' + String(model || '').toLowerCase(); },
    // ผูกคำขอซื้อกับ PR — บันทึกการเรียกไว้ตรวจ (ตัวจริงเขียนชีท OrderRequests)
    markOrderRequestsConvertedToPr: function(token, ids, prId) { requestLinks.push({ ids: ids, pr_id: prId }); }
  };

  const fnNames = [
    'prStr', 'getPrSheetWithHeaders', 'getPrHeaderSheet', 'getPrLinesSheet', 'getPrAuditSheet', 'prIndexMap', 'appendPrAudit',
    'parseOrderRequestIdList', 'parsePrLinesInput', 'prUserCanAccessLine', 'prHeaderRowToCard', 'findPrHeaderRow', 'parsePrAttachmentsInput', 'createPRUnlocked', 'approvePRUnlocked', 'rejectPRUnlocked',
    'getPRForApproval', 'toBoolean', 'normalizeRole', 'normalizeLogTimestamp',
    'normalizePurchaseHistoryModel', 'isMeaningfulPurchaseHistoryModel', 'normalizePurchaseHistoryName',
    'getGrLogSheet', 'getPrGrCutoverAt', 'isPrGrSystemEnabled', 'prNowText', 'getPrGrSystemStatus', 'startPrGrSystem',
    'generatePrRunningId', 'prLineIsClosed', 'prLineOutstanding', 'prLineStatusFromQty', 'computePrHeaderStatus', 'prIsTracked',
    'prLineRowToObject', 'refreshPrHeaderStatus', 'findPrLineRow', 'prLineMatchesReceivedPart', 'prPartIdentityMatches', 'getItemAuditSheet', 'itemAuditRowToObject', 'listItemRenames', 'attachPrLineAliases', 'resolvePrReceiptForTransaction',
    'buildGrId', 'grLogRef', 'postPrGoodsReceipt', 'reversePrGoodsReceiptForLog', 'markPROrderedUnlocked', 'cancelPRUnlocked',
    'closePrLineUnlocked', 'prNetAmountById', 'listPRs', 'getPRDetail', 'grRowToObject', 'listGrRows', 'getGrLog', 'listOpenPrLines', 'getOpenPrLines',
    'listPendingPrPartKeys', 'runAutoPrJob', 'receivePrLineNonStockUnlocked', 'revertPRToPendingUnlocked'
  ];
  const src = [
    grabVar('PR_HEADER_HEADERS', backend), grabVar('PR_LINE_HEADERS', backend), grabVar('PR_AUDIT_HEADERS', backend), grabVar('ITEM_AUDIT_HEADERS', backend),
    grabVar('GR_LOG_HEADERS', backend), grabVar('PR_RECEIVABLE_STATUSES', backend), grabScalar('PR_GR_CUTOVER_PROP', backend),
    grabScalar('PR_ATTACH_MAX_FILES', backend), grabScalar('GR_NON_STOCK_SHEET', backend), grabVar('PR_REVERTIBLE_STATUSES', backend)
  ].concat(fnNames.map(function(n) { return grabFn(n, backend, 0); }))
    .concat(['return {' + fnNames.map(function(n) { return n + ': ' + n; }).join(', ') + '};']).join('\n');
  const envKeys = Object.keys(env);
  const api = new Function(envKeys.concat(['Date']).join(','), src).apply(null, envKeys.map(function(k) { return env[k]; }).concat([FakeDate]));
  api.sheets = sheets;
  api.props = props;
  api.phWrites = phWrites;
  api.requestLinks = requestLinks;
  api.clock = clock;
  return api;
}

const LINES = JSON.stringify([
  { part_no: '12', part_name: 'Cutter blade', model: 'CB-100', brand: 'ACME', unit: 'PCS', qty: 10, unit_price: 50 },
  { part_no: '15', part_name: 'Spring', model: '-', unit: 'PCS', qty: 4, unit_price: 20 }
]);
function receivePayload(extra) {
  return Object.assign({ authToken: 'tok-tech', partNo: '12', partName: 'Cutter blade', model: 'CB-100', brand: 'ACME', process: 'STAR', unit: 'PCS', by: 'tech' }, extra || {});
}
function receive(api, extra, qty, ts) {
  const payload = receivePayload(extra);
  const receipt = api.resolvePrReceiptForTransaction(payload);
  if (receipt.mode === 'LEGACY') return { receipt: receipt };
  return { receipt: receipt, gr: api.postPrGoodsReceipt(receipt, payload, qty, ts, 'Main List Stock') };
}
function lineOf(api, prId, lineNo) {
  return api.getPRDetail({ authToken: 'tok-admin', pr_id: prId }).lines.filter(function(l) { return l.line_no === lineNo; })[0];
}

// ---- ก่อนเปิดระบบ: ทุกอย่างเหมือนเดิม (deploy ได้ปลอดภัย) ----
(function legacyBeforeCutover() {
  const api = makeBackend();
  assert.strictEqual(api.isPrGrSystemEnabled(), false);
  assert.deepStrictEqual(api.resolvePrReceiptForTransaction(receivePayload()), { mode: 'LEGACY' }, 'ยังไม่เปิดระบบ = รับเข้าแบบเดิม ไม่บังคับ PR');
  const res = api.createPRUnlocked({ authToken: 'tok-tech', pr_id: 'PR-CLIENT-1', line: 'STAR', lines_json: LINES });
  assert.strictEqual(res.pr_id, 'PR-CLIENT-1', 'ระบบเดิมใช้เลข PR ที่หน้าเว็บส่งมา');
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: 'PR-CLIENT-1' });
  assert.strictEqual(api.phWrites.length, 2, 'ระบบเดิม: อนุมัติแล้วเขียน Purchase History ทุกบรรทัด');
  assert.strictEqual(api.listOpenPrLines({}).length, 0, 'ยังไม่เปิดระบบ = ไม่มีรายการติดตาม');
})();

// ---- เปิดระบบ → PR ใหม่ถูกติดตาม, PR เก่าไม่ถูกนับรอของเข้า ----
(function fullLifecycle() {
  const api = makeBackend();
  api.createPRUnlocked({ authToken: 'tok-tech', pr_id: 'PR-OLD-1', line: 'STAR', lines_json: LINES });
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: 'PR-OLD-1' });

  assert.throws(function() { api.startPrGrSystem({ authToken: 'tok-tech' }); }, /manage_users/, 'เริ่มระบบได้เฉพาะ Admin');
  const started = api.startPrGrSystem({ authToken: 'tok-admin' });
  assert.strictEqual(started.cutover_at, '2026-10-07 10:00:00');
  assert.strictEqual(api.startPrGrSystem({ authToken: 'tok-admin' }).already_started, true, 'กดซ้ำไม่รีเซ็ตวันเริ่ม');
  assert.strictEqual(api.listOpenPrLines({}).length, 0, 'PR เก่าที่อนุมัติไว้ไม่ถูกนับเป็นรอของเข้า (เริ่มจากศูนย์)');

  // เลข PR ออกจาก server แบบรันต่อเนื่อง ไม่ใช้เลขที่หน้าเว็บสุ่มมา
  const pr1 = api.createPRUnlocked({ authToken: 'tok-tech', pr_id: 'PR-RANDOM-999', line: 'STAR', lines_json: LINES, assign_to: 'admin' });
  const pr2 = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES });
  assert.strictEqual(pr1.pr_id, 'PR-2610-001');
  assert.strictEqual(pr2.pr_id, 'PR-2610-002');

  // รอนุมัติ = ยังรับของไม่ได้
  assert.throws(function() { receive(api, { prId: 'PR-2610-001', prLineNo: 1 }, 1, '2026-10-07 10:05:00'); }, /ยังรับของไม่ได้ \(สถานะ: PENDING\)/);

  const phBefore = api.phWrites.length;
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: 'PR-2610-001', lines_json: JSON.stringify([{ line_no: 2, qty_approved: 3 }]) });
  assert.strictEqual(api.phWrites.length, phBefore, 'ใบระบบใหม่: อนุมัติแล้วไม่เขียน Purchase History');
  let open = api.listOpenPrLines({});
  assert.strictEqual(open.length, 2, 'อนุมัติแล้วเข้ารายการค้างรับ');
  assert.deepStrictEqual(open.map(function(l) { return l.qty_outstanding; }), [10, 3], 'ยอดค้างใช้ qty_approved');

  // dropdown "รับตาม PR" กรองเฉพาะอะไหล่ตัวที่กำลังรับ
  const forCutter = api.getOpenPrLines({ authToken: 'tok-tech', part_name: 'Cutter blade', model: 'CB-100' }).lines;
  assert.strictEqual(forCutter.length, 1);
  assert.strictEqual(forCutter[0].line_no, 1);

  // ไม่เลือก PR: คนทั่วไปรับไม่ได้ / Admin ต้องใส่เหตุผล
  assert.throws(function() { receive(api, {}, 1, '2026-10-07 10:10:00'); }, /กรุณาเลือก PR/);
  assert.throws(function() { receive(api, { noPrReason: 'ของแถม' }, 1, '2026-10-07 10:10:00'); }, /เฉพาะ Admin/);
  const noPr = receive(api, { authToken: 'tok-admin', noPrReason: 'ของแถมจากซัพ' }, 2, '2026-10-07 10:10:00');
  assert.strictEqual(noPr.gr.mode, 'NO_PR');
  const noPrRow = api.listGrRows({}).filter(function(g) { return g.gr_id === noPr.gr.gr_id; })[0];
  assert.strictEqual(noPrRow.amount, 0, 'รับโดยไม่มี PR ไม่คิดเป็นค่าใช้จ่าย');
  assert.strictEqual(noPrRow.no_pr_reason, 'ของแถมจากซัพ');

  // อะไหล่ไม่ตรงกับบรรทัด PR = ล้ม
  assert.throws(function() { receive(api, { prId: 'PR-2610-001', prLineNo: 2 }, 1, '2026-10-07 10:12:00'); }, /ไม่ตรงกับรายการใน PR/);

  // สั่งซื้อแล้ว (ใส่ PO) → รับบางส่วน
  assert.throws(function() { api.markPROrderedUnlocked({ authToken: 'tok-tech', pr_id: 'PR-2610-001' }); }, /pr_view_all/);
  api.markPROrderedUnlocked({ authToken: 'tok-admin', pr_id: 'PR-2610-001', po_no: 'PO-77', vendor: 'ACME Co.' });
  const r1 = receive(api, { prId: 'PR-2610-001', prLineNo: 1 }, 4, '2026-10-08 09:00:00');
  assert.strictEqual(r1.gr.gr_id, 'GR-2610-0002', 'เลข GR รันต่อจากใบก่อนหน้า');
  assert.strictEqual(r1.gr.qty_outstanding, 6);
  assert.strictEqual(r1.gr.line_status, 'PARTIAL');
  assert.strictEqual(r1.gr.pr_status, 'PARTIAL');
  assert.strictEqual(api.listGrRows({ pr_id: 'PR-2610-001' })[0].amount, 200, 'มูลค่ารับ = จำนวน × ราคาใน PR');

  // รับเกินได้ — บันทึกส่วนเกินไว้
  const r2 = receive(api, { prId: 'PR-2610-001', prLineNo: 1 }, 8, '2026-10-09 09:00:00');
  assert.strictEqual(r2.gr.qty_received, 12);
  assert.strictEqual(r2.gr.over_qty, 2, 'รับเกิน 2 ชิ้นถูกบันทึกเป็น over_qty');
  assert.strictEqual(r2.gr.line_status, 'RECEIVED');
  assert.strictEqual(r2.gr.pr_status, 'PARTIAL', 'ยังเหลือบรรทัด 2 ค้างอยู่');
  assert.throws(function() { receive(api, { prId: 'PR-2610-001', prLineNo: 1 }, 1, '2026-10-09 09:30:00'); }, /รับครบแล้ว/);

  // คืนรายการรับเข้า (จากหน้า Log) → ยกเลิก GR + หักยอดรับกลับ
  const reversed = api.reversePrGoodsReceiptForLog('2026-10-09 09:00:00', 'Cutter blade', 'admin');
  assert.strictEqual(reversed.gr_id, r2.gr.gr_id);
  assert.strictEqual(reversed.qty_received, 4);
  assert.strictEqual(lineOf(api, 'PR-2610-001', 1).line_status, 'PARTIAL');
  assert.strictEqual(api.listGrRows({ pr_id: 'PR-2610-001' }).length, 1, 'GR ที่ถูกคืนไม่ถูกนับ');
  assert.strictEqual(api.listGrRows({ pr_id: 'PR-2610-001', include_reversed: true }).length, 2, 'แต่ยังเก็บไว้เป็นหลักฐาน');
  assert.strictEqual(api.reversePrGoodsReceiptForLog('2026-10-09 09:00:00', 'Cutter blade', 'admin'), null, 'คืนซ้ำไม่หักซ้ำ');

  // ปิดยอดค้าง (ของไม่มาแล้ว) ต้องมีเหตุผล → ทั้งใบปิด
  assert.throws(function() { api.closePrLineUnlocked({ authToken: 'tok-admin', pr_id: 'PR-2610-001', line_no: 1 }); }, /เหตุผล/);
  api.closePrLineUnlocked({ authToken: 'tok-admin', pr_id: 'PR-2610-001', line_no: 1, reason: 'ซัพไม่มีของ' });
  const springPayload = { prId: 'PR-2610-001', prLineNo: 2, partNo: '15', partName: 'Spring', model: '-' };
  const r3 = receive(api, springPayload, 3, '2026-10-10 09:00:00');
  assert.strictEqual(r3.gr.pr_status, 'CLOSED', 'มีบรรทัดถูกปิดยอดค้าง = ใบปิด (ไม่ใช่รับครบ)');
  const detail = api.getPRDetail({ authToken: 'tok-admin', pr_id: 'PR-2610-001' });
  assert.strictEqual(detail.header.status, 'CLOSED');
  assert.strictEqual(detail.header.po_no, 'PO-77');
  assert.strictEqual(detail.receipts.length, 2);
  const actions = detail.timeline.map(function(t) { return t.action; });
  ['CREATE', 'APPROVE', 'ORDER', 'RECEIVE', 'RECEIVE_REVERSED', 'CLOSE_LINE', 'STATUS_CLOSED'].forEach(function(a) {
    assert(actions.indexOf(a) > -1, 'ไทม์ไลน์ต้องมี ' + a);
  });
  assert.strictEqual(api.listOpenPrLines({}).length, 0, 'PR-2610-002 ยังไม่อนุมัติ จึงไม่มีอะไรค้างรับ');

  // ยกเลิกทั้งใบ: ใบที่ยังไม่มีของเข้าได้ / ใบที่มีของเข้าแล้วไม่ได้
  assert.throws(function() { api.cancelPRUnlocked({ authToken: 'tok-tech', pr_id: 'PR-2610-002' }); }, /เหตุผล/);
  assert.strictEqual(api.cancelPRUnlocked({ authToken: 'tok-tech', pr_id: 'PR-2610-002', reason: 'สั่งซ้ำ' }).pr_status, 'CANCELLED');
  assert.throws(function() { api.cancelPRUnlocked({ authToken: 'tok-admin', pr_id: 'PR-2610-001', reason: 'x' }); }, /ยกเลิกทั้งใบไม่ได้/);

  // PR เก่าก่อนเปิดระบบยังอยู่ครบ ดูย้อนหลังได้ แต่รับของตามใบเก่าไม่ได้
  const all = api.listPRs({ authToken: 'tok-admin' }).prs.map(function(c) { return c.pr_id + ':' + c.gr_tracked; });
  assert.deepStrictEqual(all.sort(), ['PR-2610-001:true', 'PR-2610-002:true', 'PR-OLD-1:false']);

  // ยอดเงินสุทธิ: บรรทัดที่ปิดยอดค้างนับเฉพาะที่รับแล้ว / ใบยกเลิก = 0 / ยอดตอนอนุมัติยังเก็บไว้เทียบ
  const cards = {};
  api.listPRs({ authToken: 'tok-admin' }).prs.forEach(function(c) { cards[c.pr_id] = c; });
  const d1 = api.getPRDetail({ authToken: 'tok-admin', pr_id: 'PR-2610-001' });
  const expectNet = d1.lines.reduce(function(s, l) {
    const closed = l.line_status === 'CLOSED' || l.line_status === 'CANCELLED';
    return s + (closed ? l.qty_received : Math.max(l.qty_approved, l.qty_received)) * l.unit_price;
  }, 0);
  assert.strictEqual(cards['PR-2610-001'].net_amount, expectNet);
  assert(cards['PR-2610-001'].net_amount < cards['PR-2610-001'].total_amount, 'ปิดยอดค้างแล้วยอดสุทธิต้องลดลง');
  assert.strictEqual(cards['PR-2610-002'].net_amount, 0, 'PR ที่ยกเลิกไม่นับยอดเงิน');
  assert.strictEqual(cards['PR-OLD-1'].net_amount, cards['PR-OLD-1'].total_amount, 'ใบระบบเก่าใช้ยอดเดิม');
  assert.throws(function() { receive(api, { prId: 'PR-OLD-1', prLineNo: 1 }, 1, '2026-10-10 10:00:00'); }, /ใบระบบเก่า/);
})();

// ---- PR ถูกตีกลับ → แก้ไขแล้วส่งใหม่: ออกใบใหม่ + ยกเลิกใบเดิมให้อัตโนมัติ ----
(function resubmitRejected() {
  const api = makeBackend();
  api.startPrGrSystem({ authToken: 'tok-admin' });
  const first = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES });
  assert.throws(function() {
    api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES, resubmit_of: first.pr_id });
  }, /ไม่ได้อยู่สถานะตีกลับ/, 'ใบที่ยังรออนุมัติส่งใหม่ทับไม่ได้');
  api.rejectPRUnlocked({ authToken: 'tok-admin', pr_id: first.pr_id, reject_reason: 'ราคาไม่ถูก' });
  assert.throws(function() {
    api.createPRUnlocked({ authToken: 'tok-admin', line: 'STAR', lines_json: LINES, resubmit_of: first.pr_id });
  }, /เฉพาะ PR ที่ตัวเองสร้าง/, 'คนอื่นส่งใหม่แทนไม่ได้');
  const again = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES, resubmit_of: first.pr_id });
  assert.notStrictEqual(again.pr_id, first.pr_id, 'ได้เลข PR ใหม่');
  assert.strictEqual(again.resubmit_of, first.pr_id);
  assert.strictEqual(again.warning, '');
  const oldDetail = api.getPRDetail({ authToken: 'tok-admin', pr_id: first.pr_id });
  assert.strictEqual(oldDetail.header.status, 'CANCELLED', 'ใบเดิมถูกยกเลิกอัตโนมัติ');
  assert.strictEqual(oldDetail.header.close_reason, 'แก้ไขแล้วส่งใหม่เป็น ' + again.pr_id);
  const newDetail = api.getPRDetail({ authToken: 'tok-admin', pr_id: again.pr_id });
  assert.strictEqual(newDetail.header.status, 'PENDING');
  assert(newDetail.timeline.some(function(t) { return t.action === 'RESUBMIT' && t.detail.indexOf(first.pr_id) > -1; }), 'ใบใหม่บันทึกว่าแก้จากใบไหน');
})();

// ---- สถานะใบคำนวณจากบรรทัด (pure) ----
(function headerStatusRules() {
  const api = makeBackend();
  const c = api.computePrHeaderStatus;
  assert.strictEqual(c('ORDERED', [{ qty_approved: 5, qty_received: 0 }]), 'ORDERED');
  assert.strictEqual(c('ORDERED', [{ qty_approved: 5, qty_received: 2 }]), 'PARTIAL');
  assert.strictEqual(c('PARTIAL', [{ qty_approved: 5, qty_received: 7 }]), 'RECEIVED', 'รับเกินก็นับว่ารับครบ');
  assert.strictEqual(c('PARTIAL', [{ qty_approved: 5, qty_received: 0 }], true), 'ORDERED', 'คืนรายการจนยอดเป็นศูนย์ ถอยกลับ ORDERED');
  assert.strictEqual(c('PARTIAL', [{ qty_approved: 5, qty_received: 0 }], false), 'APPROVED');
  assert.strictEqual(c('PENDING', [{ qty_approved: 5, qty_received: 5 }]), 'PENDING', 'ยังไม่อนุมัติไม่ถูกเปลี่ยนจากยอดรับ');
  assert.strictEqual(c('APPROVED', [{ qty_approved: 5, qty_received: 5 }, { qty_approved: 0, qty_received: 0, line_status: 'CANCELLED' }]), 'RECEIVED');
})();

// ---- จุดเชื่อมใน processTransaction / returnLogEntry / Inbox / routing ----
(function wiring() {
  const txn = backend.slice(backend.indexOf('function processTransactionUnlocked(payload)'), backend.indexOf('function resolveReadSheetName('));
  const resolveAt = txn.indexOf('resolvePrReceiptForTransaction(payload)');
  const stockWriteAt = txn.indexOf('mainSheet.getRange(sheetRowNumber, stockCol + 1).setValue(stockAfter);');
  const postAt = txn.indexOf('postPrGoodsReceipt(prReceipt, payload, signedQty, txnTimestamp, resolvedSheetName)');
  assert(resolveAt > -1 && stockWriteAt > -1 && postAt > -1);
  assert(resolveAt < stockWriteAt, 'ตรวจ PR ก่อนแตะสต็อก — PR ผิดต้องล้มทั้งรายการ');
  assert(postAt > txn.indexOf('historySheet.appendRow(['), 'บันทึก GR หลังเขียน Log (ใช้ txnTimestamp เดียวกันเป็น log_ref)');
  assert(txn.includes('goodsReceipt: goodsReceipt'), 'ส่งผลใบรับของกลับให้หน้าเว็บ');

  const ret = backend.slice(backend.indexOf('function returnLogEntryUnlocked(payload)'), backend.indexOf('function processTransaction(payload)'));
  assert(ret.includes('signedQty > 0 ? reversePrGoodsReceiptForLog(originalTs, originalName, user.username) : null'), 'คืนรายการรับเข้า → ยกเลิก GR');

  const get = backend.slice(backend.indexOf('function parseTransactionPayloadFromGet(e)'), backend.indexOf('function getLogRows('));
  ['prId: e.parameter.prId', 'prLineNo: e.parameter.prLineNo', 'noPrReason: e.parameter.noPrReason'].forEach(function(f) {
    assert(get.includes(f), 'GET transact ต้องส่ง ' + f);
  });

  const inbox = backend.slice(backend.indexOf('function getInbox(payload)'), backend.indexOf('function listBudgetBypasses('));
  assert(/if \(isPrGrSystemEnabled\(\)\) \{[\s\S]*?listOpenPrLines\(\{\}\)/.test(inbox), 'Inbox ของรอเข้าอ่านจาก PR ค้างรับเมื่อเปิดระบบ');
  assert(inbox.includes("listPrCardsForUser(user, ['REJECTED']).filter(function(c) { return c.created_by === user.username; })"), 'แท็บถูกตีกลับเห็นเฉพาะใบของตัวเอง');
  assert(inbox.includes('pr_rejected: prRejected.length') && inbox.includes('tabs.pr_pending + tabs.pr_rejected'), 'ถูกตีกลับนับใน badge');

  ['getPrGrSystemStatus', 'startPrGrSystem', 'markPROrdered', 'cancelPR', 'closePrLine', 'listPRs', 'getPRDetail', 'getGrLog', 'getOpenPrLines', 'receivePrLineNonStock', 'revertPRToPending'].forEach(function(action) {
    assert(backend.includes("if (action === '" + action + "') return respond(" + action + "(e.parameter), e);"), 'doGet routes ' + action);
    assert(backend.includes("if (action === '" + action + "') return respond(" + action + "(body), e);"), 'doPost routes ' + action);
  });
})();

console.log('PR → GR tracking checks passed');

// ---- Google Sheets แปลงสตริงวันที่เป็น Date เอง — ต้องยังคำนวณวันรอ/กรองเดือนได้ ----
(function dateCellsFromSheets() {
  const api = makeBackend();
  api.startPrGrSystem({ authToken: 'tok-admin' });
  const pr = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES });
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id });
  const rows = api.sheets.PRHeaders.rows;
  const idx = rows[0].indexOf('approved_at');
  const cIdx = rows[0].indexOf('created_at');
  rows[1][idx] = new Date('2026-10-02T03:00:00Z'); // 2026-10-02 10:00 เวลาไทย เป็น Date จริง
  rows[1][cIdx] = new Date('2026-10-01T03:00:00Z');
  const open = api.listOpenPrLines({});
  assert.strictEqual(open[0].days_waiting, 5, 'วันรอนับจากวันอนุมัติ แม้เซลล์เป็น Date');
  assert.strictEqual(api.listPRs({ authToken: 'tok-admin', month: '2026-10' }).prs.length, 1, 'กรองเดือนได้แม้ created_at เป็น Date');
})();

console.log('PR → GR date-cell checks passed');

// ---- Auto-PR (รันทุกเช้า) หลังเปิดระบบ: ใบต้องติดตามการรับของได้ และไม่เสนอของที่รอส่งอยู่ซ้ำ ----
(function autoPrAfterCutover() {
  const stock = [{ sheet: 'Main List Stock', no: '12', name: 'Cutter blade', model: 'CB-100', brand: 'ACME', category: 'Cutter', unit: 'PCS', stock: 1, min: 5, unit_price: 50, line: 'STAR' }];
  const api = makeBackend(stock);

  // ก่อนเปิดระบบ = แบบเดิม (เลข PR-AUTO-..., ไม่ติดธง)
  const legacy = api.runAutoPrJob();
  assert.strictEqual(legacy.created.length, 1);
  assert(/^PR-AUTO-/.test(legacy.created[0]), 'ก่อนเปิดระบบใช้เลขแบบเดิม');
  assert.strictEqual(api.listPRs({ authToken: 'tok-admin' }).prs[0].gr_tracked, false);
  api.cancelPRUnlocked({ authToken: 'tok-admin', pr_id: legacy.created[0], reason: 'ล้างก่อนทดสอบ' });

  api.startPrGrSystem({ authToken: 'tok-admin' });
  const first = api.runAutoPrJob();
  assert.deepStrictEqual(first.created, ['PR-2610-001'], 'หลังเปิดระบบใช้เลขรันต่อเนื่อง');
  assert.strictEqual(api.runAutoPrJob().created.length, 0, 'ยังรออนุมัติอยู่ = ไม่สร้างซ้ำ');

  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: 'PR-2610-001' });
  assert.strictEqual(api.listOpenPrLines({}).length, 1, 'ใบอัตโนมัติที่อนุมัติแล้วต้องขึ้นในรายการค้างรับ (รับของตาม PR ได้)');
  assert.strictEqual(api.runAutoPrJob().created.length, 0, 'อนุมัติแล้วแต่ของยังไม่มา = ไม่เสนอซ้ำ');
  assert(api.listPendingPrPartKeys()['cutter blade|cb-100'], 'Inbox ต้องเห็นว่าของตัวนี้อยู่ใน PR แล้ว');

  const qty = api.listOpenPrLines({})[0].qty_outstanding;
  const payload = { authToken: 'tok-tech', partNo: '12', partName: 'Cutter blade', model: 'CB-100', process: 'STAR', unit: 'PCS', by: 'tech', prId: 'PR-2610-001', prLineNo: 1 };
  api.postPrGoodsReceipt(api.resolvePrReceiptForTransaction(payload), payload, qty, '2026-10-08 09:00:00', 'Main List Stock');
  assert(!api.listPendingPrPartKeys()['cutter blade|cb-100'], 'รับครบแล้ว = ไม่นับว่ารอส่ง');
  assert.strictEqual(api.runAutoPrJob().created.length, 1, 'ของรับครบแล้วแต่ยังต่ำกว่า Min (สต็อกจำลองไม่ขยับ) = เสนอใบใหม่ได้');
})();

// ---- PR ที่ทำจาก "ขอซื้ออะไหล่" ต้องผูกคำขอต้นทางกับเลข PR จริง ----
(function linkSourceRequests() {
  const api = makeBackend();
  const res = api.createPRUnlocked({ authToken: 'tok-tech', pr_id: 'PR-REQ-1', line: 'STAR', lines_json: LINES, source_request_ids: 'REQ-1, REQ-2,' });
  assert.deepStrictEqual(api.requestLinks, [{ ids: ['REQ-1', 'REQ-2'], pr_id: res.pr_id }], 'คำขอถูกผูกกับเลข PR ที่ออกจริง');
  assert.strictEqual(res.linked_request_count, 2);
  const plain = makeBackend();
  plain.createPRUnlocked({ authToken: 'tok-tech', pr_id: 'PR-X', line: 'STAR', lines_json: LINES });
  assert.strictEqual(plain.requestLinks.length, 0, 'PR ทั่วไป (ไม่ได้มาจากคำขอ) ไม่แตะชีทคำขอ');
})();

// ---- ชีท PRLines มีแถวซ้ำ pr_id+line_no (เลข PR เคยถูกใช้ซ้ำหลังลบหัวใบด้วยมือ) ----
// ช่อง "รับตาม PR" โชว์บรรทัดที่ยังค้าง → กดบันทึกต้องรับเข้าบรรทัดนั้น ไม่ใช่ไปเจอแถวเก่าที่ปิดยอดแล้ว
(function duplicateLineRowsPreferOpen() {
  const api = makeBackend();
  api.startPrGrSystem({ authToken: 'tok-admin' });
  const pr = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES });
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id });
  const linesSheet = api.getPrLinesSheet();
  const rows = linesSheet.rows;
  const lIdx = api.prIndexMap(rows[0]);
  const stale = rows.filter(function(r) { return r[lIdx.pr_id] === pr.pr_id && Number(r[lIdx.line_no]) === 1; })[0].slice();
  stale[lIdx.line_status] = 'CLOSED';
  stale[lIdx.close_reason] = 'แถวเก่าค้างในชีท';
  rows.splice(1, 0, stale);

  const open = api.getOpenPrLines({ authToken: 'tok-tech', part_name: 'Cutter blade', model: 'CB-100' }).lines;
  assert.strictEqual(open.length, 1, 'แถวที่ปิดยอดแล้วไม่โชว์ในช่องรับตาม PR');
  const r = receive(api, { prId: pr.pr_id, prLineNo: 1 }, 4, '2026-10-07 11:00:00');
  assert.strictEqual(r.receipt.mode, 'PR', 'รับตามบรรทัดที่ค้างได้ แม้มีแถวซ้ำที่ปิดยอดแล้วอยู่ก่อน');
  assert.strictEqual(r.gr.qty_outstanding, 6, 'ยอดรับลงแถวที่ค้างอยู่ (10 - 4)');
  assert.strictEqual(rows[1][lIdx.line_status], 'CLOSED', 'แถวเก่าไม่ถูกแตะ');
  assert.strictEqual(Number(rows[1][lIdx.qty_received] || 0), 0);
})();

// ---- เลข PR ใหม่ต้องไม่ชนกับเลขที่ยังมีบรรทัดค้างอยู่ใน PRLines (แม้หัวใบถูกลบไปแล้ว) ----
(function runningIdSkipsOrphanLines() {
  const api = makeBackend();
  api.startPrGrSystem({ authToken: 'tok-admin' });
  const first = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES });
  assert.strictEqual(first.pr_id, 'PR-2610-001');
  const hRows = api.getPrHeaderSheet().rows;
  const hIdx = api.prIndexMap(hRows[0]);
  const at = hRows.findIndex(function(r) { return r[hIdx.pr_id] === 'PR-2610-001'; });
  hRows.splice(at, 1); // จำลองลบหัวใบในชีทด้วยมือ — บรรทัดยังค้างใน PRLines
  const next = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES });
  assert.strictEqual(next.pr_id, 'PR-2610-002', 'ไม่ออกเลขซ้ำกับบรรทัดเก่าที่ยังค้างในชีท');
})();

console.log('Auto-PR cutover checks passed');

// ---- ของขอซื้อที่ไม่อยู่ในสต็อก: ออก GR ตัดยอด PR อย่างเดียว ไม่แตะสต็อก ----
(function receiveNonStock() {
  const api = makeBackend();
  api.startPrGrSystem({ authToken: 'tok-admin' });
  const NON_STOCK = JSON.stringify([{ part_name: 'เครื่องชั่งนับจำนวน', model: 'TBS-30CC', unit: 'PCS', qty: 2, unit_price: 4500 }]);
  const pr = api.createPRUnlocked({ authToken: 'tok-tech', line: 'Lug&Screw', lines_json: NON_STOCK });
  assert.throws(function() { api.receivePrLineNonStockUnlocked({ authToken: 'tok-tech', pr_id: pr.pr_id, line_no: 1, qty: 1 }); }, /ยังรับของไม่ได้/, 'ยังไม่อนุมัติ = รับไม่ได้');
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id });
  assert.throws(function() { api.receivePrLineNonStockUnlocked({ authToken: 'tok-tech', pr_id: pr.pr_id, line_no: 1, qty: 0 }); }, /มากกว่า 0/);
  assert.throws(function() { api.receivePrLineNonStockUnlocked({ authToken: 'tok-tech', pr_id: pr.pr_id, line_no: 9, qty: 1 }); }, /ไม่พบรายการที่ 9/);

  const r1 = api.receivePrLineNonStockUnlocked({ authToken: 'tok-tech', pr_id: pr.pr_id, line_no: 1, qty: 1 });
  assert.strictEqual(r1.status, 'success');
  assert.strictEqual(r1.goodsReceipt.mode, 'PR');
  assert.strictEqual(r1.goodsReceipt.qty_outstanding, 1);
  assert.strictEqual(r1.goodsReceipt.pr_status, 'PARTIAL');
  const g = api.listGrRows({ pr_id: pr.pr_id })[0];
  assert.strictEqual(g.sheet_name, 'NON-STOCK', 'GR ติดป้ายไม่เข้าสต็อก');
  assert.strictEqual(g.line, 'Lug&Screw', 'GR นับเป็นค่าใช้จ่ายของไลน์ใน PR');
  assert.strictEqual(g.amount, 4500, 'มูลค่าตามราคาใน PR');
  assert.strictEqual(g.received_by, 'tech');
  const grSheet = api.sheets.GRLog.rows;
  assert.strictEqual(grSheet[grSheet.length - 1][grSheet[0].indexOf('log_ref')], 'NONSTOCK|' + g.gr_id, 'log_ref ไม่ชนกับ Log สต็อก');

  const r2 = api.receivePrLineNonStockUnlocked({ authToken: 'tok-tech', pr_id: pr.pr_id, line_no: 1, qty: 1 });
  assert.strictEqual(r2.goodsReceipt.line_status, 'RECEIVED');
  assert.strictEqual(r2.goodsReceipt.pr_status, 'RECEIVED', 'รับครบ = ปิดใบ');
  assert.throws(function() { api.receivePrLineNonStockUnlocked({ authToken: 'tok-tech', pr_id: pr.pr_id, line_no: 1, qty: 1 }); }, /รับครบแล้ว|สถานะ: RECEIVED/, 'รับครบแล้วรับซ้ำไม่ได้');
})();
console.log('Non-stock receive checks passed');

// ---- ถอย PR ที่อนุมัติแล้วกลับไปรออนุมัติ เพื่อแก้ยอดแล้วอนุมัติใหม่ ----
(function revertToPending() {
  const api = makeBackend();
  api.startPrGrSystem({ authToken: 'tok-admin' });
  const pr = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES, assign_to: 'admin' });
  assert.throws(function() { api.revertPRToPendingUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id, reason: 'x' }); }, /ถอยกลับไปรออนุมัติไม่ได้/, 'ยังรออนุมัติอยู่ = ถอยไม่ได้');
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id });
  assert.strictEqual(api.listOpenPrLines({}).length, 2);
  assert.throws(function() { api.revertPRToPendingUnlocked({ authToken: 'tok-tech', pr_id: pr.pr_id, reason: 'x' }); }, /pr_approve/, 'ต้องมีสิทธิ์อนุมัติ');
  assert.throws(function() { api.revertPRToPendingUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id }); }, /เหตุผล/);
  api.markPROrderedUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id, po_no: 'PO-1' });

  const res = api.revertPRToPendingUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id, reason: 'ยอดผิด' });
  assert.strictEqual(res.pr_status, 'PENDING');
  const d = api.getPRDetail({ authToken: 'tok-admin', pr_id: pr.pr_id });
  assert.strictEqual(d.header.status, 'PENDING');
  assert.strictEqual(d.header.approved_by, '', 'ล้างผู้อนุมัติเดิม');
  assert.strictEqual(api.listOpenPrLines({}).length, 0, 'หายจากรายการค้างรับ');
  assert(d.timeline.some(function(t) { return t.action === 'REVERT_PENDING'; }), 'บันทึกประวัติ');

  // แก้ยอดแล้วอนุมัติใหม่ได้
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id, lines_json: JSON.stringify([{ line_no: 1, qty_approved: 3 }]) });
  const open = api.listOpenPrLines({});
  assert.strictEqual(open.length, 2);
  assert.strictEqual(open.filter(function(l) { return l.line_no === 1; })[0].qty_outstanding, 3, 'ยอดใหม่หลังแก้');

  // มีของเข้าแล้ว = ถอยไม่ได้
  receive(api, { prId: pr.pr_id, prLineNo: 1 }, 1, '2026-10-08 09:00:00');
  assert.throws(function() { api.revertPRToPendingUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id, reason: 'x' }); }, /ถอยกลับไปรออนุมัติไม่ได้|มีของเข้าแล้ว/);
})();
console.log('Revert PR to pending checks passed');

// ---- เปลี่ยน Part No. ใน Master หลังเปิด PR → ต้องยังเป็นของที่กำลังสั่ง รับเข้าได้ และ Auto-PR ไม่สั่งซ้ำ ----
(function renamedModelKeepsOpenPr() {
  const stock = [{ sheet: 'Main List Stock', no: '12', name: 'Cutter blade', model: 'CB-200X', unit: 'PCS', stock: 0, min: 5, unit_price: 50, line: 'STAR' }];
  const api = makeBackend(stock);
  api.startPrGrSystem({ authToken: 'tok-admin' });
  const pr = api.createPRUnlocked({ authToken: 'tok-tech', line: 'STAR', lines_json: LINES });
  api.approvePRUnlocked({ authToken: 'tok-admin', pr_id: pr.pr_id });
  const audit = api.getItemAuditSheet();
  function rename(ts, no, from, to) {
    audit.appendRow([ts, 'admin', 'admin', 'Main List Stock', no, 'Cutter blade', to, 'UPDATE', 'รุ่น/Part No.', JSON.stringify({ model: from }), JSON.stringify({ model: to })]);
  }
  const find = function(model) { return api.getOpenPrLines({ authToken: 'tok-tech', part_name: 'Cutter blade', model: model }).lines.length; };
  const newPart = { model: 'CB-200X', prId: pr.pr_id, prLineNo: 1 };

  rename('2026-10-01 08:00:00', '12', 'CB-100', 'CB-OLD');  // ก่อนเปิด PR
  rename('2026-10-07 11:00:00', '99', 'CB-100', 'CB-OTHER'); // อะไหล่คนละ NO
  assert.strictEqual(find('CB-OLD'), 0, 'แก้ก่อนเปิด PR ไม่เกี่ยวกับใบนี้');
  assert.strictEqual(find('CB-OTHER'), 0, 'คนละ NO ห้ามผูก');
  assert.throws(function() { receive(api, newPart, 1, '2026-10-07 11:05:00'); }, /ไม่ตรงกับรายการใน PR/);

  rename(new Date('2026-10-07T05:00:00Z'), 12, 'CB-100', 'CB-150'); // ชีตแปลงวันที่เป็น Date / NO เป็นตัวเลข
  rename('2026-10-07 13:00:00', '12', 'CB-150', 'CB-200X');
  assert.strictEqual(find('CB-200X'), 1, 'แก้สองทอดก็ยังตามเจอ');
  assert.strictEqual(find('CB-150'), 0, 'รุ่นคั่นกลางไม่ค้าง');
  assert.strictEqual(find('CB-100'), 1, 'รุ่นเดิมตามใบ PR ยังใช้ได้');
  assert.strictEqual(api.listOpenPrLines({})[0].model, 'CB-100', 'ไม่แก้ข้อความเดิมในใบ PR');
  assert.strictEqual(api.runAutoPrJob().created.length, 0, 'Auto-PR ต้องไม่สั่งซ้ำ');
  assert.strictEqual(receive(api, newPart, 4, '2026-10-08 09:00:00').gr.qty_outstanding, 6, 'รับของด้วยรุ่นใหม่ตาม PR เดิมได้');
})();

console.log('PR → GR renamed-part checks passed');
