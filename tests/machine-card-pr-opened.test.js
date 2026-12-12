// การ์ดเครื่องที่จอดรออะไหล่ — ใต้อะไหล่แต่ละตัวบอกว่าเปิด PR ไปตอนไหน รอมากี่วัน (หรือยังไม่เปิด PR)
const { grabFn, grabVar, assert } = require('./_export-extract');

const helpers = ['normPhText', 'normPhModel', 'isMeaningfulPhModel', 'ptFmtNum', 'ptOnOrderLinesForItem', 'msDateLabel', 'msDaysSince', 'msPartPrHtml']
  .map(function(n) { return grabFn(n); }).join('\n');
function build(open, stock) {
  return new Function('ptData', 'escHtml', 'msFindPartItem', 'msPartHasEnough',
    grabVar('PT_STATUS') + ';\n' + helpers + '\nreturn { pr: msPartPrHtml, days: msDaysSince };')(
    { open: open }, function(v) { return String(v); }, function() { return null; }, function(p) { return (stock || {})[p.name] >= 1; });
}

function ago(days) {
  const t = new Date(Date.now() - days * 86400000 + 7 * 3600000);
  return t.toISOString().slice(0, 19).replace('T', ' ');
}
const open = [
  { pr_id: 'PR-2612-004', line_no: 1, part_name: 'MT PIN CWM Coil Winding Machine', model: '-', qty_outstanding: 3, unit: 'PCS', pr_status: 'ORDERED', created_at: ago(3) },
  { pr_id: 'PR-2611-010', line_no: 2, part_name: 'MT PIN CWM Coil Winding Machine', model: '-', qty_outstanding: 1, unit: 'PCS', pr_status: 'APPROVED', created_at: ago(20) },
  { pr_id: 'PR-2612-001', line_no: 1, part_name: 'Inlet Center Tube 25/32A', model: 'LP-2', qty_outstanding: 1, unit: 'PCS', pr_status: 'APPROVED', created_at: ago(9) }
];
const api = build(open, { 'Spindle 25-32A': 3 });

assert.strictEqual(api.days(ago(5)), 5, 'นับวันจากวันเปิด PR');
assert.strictEqual(api.days(''), null, 'ไม่มีวันที่ = null');

const pin = api.pr({ name: 'MT PIN CWM Coil Winding Machine', model: '-', qty_needed: 1 });
assert(pin.includes('PR-2611-010 +1'), 'แสดง PR ที่เปิดเก่าสุด และบอกว่ามี PR อื่นอีก');
assert(pin.includes('รอ <b>20 วัน</b>') && pin.includes('very-late'), 'รอเกิน 14 วันขึ้นสีแดง');
assert(pin.includes('เปิด ' + ago(20).slice(8, 10) + '/' + ago(20).slice(5, 7)), 'บอกวันที่เปิด PR (dd/MM)');
assert(pin.includes('อนุมัติแล้ว'), 'บอกสถานะ PR');

const tube = api.pr({ name: 'Inlet Center Tube 25/32A', model: 'LP-2', qty_needed: 1 });
assert(tube.includes('PR-2612-001') && tube.includes('รอ <b>9 วัน</b>') && tube.includes(' late'), 'รอเกิน 7 วันขึ้นสีเหลือง');

assert(api.pr({ name: 'Wire quill PF 250', model: 'K01', qty_needed: 1 }).includes('ยังไม่เปิด PR'), 'สต็อกไม่พอและไม่มี PR ค้าง → เตือน');
assert.strictEqual(api.pr({ name: 'Spindle 25-32A', model: '-', qty_needed: 1 }), '', 'สต็อกพอแล้วไม่ต้องเตือน');
assert.strictEqual(api.pr({ name: 'ซ่อมเอง', manual: true }), '', 'อะไหล่พิมพ์เองไม่เตือนยังไม่เปิด PR');
assert.strictEqual(build(null).pr({ name: 'MT PIN CWM Coil Winding Machine', model: '-' }), '', 'ยังไม่โหลดข้อมูล PR = ไม่แสดง');

// ผูกเข้ากับการ์ด + โหลดข้อมูล PR ตอน render บอร์ด + render ใหม่เมื่อโหลดเสร็จ
assert(grabFn('msPartRowHtml').includes('msPartPrHtml(p)'));
assert(grabFn('msRenderBoard').includes('ptEnsureOnOrderLoaded()'));
assert(grabFn('ptEnsureOnOrderLoaded').includes('msRenderBoard()'));

console.log('machine-card-pr-opened: OK');
