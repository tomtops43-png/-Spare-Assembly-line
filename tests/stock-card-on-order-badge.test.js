// การ์ดหน้า Stock ขึ้นป้าย "🚚 กำลังสั่ง" เมื่ออะไหล่ตัวนั้นมี PR ค้างรับในระบบติดตาม PR
const { grabFn, grabVar, assert } = require('./_export-extract');

const helpers = ['normPhText', 'normPhModel', 'isMeaningfulPhModel', 'ptFmtNum', 'ptOnOrderLinesForItem', 'ptCarryOnOrderAfterEdit', 'ptOnOrderBadgeHtml'].map(function(n) { return grabFn(n); }).join('\n');
function build(open) {
  return new Function('ptData', 'escHtml', grabVar('PT_STATUS') + ';\n' + helpers + '\nreturn { lines: ptOnOrderLinesForItem, badge: ptOnOrderBadgeHtml, carry: ptCarryOnOrderAfterEdit };')(
    { open: open }, function(v) { return String(v); });
}

const open = [
  { pr_id: 'PR-2610-001', line_no: 1, part_name: 'Relay', model: 'RXM4AB2BD', qty_outstanding: 4, unit: 'PCS', pr_status: 'ORDERED', days_waiting: 3 },
  { pr_id: 'PR-2610-002', line_no: 2, part_name: 'Relay', model: 'RXM-4AB2BD', qty_outstanding: 2, unit: 'PCS', pr_status: 'APPROVED', days_waiting: 1 },
  { pr_id: 'PR-2610-003', line_no: 1, part_name: 'Spring  Balancer', model: '-', qty_outstanding: 1, unit: 'PCS', pr_status: 'PARTIAL', days_waiting: 20 }
];
const api = build(open);

// จับคู่ด้วยรุ่น (ไม่สนขีด/ช่องว่าง) — รุ่นต่างกันแม้ชื่อเหมือนกันต้องไม่ขึ้น
assert.strictEqual(api.lines({ name: 'Relay', model: 'RXM4AB2BD' }).length, 2);
assert.strictEqual(api.lines({ name: 'Relay', model: 'RXM2AB2BD' }).length, 0, 'Relay คนละรุ่นต้องไม่ขึ้นกำลังสั่ง');
// ไม่มีรุ่น → เทียบชื่อแบบไม่สนช่องว่าง
assert.strictEqual(api.lines({ name: 'Spring Balancer', model: '-' }).length, 1);

const badge = api.badge({ name: 'Relay', model: 'RXM4AB2BD' }, false);
assert(badge.includes('กำลังสั่ง 6 PCS'), 'รวมยอดค้างรับทุก PR');
assert(badge.includes('PR-2610-001 +1') && badge.includes('สั่งซื้อแล้ว'), 'บอกเลข PR และสถานะ');
assert(badge.includes('data-onorder-pr="PR-2610-001"'), 'กดป้ายแล้วเปิดรายละเอียด PR');
assert(badge.includes('รอมาแล้ว 3 วัน'), 'บอกจำนวนวันที่รอ (นานสุดในบรรดา PR ที่ค้าง)');
const lateBadge = api.badge({ name: 'Spring Balancer', model: '-' }, true);
assert(lateBadge.includes('รอ 20 วัน') && lateBadge.includes('#e11d48'), 'รอเกิน 14 วันขึ้นสีแดง (มือถือแบบย่อ)');
assert(!build([Object.assign({}, open[0], { days_waiting: null })]).badge({ name: 'Relay', model: 'RXM4AB2BD' }, false).includes('รอมาแล้ว'), 'ไม่มีวันรอ = ไม่แสดง');
assert.strictEqual(api.badge({ name: 'Zebra Printhead', model: 'P1083320-016' }, false), '', 'ไม่มี PR ค้าง = ไม่มีป้าย');
assert.strictEqual(build(null).badge({ name: 'Relay', model: 'RXM4AB2BD' }, true), '', 'ยังไม่โหลดข้อมูล = ไม่มีป้าย');

// ป้ายแสดงทั้งการ์ดเดสก์ท็อปและมือถือ + โหลดข้อมูลตอน render หน้า Stock
assert(grabFn('renderTable').includes('ptOnOrderBadgeHtml(item, false)'));
assert(grabFn('renderMobileCards').includes('ptOnOrderBadgeHtml(item, true)'));
const rf = grabFn('renderFilteredResults');
assert(rf.includes('ptEnsureOnOrderLoaded()') && rf.includes('bindOnOrderBadges(desktopCardGrid)') && rf.includes('bindOnOrderBadges(mobileCardList)'));
const ensure = grabFn('ptEnsureOnOrderLoaded');
assert(ensure.includes("action: 'getOpenPrLines'") && ensure.includes('60000'), 'ดึงรายการค้างรับ และแคชไว้ 1 นาที');

// ปุ่มกรอง "🚚 กำลังสั่ง (N)" บนแถบเครื่องมือหน้า Stock — ใช้ตัวจับคู่เดียวกับป้ายบนการ์ด
const fs = require('fs');
const html = fs.readFileSync(require('path').join(__dirname, '..', 'index.html'), 'utf8');
assert(html.includes('id="onOrderFilterBtn"'), 'มีปุ่มกรองกำลังสั่ง');
const af = grabFn('applyFilters');
assert(af.includes('onOrderOnlyState && !ptOnOrderLinesForItem(item).length') && af.includes('updateOnOrderFilterBtn()'), 'applyFilters กรองตามรายการกำลังสั่ง');
const upd = grabFn('updateOnOrderFilterBtn');
assert(upd.includes('ptOnOrderLinesForItem(p)') && upd.includes("'กำลังสั่ง ('"), 'ปุ่มนับจำนวนรายการกำลังสั่ง');

console.log('stock-card-on-order-badge: OK');

// ป้ายต้องไม่ทะลุขึ้นมาทับหน้าต่างเบิก/รับเข้าแบบเร็ว
// Tailwind v2 ไม่รองรับ class z-[210] → ต้องกำหนด z-index ด้วย CSS จริง และกล่องรูปการ์ดต้อง isolate ป้ายไว้ข้างใน
assert(/#quickIssueModal,\s*#quickReceiveModal\s*\{\s*z-index:\s*210;/.test(html), 'quick issue/receive modal มี z-index จริง');
assert(grabFn('renderTable').includes('aspect-ratio:4/3;isolation:isolate;'), 'กล่องรูปการ์ดเดสก์ท็อป isolate ป้าย');
assert(grabFn('renderMobileCards').includes('aspect-ratio:1/1;isolation:isolate;'), 'กล่องรูปการ์ดมือถือ isolate ป้าย');

// เปลี่ยน Part No. แล้วป้ายต้องไม่หาย (ทั้งตอนกดบันทึกทันที และตอนโหลดใหม่จาก Backend ที่ส่ง aliases มา)
const prox = { pr_id: 'PR-2612-001', line_no: 1, part_no: '55', part_name: 'PROXIMITY', model: 'E2E-X2D1', qty_outstanding: 2, unit: 'PCS', pr_status: 'ORDERED' };
const renamed = { no: '55', name: 'PROXIMITY', model: 'E2E-X2MB1D8' };
const ed = build([Object.assign({}, prox)]);
assert.strictEqual(ed.badge(renamed, false), '');
ed.carry({ no: 55, name: 'PROXIMITY', model: 'E2E-X2D1' }, renamed);
assert(ed.badge(renamed, false).includes('กำลังสั่ง 2 PCS'), 'กดบันทึกแล้วป้ายตามไปรุ่นใหม่ทันที');
assert(build([Object.assign({ aliases: [{ part_name: 'PROXIMITY', model: 'E2E-X2MB1D8' }] }, prox)]).badge(renamed, true).includes('กำลังสั่ง'), 'ใช้ aliases จาก Backend');
const submitSrc = grabFn('submitEditModal');
assert(submitSrc.indexOf('ptCarryOnOrderAfterEdit(oldItem, payload)') > -1 && submitSrc.indexOf('ptCarryOnOrderAfterEdit(oldItem, payload)') < submitSrc.indexOf('applyLocalItemEdit(oldItem, payload)'), 'ย้ายป้ายก่อนวาดการ์ดใหม่');
assert.strictEqual(submitSrc.split('ptOnOrderFetch.at = 0').length, 3, 'บันทึกสำเร็จ/ไม่สำเร็จ ต้องดึงรายการค้างรับใหม่');
