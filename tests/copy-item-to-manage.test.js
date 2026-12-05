const fs = require('fs');
const assert = require('assert');
const html = fs.readFileSync('index.html', 'utf8').replace(/\r\n/g, '\n');

function grab(name) {
  const m = html.match(new RegExp('^ {0,4}function ' + name + '\\([^)]*\\) \\{[\\s\\S]*?\\n {0,4}\\}', 'm'));
  assert(m, 'ต้องดึง ' + name + ' ออกมาได้');
  return m[0];
}

// ── ปุ่ม 📋 คัดลอกเป็นรายการใหม่ ในหน้าต่างแก้ไข + แถบแจ้งในหน้าเพิ่มรายการ ──
assert(html.includes('id="copyEditItemBtn"'), 'ต้องมีปุ่มคัดลอกในหน้าต่างแก้ไข');
assert(html.includes('id="manageCopyBanner"'), 'ต้องมีแถบบอกว่ากำลังคัดลอกจากรายการไหน');
assert(html.includes("openCopyItemToManage(editModalCurrentItem)"), 'ปุ่มต้องคัดลอกรายการที่เปิดแก้ไขอยู่');
assert(/editModalCurrentItem = item;/.test(grab('openEditModal')), 'เปิดหน้าต่างแก้ไขต้องจำรายการไว้');

// ── ข้อมูลที่คัดลอก: ยอดคงเหลือเริ่ม 0, ไม่คัดลอก NO / Drawing ──
const build = new Function(grab('buildManageCopyFields') + '\nreturn buildManageCopyFields;')();
const src = {
  no: '17', name: 'Spindle 10A.', model: 'MF-DRWG-YHM-003', brand: 'YHM', category: 'Mechanical',
  max: 4, min: 1, unit: 'PCS', stock: 12, unit_price: 11141.26, currency: 'THB', supplier: 'ABC',
  price_updated_at: '2026-11-01', price_remark: 'quote', drawing_url: 'https://x/drawing'
};
const f = build(src);
assert.strictEqual(f.mName, 'Spindle 10A.');
assert.strictEqual(f.mModel, 'MF-DRWG-YHM-003');
assert.strictEqual(f.mBrand, 'YHM');
assert.strictEqual(f.mMax, '4');
assert.strictEqual(f.mMin, '1');
assert.strictEqual(f.mUnitPrice, '11141.26');
assert.strictEqual(f.mSupplier, 'ABC');
assert.strictEqual(f.mStock, '0', 'ยอดคงเหลือต้องเริ่ม 0 ไม่คัดลอกจากต้นแบบ');
assert(!('mNo' in f), 'ห้ามคัดลอกรหัส NO — ต้องรันเลขใหม่ กันไปทับรายการเดิม');
assert(!('mDrawingUrl' in f), 'ห้ามคัดลอก Drawing');
assert.strictEqual(build({}).mCurrency, 'THB');
assert.strictEqual(build({ max: 0 }).mMax, '0', 'ค่า 0 ต้องไม่หาย');

// ── รูปหลัก: ใช้รูปต้นแบบถ้าไม่ได้เลือกไฟล์ใหม่ ──
const applyImg = new Function(grab('applyManageCopyImage') + '\nreturn applyManageCopyImage;')();
const copySrc = { image_main_url: 'https://drive/img1', image_main_file_id: 'FILE1' };
let p = applyImg({ image_main_url: '' }, copySrc, false);
assert.strictEqual(p.image_main_url, 'https://drive/img1');
assert.strictEqual(p.image_main, 'https://drive/img1');
assert.strictEqual(p.photo, 'https://drive/img1');
assert.strictEqual(p.image_main_file_id, 'FILE1');
p = applyImg({ image_main_url: '' }, copySrc, true);
assert.strictEqual(p.image_main_url, '', 'เลือกไฟล์ใหม่ต้องใช้รูปใหม่ ไม่ใช่รูปต้นแบบ');
p = applyImg({ image_main_url: '' }, null, false);
assert.strictEqual(p.image_main_url, '', 'ไม่ได้อยู่โหมดคัดลอกต้องไม่ใส่รูป');

const submit = grab('_doSubmitManageItem');
assert(submit.includes('applyManageCopyImage(payload, manageCopySource, !!mainFile);'), 'ตอนบันทึกต้องใส่รูปต้นแบบ');

// ── เปิดหน้าเพิ่มรายการ: รันเลข NO ใหม่เสมอ + ล้างโหมดคัดลอกเมื่อฟอร์มถูกล้าง ──
const open = grab('openCopyItemToManage');
assert(open.includes('applyAutoManageNo(true)'), 'ต้องรันเลข NO ใหม่');
assert(open.includes("hasPermission('manage_items')"), 'ต้องเช็คสิทธิ์เพิ่มรายการ');
assert(html.includes("manageForm.addEventListener('reset', clearManageCopySource);"), 'ล้างฟอร์มแล้วต้องจบโหมดคัดลอก');

console.log('copy-item-to-manage: ok');

// ── ปุ่มคัดลอกในหน้าดูรายละเอียดด้วย ──
assert(html.includes('id="detailCopyItemBtn"'), 'ต้องมีปุ่มคัดลอกในหน้าดูรายละเอียด');
assert(html.includes("openCopyItemToManage(currentDetailModalItem)"), 'ปุ่มในหน้ารายละเอียดต้องคัดลอกรายการที่เปิดดูอยู่');
assert(/detailCopyItemBtn\.classList\.toggle\('hidden', !hasPermission\('manage_items'\)\)/.test(grab('openDetailModal')), 'ปุ่มโชว์เฉพาะคนที่มีสิทธิ์เพิ่มรายการ');
assert(open.includes('closeDetailModal()'), 'กดคัดลอกแล้วต้องปิดหน้ารายละเอียด');
console.log('copy-item-to-manage (detail): ok');

// ── ปุ่มคัดลอกบนการ์ดหน้า Stock (เดสก์ท็อป + มือถือ) — เฉพาะคนที่มีสิทธิ์เพิ่มรายการ ──
assert(/canManageItems \? '<button data-copy-key="' \+ itemKey/.test(html), 'การ์ดเดสก์ท็อปต้องมีปุ่มคัดลอก');
assert(html.includes("querySelectorAll('[data-copy-key]')") && html.includes("openCopyItemToManage(f)"), 'ปุ่มบนการ์ดเดสก์ท็อปต้องผูกกับ openCopyItemToManage');
assert(/canManageItems \? '<button data-mobile-copy-key="' \+ itemKey/.test(html), 'การ์ดมือถือต้องมีปุ่มคัดลอก');
assert(html.includes("closest('[data-mobile-copy-key]')") && html.includes('openCopyItemToManage(copyFound)'), 'ปุ่มบนการ์ดมือถือต้องผูกกับ openCopyItemToManage');
console.log('copy-item-to-manage (card): ok');
