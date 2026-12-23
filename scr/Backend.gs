// =============================
// CONFIG
// =============================
var SPARE_APP_CONFIG = this.SPARE_APP_CONFIG || {};
SPARE_APP_CONFIG.readSheetName = SPARE_APP_CONFIG.readSheetName || 'Main List Stock';
SPARE_APP_CONFIG.writeSheetName = SPARE_APP_CONFIG.writeSheetName || 'Log';
SPARE_APP_CONFIG.usersSheetName = SPARE_APP_CONFIG.usersSheetName || 'Users';
SPARE_APP_CONFIG.requestSheetName = SPARE_APP_CONFIG.requestSheetName || 'OrderRequests';
SPARE_APP_CONFIG.purchaseHistorySheetName = SPARE_APP_CONFIG.purchaseHistorySheetName || 'PurchaseHistory';
SPARE_APP_CONFIG.purchaseHistoryAuditSheetName = SPARE_APP_CONFIG.purchaseHistoryAuditSheetName || 'PurchaseHistoryLog';
SPARE_APP_CONFIG.purchaseHistoryImportLogSheetName = SPARE_APP_CONFIG.purchaseHistoryImportLogSheetName || 'PurchaseHistoryImportLog';
SPARE_APP_CONFIG.productionVolumeSheetName = SPARE_APP_CONFIG.productionVolumeSheetName || 'ProductionVolume';
SPARE_APP_CONFIG.productionCostConfigSheetName = SPARE_APP_CONFIG.productionCostConfigSheetName || 'ProductionCostConfig';
SPARE_APP_CONFIG.machinesSheetName = SPARE_APP_CONFIG.machinesSheetName || 'Machines';
// สถานะเครื่องจักร — MachineStatus เก็บ "สถานะล่าสุด" 1 แถวต่อ 1 เครื่อง (อ่านเร็ว โชว์การ์ดได้ทันที)
// ส่วน MachineStatusLog เก็บทุกครั้งที่เปลี่ยนสถานะ ใช้ทำ Timeline และสถิติชั่วโมงเครื่องหยุด
SPARE_APP_CONFIG.machineStatusSheetName = SPARE_APP_CONFIG.machineStatusSheetName || 'MachineStatus';
SPARE_APP_CONFIG.machineStatusLogSheetName = SPARE_APP_CONFIG.machineStatusLogSheetName || 'MachineStatusLog';
// ทะเบียนการแก้ไขข้อมูลอะไหล่ — เดิมการแก้ Min/Max/ราคา/ยอดคงเหลือ เขียนทับชีตเงียบๆ
// ไม่มีร่องรอยเลย (ต่างจาก PR / Purchase History / นับสต็อก ที่มี audit ครบ)
// ใครลด Min จาก 10 เหลือ 2 แล้วของไม่เคยขึ้นเตือนอีก ก็ไล่ไม่ได้ว่าใครทำเมื่อไหร่
SPARE_APP_CONFIG.itemAuditSheetName = SPARE_APP_CONFIG.itemAuditSheetName || 'ItemAudit';
// ค่าใช้จ่ายสิ้นเปลือง — ของจิปาถะที่ซื้อนอกระบบอะไหล่ (น็อตทั่วไป เครื่องมือช่าง วัสดุสิ้นเปลือง)
// ตัดเป็นค่าใช้จ่ายทันทีวันที่ซื้อ ไม่เข้าสต็อก ไม่มี flow รับเข้า/เบิกออก จึงไม่ซ้ำกับยอดเบิก
// ที่ Dashboard คำนวณจาก Log — ดู getMiscExpenses() และ fccMiscExpenseRows() ฝั่งเว็บ
SPARE_APP_CONFIG.miscExpenseSheetName = SPARE_APP_CONFIG.miscExpenseSheetName || 'MiscExpenses';
SPARE_APP_CONFIG.miscExpenseAuditSheetName = SPARE_APP_CONFIG.miscExpenseAuditSheetName || 'MiscExpenseLog';
// คลังของสิ้นเปลือง (ฟิตติ้ง/น็อต/สตัด/เทป/ถุงมือ) — มียอดคงเหลือจริง เบิกแล้วตัดทันที ดู withdrawConsumables()
SPARE_APP_CONFIG.consumableSheetName = SPARE_APP_CONFIG.consumableSheetName || 'Consumables';
SPARE_APP_CONFIG.consumableLogSheetName = SPARE_APP_CONFIG.consumableLogSheetName || 'ConsumableLog';
// ทะเบียนชิ้น (Part Tag) — ตอนเบิกออก ระบบออก "เลขประจำชิ้น" วิ่งให้อัตโนมัติ 1 เลขต่อ 1 ชิ้น
// เพื่อให้ตามได้ว่าชิ้นนั้นออกไปวันไหน ใครเบิก ใส่เครื่องไหน และตอนนี้สถานะอะไร
// PartTagConfig = ตั้งค่าว่า Category ไหนต้องออกเลข (บังคับเฉพาะบางประเภท) และใช้ prefix อะไร
SPARE_APP_CONFIG.partTagsSheetName = SPARE_APP_CONFIG.partTagsSheetName || 'PartTags';
// กลุ่มแท็ก (เช่น "Stripper Cutter") — เครื่องมือเฉพาะกลุ่มไม่ใช่ทุกชิ้นใน Category เดียวกัน
// จึงตั้งค่าเป็นระดับ "กลุ่มที่เลือกทีละชิ้น" แทนที่จะผูกกับ Category ทั้งหมด
SPARE_APP_CONFIG.partTagGroupsSheetName = SPARE_APP_CONFIG.partTagGroupsSheetName || 'PartTagGroups';
SPARE_APP_CONFIG.partTagGroupItemsSheetName = SPARE_APP_CONFIG.partTagGroupItemsSheetName || 'PartTagGroupItems';
// กันเคสเบิกทีเดียวจำนวนมากแล้วสร้างแถวทะเบียนระเบิด — เกินนี้จะไม่ออกเลขให้และแจ้งกลับไป
SPARE_APP_CONFIG.partTagMaxPerTransaction = SPARE_APP_CONFIG.partTagMaxPerTransaction || 50;
// Purchase Request (PR) — ระบบอนุมัติก่อนปริ้น (Header/Lines/Audit แยกชีท)
SPARE_APP_CONFIG.prHeaderSheetName = SPARE_APP_CONFIG.prHeaderSheetName || 'PRHeaders';
SPARE_APP_CONFIG.prLinesSheetName = SPARE_APP_CONFIG.prLinesSheetName || 'PRLines';
SPARE_APP_CONFIG.prAuditSheetName = SPARE_APP_CONFIG.prAuditSheetName || 'PRAudit';
// ใบรับของ (Goods Receipt) — ทุกครั้งที่รับเข้าตาม PR (หรือ Admin รับโดยไม่มี PR) บันทึกที่นี่
SPARE_APP_CONFIG.grLogSheetName = SPARE_APP_CONFIG.grLogSheetName || 'GRLog';
// ชีตติดตามยอดผลิตของแต่ละไลน์ (Google Sheet คนละไฟล์กับสเปรดชีตอะไหล่) — ถ้าตั้งค่าไว้ ระบบจะดึง
// ยอดผลิตจริงมาคำนวณอัตโนมัติแทนการกรอกมือ ต้องให้บัญชีที่รัน Apps Script นี้มีสิทธิ์ View ไฟล์
// ปลายทางด้วย ไม่งั้นจะ fallback ไปใช้ค่าที่กรอกมือแทนเงียบๆ
// รูปแบบค่า: string = spreadsheet id (ใช้ค่า default sheet/คอลัมน์แบบ Lug&Screw) หรือ object
// { id, sheet, dateCol, qtyCol, [modelCol] } เพื่อระบุชื่อชีต/คอลัมน์เอง (แต่ละไลน์โครงสร้างต่างกัน)
// modelCol (ถ้ามี) = คอลัมน์รุ่นสินค้า สำหรับไลน์ที่ราคาต่างกันตาม Model เช่น H9 — เก็บ breakdown
// รายรุ่นไว้คำนวณมูลค่าผลิตแบบต่อรุ่นภายหลัง
SPARE_APP_CONFIG.productionLogSources = SPARE_APP_CONFIG.productionLogSources || {
  'Lug&Screw': { id: '1Xx2XEGtT-KbnvVP_9gzkW9kuyFUBpj1H-oIsT3zUx1U', sheet: 'ProductionLog', dateCol: 'Date', qtyCol: 'ActualQty', modelCol: 'ProductCode' },
  // altQtyCol = คอลัมน์ยอดสำรอง (Actual Scan) — ต่อแถว เอาค่ามากสุดระหว่าง Actual กับ Actual Scan
  // (ห้ามบวกกัน เพราะเป็นยอดงานเดียวกันที่บันทึกซ้ำ 2 ทาง ไม่ใช่ยอดคนละก้อน)
  'H9': { id: '1PYcAatoJ4QX28uQ_LF8dDC6oTiMWbfPs5TZDfGJVa4U', sheet: 'Plan', dateCol: 'Date วันที่', qtyCol: 'Actual', altQtyCol: 'Actual Scan', modelCol: 'Order model' },
  'Coil Winding': { id: '11NGAEXnTZIXMseO_0vfA-yRWxBXEiWpNkCIdIQq2ftQ', sheet: 'Production_Data', dateCol: 'Date', qtyCol: 'FG', modelCol: 'Product' },
  // Arc Chute (ไฟล์ Assembly-M-C-Management) — แถว ActualQty ติดลบคือบันทึกงานเสีย ระบบข้ามให้เอง
  // priceSheet = ชีตราคาในไฟล์ต้นทางเอง ใช้เมื่อชีตราคากลางจับคู่รุ่นไม่ได้ (ชีตกลางยังไม่มีรุ่น Arc Chute ครบ)
  'Arc Chute': { id: '1tz5Unlu2W5Zz5AUCfD1vBTdyj-FPLzOpEaUibOyhcfM', sheet: 'ProductionLog', dateCol: 'Date', qtyCol: 'ActualQty', modelCol: 'ProductCode', priceSheet: 'Products', priceSpecCol: 'ProductCode', priceCol: 'UnitPrice' }
};
// ชีตราคาต่อชิ้นล่าสุด (ทุกไลน์รวมกัน) — ใช้จับคู่กับ Model ของแต่ละไลน์เพื่อคำนวณมูลค่าผลิต
// อัตโนมัติ ไม่ต้องกรอกราคาเอง ชื่อรหัสรุ่นในชีตนี้อาจไม่ตรงกับชีตผลิตเป๊ะ (เช่น H9 ในชีตผลิต
// ไม่มี "-S" ต่อท้าย, Coil มี " (10A)" ต่อท้าย) — matchModelPrice() จัดการความต่างเหล่านี้
SPARE_APP_CONFIG.unitPriceSource = SPARE_APP_CONFIG.unitPriceSource || {
  id: '1yFmVV3qJmCyKGzlRUZ99vlfhps-WGZ9ehSM87dMDFlE',
  sheet: 'Unit Price Latest',
  specCol: 'Specification (รหัสรุ่น)',
  priceCol: 'Unit Price (Latest)'
};
SPARE_APP_CONFIG.sessionDurationMs = SPARE_APP_CONFIG.sessionDurationMs || (7 * 24 * 60 * 60 * 1000);
SPARE_APP_CONFIG.sessionRefreshThresholdMs = SPARE_APP_CONFIG.sessionRefreshThresholdMs || (24 * 60 * 60 * 1000);
var SESSION_PROPERTY_PREFIX = 'spare_session::';
var LOG_HEADERS = ['Timestamp', 'Type', 'Process', 'Category', 'Part Name', 'Model', 'Brand', 'Qty', 'Unit', 'By', 'Part No', 'Stock Before', 'Stock After', 'Reason', 'Reason Remark', 'Machine'];
var USER_HEADERS = ['username', 'password', 'role', 'is_active', 'permissions_json', 'session_token', 'session_expiry'];
// client_uid = กุญแจกันซ้ำที่ฝั่งเว็บสร้างขึ้นต่อ 1 คำขอ ส่งซ้ำกี่รอบก็ใช้ค่าเดิม
// ใช้เช็คว่าคำขอใบนี้เคยบันทึกไปแล้วหรือยัง (เคสเน็ตหลุดตอนรับคำตอบ แต่ของเข้าชีตแล้ว)
var ORDER_REQUEST_HEADERS = ['request_id', 'requested_date', 'requested_by', 'requester_role', 'item_id', 'item_name', 'model', 'brand', 'category', 'line', 'current_stock', 'min', 'max', 'request_qty', 'priority', 'reason', 'expected_use_date', 'remark', 'attachment_url', 'status', 'admin_comment', 'approved_by', 'approved_date', 'converted_pr_id', 'updated_at', 'unit', 'unit_price', 'currency', 'client_uid'];
var ORDER_REQUEST_STATUSES = ['Pending', 'Approved', 'Rejected', 'On Hold', 'Converted to PR', 'Purchased', 'Received', 'Closed'];
var PURCHASE_HISTORY_HEADERS = ['History ID', 'Request ID', 'Source', 'Requested Date', 'Month', 'Line', 'Part ID', 'Part Name', 'Brand', 'Model / Part No.', 'Qty Ordered', 'Unit', 'Unit Price', 'Currency', 'Total Amount', 'Requested By', 'Status', 'Ordered Date', 'Received Date', 'Received Qty', 'Updated By', 'Remark', 'Deleted', 'Created At', 'Updated At', 'Import Batch ID', 'Source File Name', 'Source File Hash', 'Price Status', 'Created By', 'Request Period', 'Attachment URL', 'Attachment Name'];
var PURCHASE_HISTORY_AUDIT_HEADERS = ['Date Time', 'User', 'History ID', 'Action Type', 'Old Value', 'New Value', 'Reason'];
var PURCHASE_HISTORY_IMPORT_LOG_HEADERS = ['Import Batch ID', 'File Name', 'Imported By', 'Imported At', 'Total Rows Detected', 'Imported Rows', 'Skipped Duplicate Rows', 'Review Required Rows'];
var PURCHASE_HISTORY_STATUSES = ['Requested', 'PR Created', 'Ordered', 'Partial Received', 'Received', 'Cancelled'];
var PURCHASE_HISTORY_SOURCES = ['Purchase Request', 'PR Report', 'Manual', 'Auto PR'];
// ยอดผลิตรายเดือนต่อไลน์ (รวมทุกเครื่อง) — ใช้คู่กับ ProductionCostConfig เพื่อคำนวณ
// "รายจ่ายอะไหล่ / มูลค่าผลิต" เป็น % สำหรับควบคุมต้นทุนการสั่งซื้อรายเดือน
var PRODUCTION_VOLUME_HEADERS = ['Month', 'Line', 'Actual Qty', 'Updated By', 'Updated At'];
// ราคาต่อหน่วย (บาท/ชิ้น) และเป้าหมาย % ที่ต้องการควบคุมรายจ่ายอะไหล่ให้อยู่ในกรอบ ต่อไลน์
var PRODUCTION_COST_CONFIG_HEADERS = ['Line', 'Unit Price', 'Target Pct', 'Updated By', 'Updated At'];
// ค่าใช้จ่ายสิ้นเปลือง (ซื้อนอกระบบอะไหล่) — เก็บ Total Amount เป็นค่าหลักที่คนกรอกจริง
// (บนบิลร้านค้ามีแต่ยอดรวม ไม่ได้แยกราคาต่อหน่วยเสมอ) ส่วน Unit Price คิดย้อนจาก Total/Qty
var MISC_EXPENSE_HEADERS = ['Expense ID', 'Date', 'Month', 'Line', 'Category', 'Item Name', 'Qty', 'Unit', 'Unit Price', 'Total Amount', 'Vendor', 'Receipt No', 'Receipt URL', 'Paid By', 'Remark', 'Deleted', 'Created By', 'Created At', 'Updated By', 'Updated At', 'Bill ID'];
var MISC_EXPENSE_AUDIT_HEADERS = ['Date Time', 'User', 'Expense ID', 'Action Type', 'Old Value', 'New Value', 'Reason'];
var MISC_EXPENSE_CATEGORIES = ['น็อต/สกรู/ฮาร์ดแวร์', 'เครื่องมือช่าง', 'วัสดุสิ้นเปลือง', 'ค่าซ่อม/ค่าจ้างภายนอก', 'ค่าจัดส่ง', 'ภาษีมูลค่าเพิ่ม (VAT)', 'ส่วนลด', 'อื่นๆ'];
// 'ส่วนลด' = คูปอง/ส่วนลดท้ายบิล — แถวเดียวที่ยอดติดลบได้ (เก็บเป็นลบเสมอ ให้รวมยอดทั้งบิลตรงกับเงินที่จ่ายจริง)
var MISC_EXPENSE_DISCOUNT_CATEGORY = 'ส่วนลด';
// 'ส่วนกลาง' = ของที่ใช้ร่วมหลายไลน์ ไม่เฉลี่ยเข้าไลน์ไหน (จะเห็นเฉพาะมุมมอง "ทุกไลน์ (รวม)")
// เจตนา: ไม่ปันส่วนอัตโนมัติ เพราะตัวเลขที่เฉลี่ยเองอธิบายกับหน้างานไม่ได้ว่ามาจากไหน
var MISC_EXPENSE_LINES = ['H9', 'Arc Chute', 'Coil Winding', 'Lug&Screw', 'PIU', 'ส่วนกลาง'];
var MISC_EXPENSE_SHARED_LINE = 'ส่วนกลาง';
// คลังของสิ้นเปลือง — คอลัมน์ใหม่เพิ่มต่อท้ายเท่านั้น (โค้ดอ่านตามตำแหน่งคอลัมน์)
var CONSUMABLE_HEADERS = ['Item ID', 'Name', 'Category', 'Spec', 'Unit', 'Icon', 'Qty', 'Min', 'Max', 'Location', 'Unit Price', 'Active', 'Updated By', 'Updated At', 'Created By', 'Created At', 'Image URL'];
var CONSUMABLE_LOG_HEADERS = ['Txn ID', 'Ticket No', 'Date Time', 'Type', 'Item ID', 'Item Name', 'Category', 'Qty', 'Unit', 'Unit Price', 'Amount', 'Line', 'Machine', 'Purpose', 'Requester', 'Recorded By', 'Balance After', 'Remark'];
var CONSUMABLE_CATEGORIES = ['ฟิตติ้งลม/สายลม', 'น็อต/สกรู/แหวน', 'สตัด/เกลียว', 'เทป/กาว/ซิลิโคน', 'สายรัด/ท่อหด', 'ถุงมือ/PPE', 'น้ำมัน/สเปรย์/จารบี', 'ผ้า/ทำความสะอาด', 'ใบมีด/ดอกสว่าน', 'อื่นๆ'];
// ชุดเริ่มต้น: [ชื่อ, หมวด, สเปค, หน่วย, ไอคอน, Min, Max]
var CONSUMABLE_STARTER_KIT = [
  ['ฟิตติ้งตรง เสียบสาย', 'ฟิตติ้งลม/สายลม', 'PC 6-01', 'ตัว', '🔧', 20, 100],
  ['ฟิตติ้งตรง เสียบสาย', 'ฟิตติ้งลม/สายลม', 'PC 8-02', 'ตัว', '🔧', 20, 100],
  ['ฟิตติ้งงอ 90°', 'ฟิตติ้งลม/สายลม', 'PL 6-01', 'ตัว', '↪️', 20, 100],
  ['ข้อต่อสามทาง', 'ฟิตติ้งลม/สายลม', 'PE 6', 'ตัว', '🔱', 10, 50],
  ['สายลม PU', 'ฟิตติ้งลม/สายลม', 'Ø6 mm', 'เมตร', '🌀', 20, 100],
  ['น็อตหกเหลี่ยม', 'น็อต/สกรู/แหวน', 'M6', 'ตัว', '🔩', 100, 500],
  ['น็อตหกเหลี่ยม', 'น็อต/สกรู/แหวน', 'M8', 'ตัว', '🔩', 100, 500],
  ['สกรูหัวจม', 'น็อต/สกรู/แหวน', 'M5 x 12', 'ตัว', '🪛', 100, 500],
  ['แหวนอีแปะ', 'น็อต/สกรู/แหวน', 'M6', 'ตัว', '⭕', 100, 500],
  ['แหวนสปริง', 'น็อต/สกรู/แหวน', 'M8', 'ตัว', '➰', 100, 500],
  ['สตัดเกลียวตลอด', 'สตัด/เกลียว', 'M8 x 1 m', 'เส้น', '📏', 5, 20],
  ['สตัดสองหัว', 'สตัด/เกลียว', 'M10 x 50', 'ตัว', '🔗', 10, 50],
  ['เทปพันเกลียว', 'เทป/กาว/ซิลิโคน', '12 mm', 'ม้วน', '🧻', 10, 40],
  ['เทปพันสายไฟ', 'เทป/กาว/ซิลิโคน', 'ดำ', 'ม้วน', '⚫', 10, 40],
  ['น้ำยาล็อกเกลียว', 'เทป/กาว/ซิลิโคน', 'Loctite 243', 'หลอด', '🧪', 2, 10],
  ['เคเบิ้ลไทร์', 'สายรัด/ท่อหด', '4 นิ้ว', 'ถุง', '🎗️', 5, 20],
  ['ท่อหด', 'สายรัด/ท่อหด', 'Ø6 mm', 'เมตร', '🧵', 10, 50],
  ['ถุงมือผ้า', 'ถุงมือ/PPE', 'ฟรีไซซ์', 'คู่', '🧤', 50, 200],
  ['ที่อุดหู', 'ถุงมือ/PPE', 'โฟม', 'คู่', '🦻', 50, 200],
  ['สเปรย์หล่อลื่นกันสนิม', 'น้ำมัน/สเปรย์/จารบี', 'WD-40', 'กระป๋อง', '🧴', 5, 20],
  ['จารบี', 'น้ำมัน/สเปรย์/จารบี', 'ทนร้อน', 'หลอด', '🛢️', 3, 12],
  ['ผ้าเช็ดเครื่อง', 'ผ้า/ทำความสะอาด', 'คละสี', 'กก.', '🧽', 5, 20],
  ['ดอกสว่าน HSS', 'ใบมีด/ดอกสว่าน', 'Ø5 mm', 'ดอก', '🪚', 5, 20],
  ['ใบตัดเหล็ก', 'ใบมีด/ดอกสว่าน', '4 นิ้ว', 'ใบ', '💿', 10, 40]
];
// เครื่องจักรของแต่ละไลน์ (master list ให้ Admin กรอกเอง) — อะไหล่แต่ละชิ้นผูกได้หลายเครื่องจักร
// โดยเก็บชื่อเครื่องจักรแบบ comma-separated ไว้ในคอลัมน์ "Machines" ของชีตอะไหล่แต่ละไลน์
var MACHINE_HEADERS = ['Machine ID', 'Line', 'Machine Name', 'Active', 'Created By', 'Created At', 'Updated By', 'Updated At'];
// สถานะเครื่องจักร: running = ทำงาน, degraded = รันได้บางส่วน (ยังผลิตได้แต่ไม่เต็ม รออะไหล่บางตัว),
// maintenance = ซ่อมบำรุง, stopped = หยุด, waiting_parts = รออะไหล่
// Case ID ผูก "ช่วงที่เครื่องไม่ได้เดินเต็มกำลัง" ตั้งแต่เริ่มมีปัญหาจนกลับมาทำงานปกติ
// (รันบางส่วน → หยุด → ซ่อม กลางทางก็ยังเป็นเคสเดิม)
// คอลัมน์ใหม่ต่อท้ายเสมอ (Impact JSON) — ชีตเดิมที่สร้างไว้แล้วจะถูกเติมหัวคอลัมน์ให้เอง ตำแหน่งเดิมไม่ขยับ
var MACHINE_STATUS_HEADERS = ['Machine ID', 'Line', 'Machine Name', 'Status', 'Reason Type', 'Parts JSON', 'Comment', 'PR Ref', 'Since', 'Case ID', 'Updated By', 'Updated At', 'Impact JSON'];
var MACHINE_STATUS_LOG_HEADERS = ['Log ID', 'Case ID', 'Machine ID', 'Line', 'Machine Name', 'From Status', 'To Status', 'Reason Type', 'Parts JSON', 'Comment', 'PR Ref', 'Changed By', 'Changed At', 'Prev Duration Min', 'Impact JSON'];
var MACHINE_STATUS_KEYS = ['running', 'degraded', 'maintenance', 'stopped', 'waiting_parts'];
// ผลกระทบของ "รันได้บางส่วน": slow = กำลังผลิตลด (ใส่ % ได้), partial_models = ทำได้บางรุ่น,
// workaround = ใช้ของแก้ขัดชั่วคราว, at_risk = เสี่ยงหยุดถ้าไม่เปลี่ยนภายในวันที่กำหนด
var MACHINE_IMPACT_KEYS = ['slow', 'partial_models', 'workaround', 'at_risk'];
var MACHINE_REASON_KEYS = ['spare_part', 'breakdown', 'no_job', 'other'];
var MACHINE_STATUS_MAX_PARTS = 15;
var ITEM_AUDIT_HEADERS = ['Date Time', 'User', 'Role', 'Sheet Name', 'NO', 'Part Name', 'Model', 'Action Type', 'Changed Fields', 'Old Values', 'New Values'];
// เก็บเฉพาะฟิลด์ที่มีผลต่อการควบคุม (ตัวเลข/ข้อมูลที่ใช้ตัดสินใจสั่งซื้อ) — ไม่เก็บ URL รูป/ไฟล์แนบ
// เพราะพวกนั้นตามรอยได้จาก Drive อยู่แล้ว และจะทำให้ log รกจนอ่านของสำคัญไม่เจอ
var ITEM_AUDIT_FIELDS = ['name', 'model', 'line', 'location', 'category', 'brand', 'unit', 'min', 'max', 'stock', 'unit_price', 'currency', 'supplier', 'price_remark', 'coil_size', 'machines', 'drawing_status', 'drawing_revision'];
var ITEM_AUDIT_FIELD_LABELS = {
  name: 'ชื่อรายการ', model: 'รุ่น/Part No.', line: 'ไลน์', location: 'ตำแหน่งเก็บ', category: 'หมวด',
  brand: 'ยี่ห้อ', unit: 'หน่วย', min: 'Min', max: 'Max', stock: 'ยอดคงเหลือ', unit_price: 'ราคาต่อหน่วย',
  currency: 'สกุลเงิน', supplier: 'ผู้ขาย', price_remark: 'หมายเหตุราคา', coil_size: 'Coil Size',
  machines: 'เครื่องจักร', drawing_status: 'สถานะ Drawing', drawing_revision: 'Drawing Rev'
};
// Log Ref = timestamp ของแถว Log ที่ออกเลขนี้ ใช้ผูกกลับเพื่อลบเลขทิ้งตอน "คืนรายการ"
var PART_TAG_HEADERS = ['Tag No', 'Part No', 'Part Name', 'Model', 'Category', 'Line', 'Sheet Name', 'Unit', 'Machine', 'Reason', 'Issued At', 'Issued By', 'Status', 'Status At', 'Status By', 'Remark', 'Installed At', 'Removed At', 'Log Ref'];
var PART_TAG_GROUP_HEADERS = ['Group ID', 'Group Name', 'Prefix', 'Start Number', 'Digits', 'Active', 'Created By', 'Created At', 'Updated By', 'Updated At'];
var PART_TAG_GROUP_ITEM_HEADERS = ['Group ID', 'Part No', 'Sheet Name', 'Model', 'Part Name', 'Category', 'Added By', 'Added At'];
// สถานะของชิ้น — ใช้คำเดียวกับ CWM System ที่หน้างานใช้อยู่ (ติดตั้ง → ถอด)
// 'รอติดตั้ง' ยังคงไว้ให้แก้ย้อนหลังได้ แต่ไม่ใช่ค่าเริ่มต้นแล้ว: ตอนนี้บังคับเลือกเครื่อง
// ตั้งแต่ตอนเบิก จึงถือว่าเบิกไปติดตั้งเลย (ดู PART_TAG_STATUS_ON_ISSUE)
var PART_TAG_STATUSES = ['รอติดตั้ง', 'ติดตั้งแล้ว', 'ถอดแล้ว', 'ชำรุด/ทิ้ง', 'คืนคลัง'];
var PART_TAG_STATUS_INSTALLED = 'ติดตั้งแล้ว';
var PART_TAG_STATUS_REMOVED = 'ถอดแล้ว';
var PART_TAG_STATUS_ON_ISSUE = PART_TAG_STATUS_INSTALLED;
// Purchase Request (PR) schema — เก็บ qty_requested (ล็อก) แยกจาก qty_approved (หัวหน้าแก้ได้)
// คอลัมน์ต่อท้าย (gr_tracked ...) ใช้กับระบบ PR → GR — ชีทเดิมถูกเติมคอลัมน์ให้แบบ additive
var PR_HEADER_HEADERS = ['pr_id', 'status', 'created_by', 'created_at', 'line', 'dept', 'item_count', 'total_amount', 'approved_by', 'approved_at', 'reject_reason', 'updated_at', 'assigned_to', 'budget_snapshot_html', 'gr_tracked', 'ordered_by', 'ordered_at', 'po_no', 'vendor', 'closed_at', 'close_reason', 'attachments_json'];
var PR_LINE_HEADERS = ['pr_id', 'line_no', 'part_no', 'part_name', 'model', 'brand', 'category', 'unit', 'qty_requested', 'qty_approved', 'unit_price', 'remark', 'image_url', 'qty_received', 'line_status', 'close_reason'];
var PR_AUDIT_HEADERS = ['timestamp', 'pr_id', 'action', 'actor', 'line', 'old_qty', 'new_qty', 'detail'];
// APPROVED → ORDERED (สั่งซื้อแล้ว) → PARTIAL (รับบางส่วน) → RECEIVED (รับครบ) / CLOSED (ปิดยอดค้าง)
var PR_STATUSES = ['DRAFT', 'PENDING', 'APPROVED', 'REJECTED', 'ORDERED', 'PARTIAL', 'RECEIVED', 'CLOSED', 'CANCELLED'];
var GR_LOG_HEADERS = ['gr_id', 'received_at', 'pr_id', 'line_no', 'part_no', 'part_name', 'model', 'brand', 'line', 'sheet_name', 'qty', 'unit', 'unit_price', 'amount', 'over_qty', 'received_by', 'no_pr_reason', 'log_ref', 'status', 'remark'];
var STOCK_LOCATION_SHEETS = ['Main List Stock', 'Stock for MC', 'Standard Spare part', 'Arc chut', 'Common Gv.2', 'Gv.2 (6 plate)', 'Gv.2 (9 plate)', 'Coil Winding', 'Lug&Screw', 'PIU'];
var DRIVE_ROOT_FOLDER_ID = '1XWO5rGpku35gSTMAh4HDOCHa6GJIkoS3';
var DRAWING_STATUS_OPTIONS = ['Available', 'Missing', 'Not Required', 'Access Required'];
var PART_ATTACHMENT_COLUMNS = [
  // Photo is already stored in existing image_main/image_main_url columns.
  // Do not create another Photo URL column because it duplicates current image columns.
  { label: 'Drawing URL', aliases: ['drawingurl', 'drawing_url'] },
  { label: 'Drawing File Name', aliases: ['drawingfilename', 'drawing_file_name'] },
  { label: 'Drawing Revision', aliases: ['drawingrevision', 'drawingrev', 'drawing_revision', 'drawing_rev'] },
  { label: 'Drawing Status', aliases: ['drawingstatus', 'drawing_status'] },
  { label: 'Datasheet URL', aliases: ['datasheeturl', 'datasheet_url'] },
  { label: 'Quotation URL', aliases: ['quotationurl', 'quotation_url'] }
];

function normalizeDrawingStatusValue(value) {
  var raw = String(value || '').trim();
  var normalized = raw.toLowerCase();
  if (normalized === 'available') return 'Available';
  if (normalized === 'missing' || normalized === 'not available') return 'Missing';
  if (normalized === 'not required' || normalized === 'n/a' || normalized === 'na') return 'Not Required';
  if (normalized === 'access required' || normalized === 'pending update' || normalized === 'pending') return 'Access Required';
  return raw;
}

// =============================
// HELPERS
// =============================

function buildErrorResponse(err) {
  var msg = err && err.message ? String(err.message) : String(err || 'Unknown error');
  var lower = msg.toLowerCase();
  var isDriveAuth = lower.indexOf('ไม่ได้รับอนุญาต') > -1 ||
    lower.indexOf('authorization') > -1 ||
    lower.indexOf('googleapis.com/auth/drive') > -1;
  var isDriveServiceError = lower.indexOf('ข้อผิดพลาดของบริการ: ไดรฟ์') > -1 ||
    lower.indexOf('service error: drive') > -1 ||
    lower.indexOf('drive_service_error') > -1 ||
    lower.indexOf('internal error encountered') > -1;

  if (isDriveAuth) {
    return {
      status: 'error',
      errorCode: 'DRIVE_AUTH_REQUIRED',
      message: 'ยังไม่ได้อนุญาตสิทธิ์ Google Drive ให้ Apps Script (DRIVE_AUTH_REQUIRED). กรุณาเปิด Apps Script แล้ว Run ฟังก์ชันที่ใช้ DriveApp 1 ครั้งเพื่ออนุญาตสิทธิ์ จากนั้น Deploy เว็บแอปใหม่และลองอีกครั้ง',
      detail: msg
    };
  }
  if (isDriveServiceError) {
    return {
      status: 'error',
      errorCode: 'DRIVE_SERVICE_ERROR',
      message: 'ระบบ Google Drive ขัดข้องชั่วคราว (DRIVE_SERVICE_ERROR) กรุณาลองอัปโหลดใหม่อีกครั้ง',
      detail: msg
    };
  }

  return {
    status: 'error',
    errorCode: err && err.code ? String(err.code) : '',
    message: msg
  };
}

function normalizeHeaderName(header) {
  return String(header || '')
    .toLowerCase()
    .replace(/\s+/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function buildHeaderIndexMap(headers) {
  var map = {};
  for (var i = 0; i < headers.length; i += 1) {
    map[normalizeHeaderName(headers[i])] = i;
  }
  return map;
}

function getLocationOverrideKey(sheetName, noValue) {
  return 'location_override::' + String(sheetName || '').trim() + '::' + String(noValue || '').trim();
}

function setLocationOverride(sheetName, noValue, locationValue) {
  var props = PropertiesService.getScriptProperties();
  var key = getLocationOverrideKey(sheetName, noValue);
  var normalized = String(locationValue || '').trim();
  if (!normalized || normalized === '-') {
    props.deleteProperty(key);
    return;
  }
  props.setProperty(key, normalized);
}

// รูปแบบ Location เดียวกับหน้าเว็บ: ช่องว่างซ้อน → ตัวเดียว, ตัดหัวท้าย, ตัวพิมพ์ใหญ่
function normalizeLocationText(value) {
  return String(value === undefined || value === null ? '' : value).replace(/\s+/g, ' ').trim().toUpperCase();
}

// ชีตคือที่เก็บ Location ตัวจริง — ค่าใน Script Properties (override รุ่นเก่า) ใช้เป็นตัวสำรอง
// เฉพาะแถวที่ช่อง Location ในชีตยังว่างเท่านั้น ไม่งั้นแก้ Location ในชีตตรงๆ จะไม่มีผล
function resolveItemLocation(sheetValue, overrideValue) {
  var fromSheet = String(sheetValue === undefined || sheetValue === null ? '' : sheetValue).trim();
  if (fromSheet && fromSheet !== '-') return fromSheet;
  var fromOverride = String(overrideValue || '').trim();
  return fromOverride || fromSheet || '-';
}

function ensureLocationColumnForSheet(sheetName) {
  var targetSheet = String(sheetName || '').trim();
  if (!targetSheet) return;
  var ctx = getMainSheetContext(targetSheet);
  ensureColumnInContext(ctx, 'Location', ['location', 'jrlocation']);
}

function ensureLocationColumnsForAllKnownSheets() {
  var candidates = [SPARE_APP_CONFIG.readSheetName].concat(STOCK_LOCATION_SHEETS);
  var uniqueSheets = Array.from(new Set(candidates.filter(function(name) { return !!String(name || '').trim(); })));
  uniqueSheets.forEach(function(sheetName) {
    try {
      ensureLocationColumnForSheet(sheetName);
    } catch (err) {
      Logger.log('ensureLocationColumnsForAllKnownSheets warning [' + sheetName + ']: ' + (err && err.message ? err.message : err));
    }
  });
}

// ── จัด Location ตามหมวด (ไลน์ × หมวด → ช่องเก็บ) ──────────────────────────────
// แต่ละไลน์มีชั้นอะไหล่ 3 ช่อง แยกตามหมวด Pneumatic / Electrical / Mechanical
// ชีต → ไลน์ ต้องตรงกับ LINE_SHEET_OPTIONS ฝั่งหน้าเว็บ
var LOCATION_PLAN_BY_LINE = {
  'H9': {
    sheets: ['Main List Stock', 'Stock for MC'],
    locations: { pneumatic: 'SP-H9-A4-01', electrical: 'SP-H9-A4-02', mechanical: 'SP-H9-A4-03' }
  },
  'Arc Chute': {
    sheets: ['Standard Spare part', 'Arc chut', 'Common Gv.2', 'Gv.2 (6 plate)', 'Gv.2 (9 plate)'],
    locations: { electrical: 'SP-AC-A3-01', pneumatic: 'SP-AC-A3-02', mechanical: 'SP-AC-A3-03' }
  },
  'Lug&Screw': {
    sheets: ['Lug&Screw'],
    locations: { electrical: 'SP-LS-A2-01', pneumatic: 'SP-LS-A2-02', mechanical: 'SP-LS-A2-03' }
  },
  'Coil Winding': {
    sheets: ['Coil Winding'],
    locations: { mechanical: 'SP-CL-A1-01', electrical: 'SP-CL-A1-02', pneumatic: 'SP-CL-A1-03' }
  },
  // PIU (Busway Plug-in Unit) — ยังไม่ได้กำหนดชั้นเก็บอะไหล่ ใส่ locations เมื่อหน้างานจัดชั้นแล้ว
  // (ทั้งที่นี่และ LOCATION_PLAN_BY_LINE ฝั่งหน้าเว็บ) ระหว่างนี้จัด Location อัตโนมัติจะข้ามไลน์นี้
  'PIU': {
    sheets: ['PIU'],
    locations: {}
  }
};

// หมวดในชีตพิมพ์ไม่ตรงกันบ้าง (machanical, Electric, PNEUMATIC ) — แปลงเป็นคีย์เดียว ไม่เข้าใจ = ''
function locationPlanCategoryKey(category) {
  var t = String(category || '').toLowerCase().replace(/[^a-z]/g, '');
  if (!t) return '';
  if (t.indexOf('pneumatic') === 0) return 'pneumatic';
  if (t.indexOf('electric') === 0) return 'electrical';
  if (t.indexOf('mechanical') === 0 || t.indexOf('machanical') === 0) return 'mechanical';
  return '';
}

// คำนวณว่าแถวไหนต้องได้ Location อะไร (ไม่แตะชีต — ทดสอบได้)
// rows: [{ no, name, category, location }] · keepExisting = ไม่ทับรายการที่มี Location แล้ว
function planLocationsForRows(rows, locations, keepExisting) {
  var out = { assign: [], same: 0, kept: 0, skipped: [] };
  (rows || []).forEach(function(r, index) {
    var key = locationPlanCategoryKey(r.category);
    if (!key || !locations[key]) {
      out.skipped.push({ no: r.no, name: r.name, category: String(r.category || '').trim() || '-' });
      return;
    }
    var target = locations[key];
    var current = normalizeLocationText(r.location);
    var hasCurrent = !!current && current !== '-';
    if (current === target) { out.same += 1; return; }
    if (hasCurrent && keepExisting) { out.kept += 1; return; }
    out.assign.push({ index: index, no: r.no, name: r.name, category: key, from: hasCurrent ? current : '', to: target });
  });
  return out;
}

// dryRun = แค่สรุปให้ดูก่อน · ไม่ dryRun = เขียนลงชีต (ชีตละ 1 ครั้ง) + ลงทะเบียนการแก้ไข
function bulkAssignLocationsByCategory(payload) {
  var user = requireAdminUser(payload);
  var dryRun = String(payload.dryRun) === 'true' || payload.dryRun === true;
  var keepExisting = String(payload.keepExisting) === 'true' || payload.keepExisting === true;
  var overrides = {};
  try { overrides = PropertiesService.getScriptProperties().getProperties() || {}; } catch (propsErr) {}
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var auditRows = [];
  var summary = [];
  Object.keys(LOCATION_PLAN_BY_LINE).forEach(function(lineKey) {
    var plan = LOCATION_PLAN_BY_LINE[lineKey];
    plan.sheets.forEach(function(sheetName) {
      if (!spreadsheet.getSheetByName(sheetName)) return;
      var ctx = getMainSheetContext(sheetName);
      if (!ctx.rows.length) return;
      var map = ctx.map;
      var locCol = map.location !== undefined ? map.location : map.jrlocation;
      var rows = ctx.rows.map(function(row, index) {
        var no = String(pickRowValue(row, map, ['no'], '')).trim();
        var name = String(pickRowValue(row, map, ['namedescriptions', 'name', 'description', 'partname', 'jrpartname', 'jrpartnameolderp'], '')).trim();
        // แถวว่างท้ายชีต — ไม่ใช่อะไหล่ ไม่ต้องนับ
        if (!no && !name) return { no: '', name: '', category: '__blank__', location: '' };
        var sheetLoc = locCol !== undefined ? row[locCol] : '';
        return {
          no: no || String(index + 1), name: name,
          category: pickRowValue(row, map, ['category'], ''),
          location: resolveItemLocation(sheetLoc, overrides[getLocationOverrideKey(sheetName, no || String(index + 1))] || '')
        };
      });
      var result = planLocationsForRows(rows, plan.locations, keepExisting);
      result.skipped = result.skipped.filter(function(s) { return s.category !== '__blank__'; });
      summary.push({
        line: lineKey, sheet: sheetName, assign: result.assign.length, same: result.same, kept: result.kept,
        overwrite: result.assign.filter(function(a) { return !!a.from; }).length,
        skipped: result.skipped
      });
      if (dryRun || !result.assign.length) return;
      if (locCol === undefined) {
        locCol = ensureColumnInContext(ctx, 'Location', ['location', 'jrlocation']);
        map = ctx.map;
      }
      var colValues = ctx.rows.map(function(row) { return [row[locCol] === undefined ? '' : row[locCol]]; });
      result.assign.forEach(function(a) {
        colValues[a.index][0] = a.to;
        auditRows.push([now, user.username, normalizeRole(user.role), sheetName, a.no, a.name, '', 'UPDATE',
          ITEM_AUDIT_FIELD_LABELS.location || 'location', JSON.stringify({ location: a.from }), JSON.stringify({ location: a.to })]);
        // ชีตเป็นที่เก็บเดียว — override รุ่นเก่าของแถวนี้ไม่ต้องใช้แล้ว
        if (overrides[getLocationOverrideKey(sheetName, a.no)]) setLocationOverride(sheetName, a.no, '');
      });
      ctx.sheet.getRange(ctx.headerRowIndex + 2, locCol + 1, colValues.length, 1).setValues(colValues);
      invalidateSparePartsLiteCache(sheetName);
    });
  });
  if (auditRows.length) {
    try {
      var auditSheet = getItemAuditSheet();
      auditSheet.getRange(auditSheet.getLastRow() + 1, 1, auditRows.length, auditRows[0].length).setValues(auditRows);
    } catch (auditErr) {
      Logger.log('bulkAssignLocationsByCategory audit warning: ' + (auditErr && auditErr.message ? auditErr.message : auditErr));
    }
  }
  return { status: 'success', dryRun: dryRun, keepExisting: keepExisting, plan: LOCATION_PLAN_BY_LINE, sheets: summary, written: auditRows.length };
}


function ensurePriceColumnsForSheet(sheetName) {
  var targetSheet = String(sheetName || '').trim();
  if (!targetSheet) return;
  var ctx = getMainSheetContext(targetSheet);
  ensureColumnInContext(ctx, 'Unit Price', ['unitprice', 'unit_price']);
  ensureColumnInContext(ctx, 'Currency', ['currency']);
  ensureColumnInContext(ctx, 'Supplier', ['supplier']);
  ensureColumnInContext(ctx, 'Price Updated At', ['priceupdatedat', 'price_updated_at']);
  ensureColumnInContext(ctx, 'Price Remark', ['priceremark', 'price_remark']);
}

function ensurePriceColumnsForAllKnownSheets() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var discoveredSheets = spreadsheet.getSheets().map(function(s) { return s.getName(); });
  var candidates = [SPARE_APP_CONFIG.readSheetName].concat(STOCK_LOCATION_SHEETS).concat(discoveredSheets);
  var uniqueSheets = Array.from(new Set(candidates.filter(function(name) { return !!String(name || '').trim(); })));
  uniqueSheets.forEach(function(sheetName) {
    try {
      ensurePriceColumnsForSheet(sheetName);
    } catch (err) {
      Logger.log('ensurePriceColumnsForAllKnownSheets warning [' + sheetName + ']: ' + (err && err.message ? err.message : err));
    }
  });
}

function getFirstColumnIndexByAliases(map, aliases) {
  for (var i = 0; i < aliases.length; i += 1) {
    if (map[aliases[i]] !== undefined) return map[aliases[i]];
  }
  return undefined;
}

function cleanupRedundantPhotoUrlColumn(ctx) {
  if (!ctx || !ctx.headers || !ctx.headers.length) return;
  var targetCol = getFirstColumnIndexByAliases(ctx.map, [
    'image_main_url', 'imagemainurl', 'image_main', 'imagemain', 'mainimage', 'main_image', 'sparepartsphotos', 'photo', 'imageurl', 'image'
  ]);
  if (targetCol === undefined) return;

  var redundantCols = [];
  for (var i = 0; i < ctx.headers.length; i += 1) {
    var normalized = normalizeHeaderName(ctx.headers[i]);
    if (normalized === 'photourl' && i !== targetCol) redundantCols.push(i);
  }
  if (!redundantCols.length) return;

  for (var r = 0; r < ctx.rows.length; r += 1) {
    var row = ctx.rows[r];
    for (var c = 0; c < redundantCols.length; c += 1) {
      var photoValue = row[redundantCols[c]];
      if (photoValue !== '' && photoValue !== null && photoValue !== undefined && (row[targetCol] === '' || row[targetCol] === null || row[targetCol] === undefined)) {
        ctx.sheet.getRange(ctx.headerRowIndex + 2 + r, targetCol + 1).setValue(photoValue);
        row[targetCol] = photoValue;
      }
    }
  }

  redundantCols.sort(function(a, b) { return b - a; }).forEach(function(colIndex) {
    ctx.sheet.deleteColumn(colIndex + 1);
  });
}

function ensureAttachmentColumnsForSheet(sheetName) {
  var targetSheet = String(sheetName || '').trim();
  if (!targetSheet) return;
  var ctx = getMainSheetContext(targetSheet);
  PART_ATTACHMENT_COLUMNS.forEach(function(col) {
    ensureColumnInContext(ctx, col.label, col.aliases);
  });
  cleanupRedundantPhotoUrlColumn(ctx);
}

function ensureAttachmentColumnsForAllKnownSheets() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var discoveredSheets = spreadsheet.getSheets().map(function(s) { return s.getName(); });
  var candidates = [SPARE_APP_CONFIG.readSheetName].concat(STOCK_LOCATION_SHEETS).concat(discoveredSheets);
  var uniqueSheets = Array.from(new Set(candidates.filter(function(name) { return !!String(name || '').trim(); })));
  uniqueSheets.forEach(function(sheetName) {
    try {
      ensureAttachmentColumnsForSheet(sheetName);
    } catch (err) {
      Logger.log('ensureAttachmentColumnsForAllKnownSheets warning [' + sheetName + ']: ' + (err && err.message ? err.message : err));
    }
  });
}

function pickRowValue(row, map, keys, fallbackValue) {
  for (var i = 0; i < keys.length; i += 1) {
    var idx = map[keys[i]];
    if (idx !== undefined && row[idx] !== '' && row[idx] !== null && row[idx] !== undefined) {
      return row[idx];
    }
  }
  return fallbackValue;
}


function buildDriveViewUrlFromFileId(fileId) {
  var id = String(fileId || '').trim();
  return id ? ('https://drive.google.com/uc?export=view&id=' + id) : '';
}

// รายการ getSparePartsLite cache ไว้ 300 วิ (ดู doGet) — ต้องล้าง cache ของชีตนั้นทุกครั้งที่มีการ
// แก้ไข/ลบ/ทำรายการเบิก-รับ ไม่งั้นค่าที่เพิ่งบันทึกจะไม่ขึ้นในหน้ารายการ/Detail จนกว่า cache จะหมดอายุเอง
function invalidateSparePartsLiteCache(sheetName) {
  var name = String(sheetName || '').trim();
  if (!name) return;
  try {
    CacheService.getScriptCache().remove('spare_parts_lite::' + name);
  } catch (err) {
    Logger.log('invalidateSparePartsLiteCache warning [' + name + ']: ' + (err && err.message ? err.message : err));
  }
}

function findHeaderRowIndex(data) {
  var requiredHints = ['no', 'name', 'description', 'category', 'brand', 'stock', 'qoh', 'model'];
  var maxScan = Math.min(data.length, 8);

  for (var r = 0; r < maxScan; r += 1) {
    var normalizedRow = data[r].map(function (cell) {
      return normalizeHeaderName(cell);
    });

    var hit = 0;
    for (var i = 0; i < requiredHints.length; i += 1) {
      var hint = requiredHints[i];
      var matched = normalizedRow.some(function (col) {
        return col.indexOf(hint) > -1;
      });
      if (matched) hit += 1;
    }

    if (hit >= 2) return r;
  }

  return 0;
}

function getOrCreateSheet(spreadsheet, sheetName) {
  var sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) sheet = spreadsheet.insertSheet(sheetName);
  return sheet;
}

function getTemplateHeaders(spreadsheet) {
  var preferred = getSheetByFlexibleName(spreadsheet, SPARE_APP_CONFIG.readSheetName);
  var sheets = preferred ? [preferred].concat(spreadsheet.getSheets().filter(function(s){ return s.getName() !== preferred.getName(); })) : spreadsheet.getSheets();

  for (var i = 0; i < sheets.length; i += 1) {
    var data = sheets[i].getDataRange().getValues();
    if (!data || data.length === 0) continue;
    var headerRowIndex = findHeaderRowIndex(data);
    var headers = data[headerRowIndex] || [];
    if (headers.length >= 8) return headers;
  }

  return ['NO', 'Name / Description', 'Model', 'Line', 'Category', 'Brand', 'Location', 'Unit', 'Stock', 'Min', 'Max', 'Need to PO', 'image_main_url', 'image_main_file_id', 'image_install_url', 'image_install_file_id'];
}

function ensureSheetWithTemplate(spreadsheet, sheetName) {
  var sheet = getSheetByFlexibleName(spreadsheet, sheetName);
  if (!sheet) sheet = spreadsheet.insertSheet(sheetName);

  if (sheet.getLastRow() === 0) {
    var headers = getTemplateHeaders(spreadsheet);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  return sheet;
}

function ensureUsersSheetHeaders(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(USER_HEADERS);
    return;
  }
  var firstRow = sheet.getRange(1, 1, 1, USER_HEADERS.length).getValues()[0];
  var same = true;
  for (var i = 0; i < USER_HEADERS.length; i += 1) {
    if (String(firstRow[i] || '') !== USER_HEADERS[i]) {
      same = false;
      break;
    }
  }
  if (!same) {
    sheet.insertRowBefore(1);
    sheet.getRange(1, 1, 1, USER_HEADERS.length).setValues([USER_HEADERS]);
  }
}

function getUsersSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.usersSheetName);
  ensureUsersSheetHeaders(usersSheet);
  ensureUsersLineColumn(usersSheet);
  return usersSheet;
}

// เพิ่มคอลัมน์ 'display_name' ต่อท้าย Users (ชื่อจริงที่ใช้แสดงบนเอกสาร เช่นช่องลายเซ็นใน PR)
// คืนค่า index แบบ 0-based ของคอลัมน์ display_name
function ensureUsersDisplayNameColumn(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) return -1;
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var idx = headers.indexOf('display_name');
  if (idx !== -1) return idx;
  sheet.getRange(1, lastCol + 1).setValue('display_name');
  return lastCol;
}

// เพิ่มคอลัมน์ 'line' ต่อท้าย Users แบบไม่ทำลายข้อมูลเดิม (ใช้ระบุไลน์ของหัวหน้า)
// คืนค่า index แบบ 0-based ของคอลัมน์ line
function ensureUsersLineColumn(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) return -1;
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var idx = headers.indexOf('line');
  if (idx !== -1) return idx;
  sheet.getRange(1, lastCol + 1).setValue('line');
  return lastCol;
}

function getPurchaseHistoryHeaderMap(headers) {
  var map = {};
  (headers || []).forEach(function(header, index) { map[normalizeHeaderName(header)] = index; });
  return map;
}

function getPurchaseHistoryCell(row, map, aliases, fallback) {
  for (var i = 0; i < aliases.length; i += 1) {
    var index = map[normalizeHeaderName(aliases[i])];
    if (index !== undefined) return row[index];
  }
  return fallback;
}

function formatPurchaseHistoryDate(value, includeTime) {
  if (!value) return '';
  var date = value instanceof Date ? value : new Date(value);
  if (isNaN(date.getTime())) return String(value || '');
  return Utilities.formatDate(date, 'Asia/Bangkok', includeTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
}

// Google Sheets บางครั้ง auto-convert ค่า "yyyy-MM" ในคอลัมน์ Month ให้กลายเป็น Date object
// จริง (ตีความเป็นวันที่ 1 ของเดือนนั้น) ทำให้ String(row[4]) คืนค่าเป็น toString() แบบเต็ม
// ("Wed Jul 01 2026 00:00:00 GMT+0700 ...") แทนที่จะเป็น "2026-07" ต้อง format ให้ถูก timezone เสมอ
function formatPurchaseHistoryMonth(value) {
  if (!value) return '';
  if (value instanceof Date) {
    if (isNaN(value.getTime())) return '';
    return Utilities.formatDate(value, 'Asia/Bangkok', 'yyyy-MM');
  }
  return String(value).trim();
}

function calculatePurchaseHistoryTotal(qty, unitPrice) {
  var priceText = String(unitPrice === undefined || unitPrice === null ? '' : unitPrice).trim();
  if (!priceText) return '';
  var price = Number(priceText);
  if (!isFinite(price) || price < 0) return '';
  return Number(qty || 0) * price;
}

function migratePurchaseHistoryRows(rows, oldHeaders) {
  var oldMap = getPurchaseHistoryHeaderMap(oldHeaders);
  return rows.filter(function(row) {
    return String(getPurchaseHistoryCell(row, oldMap, ['History ID', 'history_id'], '') || '').trim();
  }).map(function(row) {
    var date = getPurchaseHistoryCell(row, oldMap, ['Date', 'Requested Date'], '');
    var requestId = getPurchaseHistoryCell(row, oldMap, ['Request ID', 'request_id'], '');
    var historyId = getPurchaseHistoryCell(row, oldMap, ['History ID', 'history_id'], '') || buildPurchaseHistoryId('PH');
    if (!requestId && String(historyId).indexOf('PH-REQ-') === 0) requestId = String(historyId).substring(3);
    var qty = Number(getPurchaseHistoryCell(row, oldMap, ['Qty Ordered', 'qty_ordered'], 0) || 0);
    var unitPrice = getPurchaseHistoryCell(row, oldMap, ['Unit Price', 'unit_price'], '');
    var source = String(getPurchaseHistoryCell(row, oldMap, ['Source', 'Request Type'], 'Manual') || 'Manual');
    if (source === 'PR' || source === 'PO') source = 'PR Report';
    if (PURCHASE_HISTORY_SOURCES.indexOf(source) === -1) source = 'Manual';
    return [
      historyId, requestId, source,
      formatPurchaseHistoryDate(date, true),
      getPurchaseHistoryCell(row, oldMap, ['Month'], date ? formatPurchaseHistoryDate(date, false).slice(0, 7) : ''),
      getPurchaseHistoryCell(row, oldMap, ['Line'], ''), getPurchaseHistoryCell(row, oldMap, ['Part ID', 'part_id'], ''),
      getPurchaseHistoryCell(row, oldMap, ['Part Name', 'part_name'], ''), getPurchaseHistoryCell(row, oldMap, ['Brand'], ''),
      getPurchaseHistoryCell(row, oldMap, ['Model / Part No.', 'Model', 'Part No'], ''), qty,
      getPurchaseHistoryCell(row, oldMap, ['Unit'], ''), unitPrice,
      getPurchaseHistoryCell(row, oldMap, ['Currency'], unitPrice === '' ? '' : 'THB'), calculatePurchaseHistoryTotal(qty, unitPrice),
      getPurchaseHistoryCell(row, oldMap, ['Requested By', 'requested_by'], ''), getPurchaseHistoryCell(row, oldMap, ['Status'], 'Requested') || 'Requested',
      formatPurchaseHistoryDate(getPurchaseHistoryCell(row, oldMap, ['Ordered Date'], ''), false),
      formatPurchaseHistoryDate(getPurchaseHistoryCell(row, oldMap, ['Received Date'], ''), false),
      Number(getPurchaseHistoryCell(row, oldMap, ['Received Qty'], 0) || 0), getPurchaseHistoryCell(row, oldMap, ['Updated By'], ''),
      getPurchaseHistoryCell(row, oldMap, ['Remark'], ''), toBoolean(getPurchaseHistoryCell(row, oldMap, ['Deleted'], false), false),
      formatPurchaseHistoryDate(getPurchaseHistoryCell(row, oldMap, ['Created At'], ''), true),
      formatPurchaseHistoryDate(getPurchaseHistoryCell(row, oldMap, ['Updated At'], ''), true),
      getPurchaseHistoryCell(row, oldMap, ['Import Batch ID'], ''), getPurchaseHistoryCell(row, oldMap, ['Source File Name'], ''),
      getPurchaseHistoryCell(row, oldMap, ['Source File Hash'], ''), getPurchaseHistoryCell(row, oldMap, ['Price Status'], unitPrice === '' ? 'TBC' : 'Confirmed'),
      getPurchaseHistoryCell(row, oldMap, ['Created By'], ''), getPurchaseHistoryCell(row, oldMap, ['Request Period'], ''),
      getPurchaseHistoryCell(row, oldMap, ['Attachment URL', 'attachment_url'], ''), getPurchaseHistoryCell(row, oldMap, ['Attachment Name', 'attachment_name'], '')
    ];
  });
}

function getPurchaseHistorySheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.purchaseHistorySheetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(PURCHASE_HISTORY_HEADERS);
    return sheet;
  }
  var width = Math.max(sheet.getLastColumn(), PURCHASE_HISTORY_HEADERS.length);
  var values = sheet.getRange(1, 1, sheet.getLastRow(), width).getValues();
  var currentHeaders = values[0] || [];
  var headersMatch = PURCHASE_HISTORY_HEADERS.every(function(header, index) { return String(currentHeaders[index] || '') === header; });
  if (headersMatch) return sheet;
  var migratedRows = migratePurchaseHistoryRows(values.slice(1), currentHeaders);
  sheet.clearContents();
  sheet.getRange(1, 1, 1, PURCHASE_HISTORY_HEADERS.length).setValues([PURCHASE_HISTORY_HEADERS]);
  if (migratedRows.length) sheet.getRange(2, 1, migratedRows.length, PURCHASE_HISTORY_HEADERS.length).setValues(migratedRows);
  return sheet;
}

function getPurchaseHistoryAuditSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.purchaseHistoryAuditSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(PURCHASE_HISTORY_AUDIT_HEADERS);
  return sheet;
}

function appendPurchaseHistoryAudit(user, historyId, actionType, oldValue, newValue, reason) {
  getPurchaseHistoryAuditSheet().appendRow([
    Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'), user || '', historyId || '', actionType || '',
    JSON.stringify(oldValue || {}), JSON.stringify(newValue || {}), reason || ''
  ]);
}

function buildPurchaseHistoryId(prefix) { return String(prefix || 'PH') + '-' + Utilities.getUuid(); }
function normalizePurchaseHistoryKeyPart(value) { return String(value || '').trim().toLowerCase().replace(/\s+/g, ' '); }
// เทียบรุ่น/Part Number โดยตัดอักขระที่ไม่ใช่ตัวอักษร-ตัวเลขออก (กัน "-", ช่องว่าง, จุด ที่เพี้ยนจากการ import PDF)
function normalizePurchaseHistoryModel(value) { return String(value || '').toLowerCase().replace(/[^a-z0-9฀-๿]/g, ''); }
function isMeaningfulPurchaseHistoryModel(value) { var m = normalizePurchaseHistoryModel(value); return m.length >= 3 && m !== 'na'; }
// เทียบชื่อแบบไม่สนช่องว่าง (กันชื่อไทยที่ถูกแยกด้วยช่องว่างตอน import PDF)
function normalizePurchaseHistoryName(value) { return String(value || '').trim().toLowerCase().replace(/\s+/g, ''); }
// ยี่ห้อที่ "มีความหมาย" (ไม่ใช่ค่าว่าง/Unknown) ใช้เป็นตัวกันชื่อซ้ำต่างยี่ห้อ
function isMeaningfulPurchaseHistoryBrand(value) { var b = normalizePurchaseHistoryName(value); return !!b && b !== '-' && b !== 'na' && b !== 'unknown' && b !== 'unknownbrand' && b !== 'nobrand'; }

function purchaseHistoryRowsMatch(row, payload) {
  var requestId = normalizePurchaseHistoryKeyPart(payload.request_id || payload.requestId);
  var partId = normalizePurchaseHistoryKeyPart(payload.part_id || payload.partId);
  var line = normalizePurchaseHistoryKeyPart(payload.line);
  var model = normalizePurchaseHistoryKeyPart(payload.model || payload.part_no || payload.partNo);
  if (!requestId || normalizePurchaseHistoryKeyPart(row[1]) !== requestId) return false;
  if (partId) return normalizePurchaseHistoryKeyPart(row[6]) === partId;
  if (line && model) return normalizePurchaseHistoryKeyPart(row[5]) === line && normalizePurchaseHistoryKeyPart(row[9]) === model;
  return true;
}

function findOpenPurchaseHistoryRow(values, payload) {
  var partId = normalizePurchaseHistoryKeyPart(payload.part_id || payload.partId);
  var line = normalizePurchaseHistoryKeyPart(payload.line);
  var model = normalizePurchaseHistoryKeyPart(payload.model || payload.part_no || payload.partNo);
  var openStatuses = { 'Requested': true, 'PR Created': true, 'Ordered': true, 'Partial Received': true };
  for (var i = 1; i < values.length; i += 1) {
    var row = values[i];
    if (toBoolean(row[22], false) || !openStatuses[String(row[16] || '')]) continue;
    if (partId && normalizePurchaseHistoryKeyPart(row[6]) === partId) return i;
    if (line && model && normalizePurchaseHistoryKeyPart(row[5]) === line && normalizePurchaseHistoryKeyPart(row[9]) === model) return i;
  }
  return -1;
}

function upsertPurchaseHistoryRecord(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return upsertPurchaseHistoryRecordUnlocked(payload); } finally { lock.releaseLock(); }
}

function upsertPurchaseHistoryRecordUnlocked(payload) {
  payload = payload || {};
  var status = String(payload.status || 'Requested').trim();
  if (PURCHASE_HISTORY_STATUSES.indexOf(status) === -1) throw new Error('Purchase History status ไม่ถูกต้อง: ' + status);
  var source = String(payload.source || '').trim();
  if (source && PURCHASE_HISTORY_SOURCES.indexOf(source) === -1) throw new Error('Purchase History source ไม่ถูกต้อง: ' + source);
  var qtyProvided = payload.qty_ordered !== undefined || payload.qtyOrdered !== undefined;
  var qty = Number(payload.qty_ordered !== undefined ? payload.qty_ordered : payload.qtyOrdered);
  var sheet = getPurchaseHistorySheet();
  var values = sheet.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < values.length; i += 1) if (purchaseHistoryRowsMatch(values[i], payload)) { rowIndex = i; break; }
  if (rowIndex === -1 && payload.match_open_item) rowIndex = findOpenPurchaseHistoryRow(values, payload);
  if (rowIndex === -1 && (!qtyProvided || !isFinite(qty) || qty <= 0)) return { skipped: true, reason: 'QTY_NOT_POSITIVE' };

  var now = new Date();
  var date = payload.date ? new Date(payload.date) : now;
  if (isNaN(date.getTime())) date = now;
  var timestamp = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var requestedAt = Utilities.formatDate(date, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var orderedDate = payload.ordered_date || (status === 'Ordered' ? Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd') : '');
  var receivedDate = payload.received_date || ((status === 'Received' || status === 'Partial Received') ? Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd') : '');

  if (rowIndex !== -1) {
    var existing = values[rowIndex];
    var statusRank = { 'Requested': 1, 'PR Created': 2, 'Ordered': 3, 'Partial Received': 4, 'Received': 5, 'Cancelled': 6 };
    var effectiveStatus = status;
    if (!payload.force_status && status !== 'Cancelled' && Number(statusRank[String(existing[16] || 'Requested')] || 0) > Number(statusRank[status] || 0)) effectiveStatus = existing[16];
    var effectiveQty = qtyProvided && isFinite(qty) && qty > 0 ? qty : Number(existing[10] || 0);
    var effectivePrice = payload.unit_price !== undefined ? payload.unit_price : existing[12];
    var merged = [
      existing[0] || payload.history_id || buildPurchaseHistoryId('PH'),
      (payload.match_open_item && existing[1]) ? existing[1] : (payload.request_id || payload.requestId || existing[1] || ''),
      payload.source || existing[2] || 'Manual', existing[3] || requestedAt, existing[4] || requestedAt.slice(0, 7),
      payload.line !== undefined ? payload.line : existing[5], payload.part_id !== undefined ? payload.part_id : (payload.partId !== undefined ? payload.partId : existing[6]),
      payload.part_name !== undefined ? payload.part_name : (payload.partName !== undefined ? payload.partName : existing[7]),
      payload.brand !== undefined ? payload.brand : existing[8], payload.model !== undefined ? payload.model : existing[9], effectiveQty,
      payload.unit !== undefined ? payload.unit : existing[11], effectivePrice,
      payload.currency !== undefined ? payload.currency : existing[13], calculatePurchaseHistoryTotal(effectiveQty, effectivePrice),
      payload.requested_by !== undefined ? payload.requested_by : (payload.requestedBy !== undefined ? payload.requestedBy : existing[15]),
      effectiveStatus, orderedDate || existing[17] || '', receivedDate || existing[18] || '',
      payload.received_qty !== undefined ? Number(payload.received_qty || 0) : Number(existing[19] || 0),
      payload.updated_by || payload.updatedBy || existing[20] || '', payload.remark !== undefined ? payload.remark : existing[21],
      payload.deleted !== undefined ? toBoolean(payload.deleted, false) : toBoolean(existing[22], false), existing[23] || timestamp, timestamp,
      payload.import_batch_id !== undefined ? payload.import_batch_id : existing[25], payload.source_file_name !== undefined ? payload.source_file_name : existing[26],
      payload.source_file_hash !== undefined ? payload.source_file_hash : existing[27], payload.price_status !== undefined ? payload.price_status : existing[28],
      existing[29] || payload.created_by || payload.requested_by || payload.requestedBy || '', payload.request_period !== undefined ? payload.request_period : existing[30],
      payload.attachment_url !== undefined ? payload.attachment_url : (existing[31] || ''), payload.attachment_name !== undefined ? payload.attachment_name : (existing[32] || '')
    ];
    sheet.getRange(rowIndex + 1, 1, 1, PURCHASE_HISTORY_HEADERS.length).setValues([merged]);
    return { history_id: merged[0], mode: 'update', row: merged };
  }

  var unitPrice = payload.unit_price === undefined ? '' : payload.unit_price;
  var row = [
    String(payload.history_id || payload.historyId || buildPurchaseHistoryId('PH')).trim(), payload.request_id || payload.requestId || '',
    payload.source || 'Manual', requestedAt, requestedAt.slice(0, 7), payload.line || '', payload.part_id || payload.partId || '',
    payload.part_name || payload.partName || '', payload.brand || '', payload.model || payload.part_no || payload.partNo || '', qty,
    payload.unit || '', unitPrice, payload.currency || (String(unitPrice).trim() ? 'THB' : ''), calculatePurchaseHistoryTotal(qty, unitPrice),
    payload.requested_by || payload.requestedBy || '', status, orderedDate, receivedDate,
    Number(payload.received_qty || payload.receivedQty || 0), payload.updated_by || payload.updatedBy || '', payload.remark || '', false, timestamp, timestamp,
    payload.import_batch_id || '', payload.source_file_name || '', payload.source_file_hash || '',
    payload.price_status || (String(unitPrice).trim() ? 'Confirmed' : 'TBC'), payload.created_by || payload.requested_by || payload.requestedBy || '', payload.request_period || '',
    payload.attachment_url || payload.attachmentUrl || '', payload.attachment_name || payload.attachmentName || ''
  ];
  sheet.appendRow(row);
  return { history_id: row[0], mode: 'insert', row: row };
}

function purchaseHistoryRowToObject(row) {
  return {
    history_id: String(row[0] || ''), request_id: String(row[1] || ''), source: String(row[2] || ''), date: formatPurchaseHistoryDate(row[3], true), month: formatPurchaseHistoryMonth(row[4]),
    line: String(row[5] || ''), part_id: String(row[6] || ''), part_name: String(row[7] || ''), brand: String(row[8] || ''), model: String(row[9] || ''),
    qty_ordered: Number(row[10] || 0), unit: String(row[11] || ''), unit_price: String(row[12] === undefined ? '' : row[12]), currency: String(row[13] || ''),
    total_amount: String(row[14] === undefined ? '' : row[14]), requested_by: String(row[15] || ''), status: String(row[16] || ''),
    ordered_date: formatPurchaseHistoryDate(row[17], false), received_date: formatPurchaseHistoryDate(row[18], false), received_qty: Number(row[19] || 0),
    updated_by: String(row[20] || ''), remark: String(row[21] || ''), deleted: toBoolean(row[22], false),
    created_at: formatPurchaseHistoryDate(row[23], true), updated_at: formatPurchaseHistoryDate(row[24], true),
    import_batch_id: String(row[25] || ''), source_file_name: String(row[26] || ''), source_file_hash: String(row[27] || ''),
    price_status: String(row[28] || (String(row[12] || '').trim() ? 'Confirmed' : 'TBC')), created_by: String(row[29] || ''), request_period: String(row[30] || ''),
    attachment_url: String(row[31] || ''), attachment_name: String(row[32] || '')
  };
}

function getPurchaseHistory(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'view');
  var values = getPurchaseHistorySheet().getDataRange().getValues();
  var rows = values.length <= 1 ? [] : values.slice(1).map(purchaseHistoryRowToObject).filter(function(item) { return item.history_id && !item.deleted && item.qty_ordered > 0; });
  // หน้า Purchase History ขอรวมใบ PR ระบบใหม่มาด้วย (ผู้เรียกอื่น เช่น Dashboard/Export ยังได้แค่ชีตเดิม — กันนับซ้ำกับ GR)
  if (toBoolean(payload.include_pr_system, false)) rows = rows.concat(listPrSystemPurchaseHistoryRows(user));
  return rows.sort(function(a, b) { return String(b.updated_at).localeCompare(String(a.updated_at)); });
}

// ใบ PR ระบบใหม่ (gr_tracked) ไม่เขียนลงชีต Purchase History แล้ว — ประกอบแถวแบบอ่านอย่างเดียวจาก PRLines
// ให้หน้าประวัติเห็นของที่สั่งไปแล้วต่อเนื่อง สถานะคิดจากยอดรับจริง, history_id ขึ้นต้น PRL- (แก้/ลบในหน้านี้ไม่ได้)
var PR_SYSTEM_HISTORY_HEADER_STATUSES = { APPROVED: true, ORDERED: true, PARTIAL: true, RECEIVED: true, CLOSED: true, CANCELLED: true };
function buildPrSystemHistoryId(prId, lineNo) { return 'PRL-' + prId + '-L' + lineNo; }
function listPrSystemPurchaseHistoryRows(user) {
  var hData = getPrHeaderSheet().getDataRange().getValues();
  if (hData.length <= 1) return [];
  var hIdx = prIndexMap(hData[0]);
  var headers = {};
  for (var h = 1; h < hData.length; h += 1) {
    var hr = hData[h];
    var prId = prStr(hr[hIdx.pr_id]);
    var status = prStr(hr[hIdx.status]).toUpperCase();
    if (!prId || !prIsTracked(hIdx, hr) || !PR_SYSTEM_HISTORY_HEADER_STATUSES[status]) continue;
    var line = prStr(hr[hIdx.line]);
    if (user && !prUserCanAccessLine(user, line) && prStr(hr[hIdx.created_by]) !== user.username) continue;
    headers[prId] = {
      status: status, line: line, created_by: prStr(hr[hIdx.created_by]),
      date: normalizeLogTimestamp(hr[hIdx.approved_at]) || normalizeLogTimestamp(hr[hIdx.created_at]),
      ordered_at: hIdx.ordered_at !== undefined ? normalizeLogTimestamp(hr[hIdx.ordered_at]) : '',
      updated_at: normalizeLogTimestamp(hr[hIdx.updated_at]), po_no: hIdx.po_no !== undefined ? prStr(hr[hIdx.po_no]) : ''
    };
  }
  if (!Object.keys(headers).length) return [];
  var lData = getPrLinesSheet().getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var out = [];
  for (var i = 1; i < lData.length; i += 1) {
    var head = headers[prStr(lData[i][lIdx.pr_id])];
    if (!head) continue;
    var ln = prLineRowToObject(lIdx, lData[i]);
    if (ln.qty_approved <= 0) continue;
    var phStatus = 'PR Created';
    if (head.status === 'CANCELLED' || String(ln.line_status).toUpperCase() === 'CANCELLED') phStatus = 'Cancelled';
    else if (ln.qty_received >= ln.qty_approved) phStatus = 'Received';
    else if (ln.qty_received > 0) phStatus = 'Partial Received';
    else if (prLineIsClosed(ln.line_status)) phStatus = 'Cancelled';
    else if (head.status === 'ORDERED' || head.ordered_at) phStatus = 'Ordered';
    var price = ln.unit_price > 0 ? ln.unit_price : '';
    out.push({
      history_id: buildPrSystemHistoryId(ln.pr_id, ln.line_no), request_id: ln.pr_id, source: 'PR ระบบใหม่', date: head.date, month: String(head.date || '').slice(0, 7),
      line: head.line, part_id: ln.part_no, part_name: ln.part_name, brand: ln.brand, model: ln.model,
      qty_ordered: ln.qty_approved, unit: ln.unit, unit_price: price === '' ? '' : String(price), currency: price === '' ? '' : 'THB',
      total_amount: price === '' ? '' : String(ln.qty_approved * price), requested_by: head.created_by, status: phStatus,
      ordered_date: String(head.ordered_at || '').slice(0, 10), received_date: '', received_qty: ln.qty_received,
      updated_by: '', remark: [head.po_no ? 'PO ' + head.po_no : '', ln.remark].filter(String).join(' • '), deleted: false,
      created_at: head.date, updated_at: head.updated_at || head.date, price_status: price === '' ? 'TBC' : 'Confirmed',
      attachment_url: '', attachment_name: '', from_pr_system: true, line_no: ln.line_no
    });
  }
  return out;
}

// เติมราคาให้บรรทัด PR ระบบใหม่ที่ราคาเป็น 0 — แก้ที่ PRLines (ต้นทาง) + ยอดรวมหัวใบ
// และใบรับของ (GRLog) ที่รับไปแล้วด้วยราคา 0 ให้มูลค่าถูกต้อง (ค่าใช้จ่ายระบบใหม่นับจาก GR)
function fillPrSystemLinePrices(priceByKey, user, timestamp) {
  var keys = Object.keys(priceByKey);
  if (!keys.length) return 0;
  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var touchedPr = {};
  var filled = {};
  for (var i = 1; i < lData.length; i += 1) {
    var key = buildPrSystemHistoryId(prStr(lData[i][lIdx.pr_id]), prStr(lData[i][lIdx.line_no]));
    var fill = priceByKey[key];
    if (!fill || Number(lData[i][lIdx.unit_price] || 0) > 0) continue;
    linesSheet.getRange(i + 1, lIdx.unit_price + 1).setValue(fill.price);
    lData[i][lIdx.unit_price] = fill.price;
    touchedPr[prStr(lData[i][lIdx.pr_id])] = true;
    filled[key] = fill.price;
    appendPrAudit(prStr(lData[i][lIdx.pr_id]), 'PRICE_FILL', user.username, '', '', fill.price, 'line ' + prStr(lData[i][lIdx.line_no]) + ' เติมราคาปัจจุบันจากทะเบียนอะไหล่');
  }
  var count = Object.keys(filled).length;
  if (!count) return 0;
  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  for (var h = 1; h < hData.length; h += 1) {
    var prId = prStr(hData[h][hIdx.pr_id]);
    if (!touchedPr[prId]) continue;
    var total = 0;
    for (var j = 1; j < lData.length; j += 1) {
      if (prStr(lData[j][lIdx.pr_id]) === prId) total += Number(lData[j][lIdx.qty_approved] || 0) * (Number(lData[j][lIdx.unit_price] || 0) || 0);
    }
    headerSheet.getRange(h + 1, hIdx.total_amount + 1).setValue(total);
    headerSheet.getRange(h + 1, hIdx.updated_at + 1).setValue(timestamp);
  }
  var grSheet = getGrLogSheet();
  var gData = grSheet.getDataRange().getValues();
  var gIdx = prIndexMap(gData[0]);
  for (var g = 1; g < gData.length; g += 1) {
    var price = filled[buildPrSystemHistoryId(prStr(gData[g][gIdx.pr_id]), prStr(gData[g][gIdx.line_no]))];
    if (!price || Number(gData[g][gIdx.unit_price] || 0) > 0) continue;
    grSheet.getRange(g + 1, gIdx.unit_price + 1).setValue(price);
    grSheet.getRange(g + 1, gIdx.amount + 1).setValue(Number(gData[g][gIdx.qty] || 0) * price);
  }
  return count;
}

function requirePurchaseHistoryEditor(payload) {
  var session = getSessionUser(payload);
  var user = findUserByUsername(session.user.username);
  var role = normalizeRole(user && user.role);
  if (role !== 'admin' && role !== 'leader') throw new Error('เฉพาะ Admin / Engineer เท่านั้นที่แก้ไข Purchase History ได้');
  return user;
}

function editPurchaseHistory(payload) {
  var user = requirePurchaseHistoryEditor({ authToken: payload.authToken });
  var historyId = String(payload.history_id || '').trim();
  var reason = String(payload.reason || '').trim();
  if (!historyId) throw new Error('ไม่พบ History ID');
  if (!reason) throw new Error('กรุณาระบุเหตุผลการแก้ไข');
  var qty = Number(payload.qty_ordered);
  if (!isFinite(qty) || qty <= 0) throw new Error('Qty Ordered ต้องมากกว่า 0');
  var status = String(payload.status || '').trim();
  if (PURCHASE_HISTORY_STATUSES.indexOf(status) === -1) throw new Error('Status ไม่ถูกต้อง');
  var priceText = String(payload.unit_price === undefined ? '' : payload.unit_price).trim();
  if (priceText && (!isFinite(Number(priceText)) || Number(priceText) < 0)) throw new Error('Unit Price ไม่ถูกต้อง');
  var sheet = getPurchaseHistorySheet();
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '') !== historyId || toBoolean(values[i][22], false)) continue;
    var oldObject = purchaseHistoryRowToObject(values[i]);
    var updated = upsertPurchaseHistoryRecord({
      request_id: values[i][1], part_id: values[i][6], qty_ordered: qty, unit_price: priceText,
      currency: priceText ? (payload.currency || values[i][13] || 'THB') : '', status: status, force_status: true,
      remark: payload.remark || '', updated_by: user.username
    });
    var newObject = purchaseHistoryRowToObject(updated.row);
    appendPurchaseHistoryAudit(user.username, historyId, 'EDIT', oldObject, newObject, reason);
    return { status: 'success', history: newObject };
  }
  throw new Error('ไม่พบ Purchase History');
}

// เติมราคาย้อนหลังให้รายการที่ราคาหาย (Unit Price ว่าง) ด้วยราคาปัจจุบันจากทะเบียนอะไหล่
// หน้าเว็บเป็นคนจับคู่กับ master แล้วส่ง { history_id, unit_price, currency } มาเป็นชุด
// เขียนเฉพาะแถวที่ราคายังว่างอยู่จริง — แถวที่มีราคาแล้ว (เช่นมีคนแก้ระหว่างนั้น) ห้ามทับ
function fillPurchaseHistoryPrices(payload) {
  var user = requirePurchaseHistoryEditor({ authToken: payload.authToken });
  var items = payload.items;
  if (typeof items === 'string') items = JSON.parse(items || '[]');
  if (!Array.isArray(items) || !items.length) return { status: 'success', updated: 0, skipped: 0 };
  var priceById = {}, prLinePrices = {};
  items.forEach(function(item) {
    var id = String(item && item.history_id || '').trim();
    var price = Number(item && item.unit_price);
    if (!id || !isFinite(price) || price <= 0) return;
    (id.indexOf('PRL-') === 0 ? prLinePrices : priceById)[id] = { price: price, currency: String(item.currency || 'THB').trim() || 'THB' };
  });
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var prUpdated = fillPrSystemLinePrices(prLinePrices, user, timestamp);
  var sheet = getPurchaseHistorySheet();
  var values = sheet.getDataRange().getValues();
  var audits = [];
  var updated = 0;
  for (var i = 1; i < values.length; i += 1) {
    var fill = priceById[String(values[i][0] || '')];
    if (!fill || toBoolean(values[i][22], false)) continue;
    if (String(values[i][12] === undefined || values[i][12] === null ? '' : values[i][12]).trim()) continue;
    var oldObject = purchaseHistoryRowToObject(values[i]);
    values[i][12] = fill.price; values[i][13] = fill.currency;
    values[i][14] = calculatePurchaseHistoryTotal(values[i][10], fill.price);
    values[i][28] = 'Master'; values[i][20] = user.username; values[i][24] = timestamp;
    sheet.getRange(i + 1, 1, 1, PURCHASE_HISTORY_HEADERS.length).setValues([values[i].slice(0, PURCHASE_HISTORY_HEADERS.length)]);
    audits.push([timestamp, user.username, values[i][0], 'PRICE_FILL', JSON.stringify(oldObject), JSON.stringify(purchaseHistoryRowToObject(values[i])), 'เติมราคาปัจจุบันจากทะเบียนอะไหล่']);
    updated += 1;
  }
  if (audits.length) {
    var auditSheet = getPurchaseHistoryAuditSheet();
    auditSheet.getRange(auditSheet.getLastRow() + 1, 1, audits.length, audits[0].length).setValues(audits);
  }
  var requested = Object.keys(priceById).length + Object.keys(prLinePrices).length;
  return { status: 'success', updated: updated + prUpdated, pr_lines_updated: prUpdated, skipped: requested - updated - prUpdated };
}

function deletePurchaseHistory(payload) {
  var user = requirePurchaseHistoryEditor({ authToken: payload.authToken });
  var historyId = String(payload.history_id || '').trim();
  var reason = String(payload.reason || '').trim();
  if (!historyId) throw new Error('ไม่พบ History ID');
  if (!reason) throw new Error('กรุณาระบุเหตุผลการลบ');
  var sheet = getPurchaseHistorySheet();
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '') !== historyId || toBoolean(values[i][22], false)) continue;
    var oldObject = purchaseHistoryRowToObject(values[i]);
    values[i][22] = true; values[i][20] = user.username; values[i][24] = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    sheet.getRange(i + 1, 1, 1, PURCHASE_HISTORY_HEADERS.length).setValues([values[i]]);
    var newObject = purchaseHistoryRowToObject(values[i]);
    appendPurchaseHistoryAudit(user.username, historyId, 'DELETE', oldObject, newObject, reason);
    return { status: 'success', history_id: historyId };
  }
  throw new Error('ไม่พบ Purchase History');
}

// ── Production Volume & Cost Ratio ─────────────────────────────
// ยอดผลิตรายเดือนต่อไลน์ (นำเข้า/กรอกมือจากชีต ProductionLog ภายนอก) x ราคา/หน่วย
// = มูลค่าผลิต ใช้เทียบกับรายจ่ายอะไหล่ (Purchase History) เป็น % สำหรับควบคุมต้นทุน
function getProductionVolumeSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.productionVolumeSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(PRODUCTION_VOLUME_HEADERS);
  return sheet;
}

function getProductionCostConfigSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.productionCostConfigSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(PRODUCTION_COST_CONFIG_HEADERS);
  return sheet;
}

function requireProductionCostEditor(payload) {
  var session = getSessionUser(payload);
  var user = findUserByUsername(session.user.username);
  var role = normalizeRole(user && user.role);
  if (role !== 'admin' && role !== 'leader') throw new Error('เฉพาะ Admin / Engineer เท่านั้นที่แก้ไขข้อมูลยอดผลิต/ราคาต่อหน่วยได้');
  return user;
}

// อ่านชีต "ProductionLog" ของสเปรดชีตภายนอก (คนละไฟล์กับสเปรดชีตอะไหล่) แล้วรวมยอด ActualQty
// เป็นรายเดือน (รวมทุกเครื่อง) — cache ไว้ 30 นาทีเพราะชีตต้นทางมีเป็นพันแถว อ่านทุกครั้งจะช้า
// คืนค่า null ถ้าไม่มีสิทธิ์เข้าถึง/ไม่พบชีต เพื่อให้ผู้เรียกใช้ fallback ไปใช้ค่าที่กรอกมือแทน
// แปลง config เป็น object มาตรฐานเสมอ (รองรับทั้งแบบเก่าที่เป็น string id และแบบใหม่ที่เป็น object)
function normalizeProductionSourceConfig(raw) {
  if (!raw) return null;
  if (typeof raw === 'string') return { id: raw, sheet: 'ProductionLog', dateCol: 'Date', qtyCol: 'ActualQty', altQtyCol: '', modelCol: '' };
  return {
    id: raw.id || '',
    sheet: raw.sheet || 'ProductionLog',
    dateCol: raw.dateCol || 'Date',
    qtyCol: raw.qtyCol || 'ActualQty',
    altQtyCol: raw.altQtyCol || '',
    modelCol: raw.modelCol || '',
    priceSheet: raw.priceSheet || '',
    priceSpecCol: raw.priceSpecCol || '',
    priceCol: raw.priceCol || ''
  };
}

function getExternalProductionVolumeForLine(line) {
  var cfg = normalizeProductionSourceConfig((SPARE_APP_CONFIG.productionLogSources || {})[line]);
  if (!cfg || !cfg.id) return null;
  var cacheKey = 'prod_volume_external::' + line;
  try {
    var cached = CacheService.getScriptCache().get(cacheKey);
    if (cached) return JSON.parse(cached);
  } catch (cacheReadErr) {
    Logger.log('getExternalProductionVolumeForLine cache read warning: ' + (cacheReadErr && cacheReadErr.message ? cacheReadErr.message : cacheReadErr));
  }
  try {
    var sourceSheet = SpreadsheetApp.openById(cfg.id).getSheetByName(cfg.sheet);
    if (!sourceSheet) return null;
    var values = sourceSheet.getDataRange().getValues();
    if (values.length <= 1) return [];
    var headers = values[0];
    // จับคู่คอลัมน์แบบตรงตัว (lowercased+trim) ไม่ใช่ substring — กัน "Actual" ไปชน "Actual Scan"/
    // "Actual complete date" และ "Actual complete date" ไปชน "Actual complete date 0"
    var wantDate = String(cfg.dateCol).trim().toLowerCase();
    var wantQty = String(cfg.qtyCol).trim().toLowerCase();
    var wantAltQty = cfg.altQtyCol ? String(cfg.altQtyCol).trim().toLowerCase() : '';
    var wantModel = cfg.modelCol ? String(cfg.modelCol).trim().toLowerCase() : '';
    var dateCol = -1, qtyCol = -1, altQtyCol = -1, modelCol = -1;
    for (var i = 0; i < headers.length; i += 1) {
      var h = String(headers[i] || '').trim().toLowerCase();
      if (h === wantDate && dateCol === -1) dateCol = i;
      if (h === wantQty && qtyCol === -1) qtyCol = i;
      if (wantAltQty && h === wantAltQty && altQtyCol === -1) altQtyCol = i;
      if (wantModel && h === wantModel && modelCol === -1) modelCol = i;
    }
    if (dateCol === -1 || qtyCol === -1) return null;
    var byMonth = {}, byMonthModel = {};
    for (var r = 1; r < values.length; r += 1) {
      var dateVal = values[r][dateCol];
      // ยอดต่อแถว: ถ้ามีคอลัมน์สำรอง (เช่น Actual Scan) ให้เอาค่ามากสุดระหว่างสองคอลัมน์
      // ไม่ใช่บวกกัน เพราะเป็นยอดงานเดียวกันที่บันทึกซ้ำสองทาง
      var qty = Number(values[r][qtyCol] || 0);
      if (altQtyCol !== -1) qty = Math.max(qty, Number(values[r][altQtyCol] || 0));
      if (!dateVal || !isFinite(qty) || qty <= 0) continue;
      var d = dateVal instanceof Date ? dateVal : new Date(dateVal);
      if (isNaN(d.getTime())) continue;
      // ข้ามงานที่ยังไม่ได้บันทึกวันเสร็จ (Actual complete date ว่าง/เป็น 0 → Excel epoch ปี 1899)
      if (d.getFullYear() < 2000) continue;
      var monthKey = Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM');
      byMonth[monthKey] = (byMonth[monthKey] || 0) + qty;
      if (modelCol !== -1) {
        var model = String(values[r][modelCol] || '').trim();
        if (model) {
          if (!byMonthModel[monthKey]) byMonthModel[monthKey] = {};
          byMonthModel[monthKey][model] = (byMonthModel[monthKey][model] || 0) + qty;
        }
      }
    }
    var result = Object.keys(byMonth).map(function(m) {
      var row = { month: m, actual_qty: byMonth[m] };
      // แนบ breakdown รายรุ่น (สำหรับไลน์ที่ราคาต่างกันตาม Model เช่น H9) ไว้คำนวณมูลค่าผลิตต่อรุ่น
      if (byMonthModel[m]) row.by_model = byMonthModel[m];
      return row;
    });
    try {
      CacheService.getScriptCache().put(cacheKey, JSON.stringify(result), 1800);
    } catch (cacheWriteErr) {
      Logger.log('getExternalProductionVolumeForLine cache write warning: ' + (cacheWriteErr && cacheWriteErr.message ? cacheWriteErr.message : cacheWriteErr));
    }
    return result;
  } catch (err) {
    Logger.log('getExternalProductionVolumeForLine error [' + line + ']: ' + (err && err.message ? err.message : err));
    return null;
  }
}

// อ่านชีตราคาต่อชิ้น → { specUpper: { spec, price } } (cache 30 นาที) — ชื่อ spec เก็บ uppercase
// ไว้ทำ case-insensitive lookup แต่คง spec เดิมไว้แสดงผล
function getUnitPriceMap() {
  var cfg = SPARE_APP_CONFIG.unitPriceSource;
  if (!cfg || !cfg.id) return null;
  return readUnitPriceMap(cfg.id, cfg.sheet, cfg.specCol, cfg.priceCol);
}

// ราคาต่อชิ้นจากชีตในไฟล์ผลิตของไลน์นั้นเอง (ถ้าตั้ง priceSheet ไว้) — ใช้สำรองเมื่อชีตราคากลางไม่มีรุ่น
function getSourceUnitPriceMap(line) {
  var cfg = normalizeProductionSourceConfig((SPARE_APP_CONFIG.productionLogSources || {})[line]);
  if (!cfg || !cfg.id || !cfg.priceSheet || !cfg.priceSpecCol || !cfg.priceCol) return null;
  return readUnitPriceMap(cfg.id, cfg.priceSheet, cfg.priceSpecCol, cfg.priceCol);
}

function readUnitPriceMap(id, sheetName, specColName, priceColName) {
  var cfg = { id: id, sheet: sheetName, specCol: specColName, priceCol: priceColName };
  var cacheKey = 'unit_price_map::' + cfg.id + '::' + cfg.sheet;
  try {
    var cached = CacheService.getScriptCache().get(cacheKey);
    if (cached) return JSON.parse(cached);
  } catch (e) { Logger.log('getUnitPriceMap cache read warning: ' + (e && e.message ? e.message : e)); }
  try {
    var sheet = SpreadsheetApp.openById(cfg.id).getSheetByName(cfg.sheet);
    if (!sheet) return null;
    var values = sheet.getDataRange().getValues();
    if (values.length <= 1) return {};
    var headers = values[0];
    var wantSpec = String(cfg.specCol).trim().toLowerCase();
    var wantPrice = String(cfg.priceCol).trim().toLowerCase();
    var specCol = -1, priceCol = -1;
    for (var i = 0; i < headers.length; i += 1) {
      var h = String(headers[i] || '').trim().toLowerCase();
      if (h === wantSpec && specCol === -1) specCol = i;
      if (h === wantPrice && priceCol === -1) priceCol = i;
    }
    if (specCol === -1 || priceCol === -1) return null;
    var map = {};
    for (var r = 1; r < values.length; r += 1) {
      var spec = String(values[r][specCol] || '').trim();
      var price = Number(values[r][priceCol] || 0);
      if (!spec || !isFinite(price)) continue;
      map[spec.toUpperCase()] = { spec: spec, price: price };
    }
    try { CacheService.getScriptCache().put(cacheKey, JSON.stringify(map), 1800); }
    catch (e2) { Logger.log('getUnitPriceMap cache write warning: ' + (e2 && e2.message ? e2.message : e2)); }
    return map;
  } catch (err) {
    Logger.log('getUnitPriceMap error: ' + (err && err.message ? err.message : err));
    return null;
  }
}

// จับคู่ Model จากชีตผลิตกับ spec ในชีตราคา — ทดสอบ transform แบบ deterministic ตามลำดับ
// (verify แล้วกับข้อมูลจริง: Lug 2/2, Coil 4/4, H9 130/135 โดยไม่มีการเดามั่ว):
//   exact → ตัด " (ขนาด)" ท้าย (Coil) → เติม "-S"/"-T-S"/"T-S"/"-T" (H9) → ตัด "-S" → สลับ 0↔O → ตัด "*"
// คืน { price, matched } หรือ null ถ้าไม่เจอ (ไม่เดา เพื่อไม่ให้ราคาผิด)
function matchModelPrice(model, priceUpper) {
  var s0 = String(model || '').trim();
  if (!s0 || !priceUpper) return null;
  var stripStar = s0.replace(/\*+$/, '').trim();
  var bases = [s0];
  if (stripStar !== s0) bases.push(stripStar);
  bases.slice().forEach(function (b) {
    if (/0/.test(b)) bases.push(b.replace(/0/g, 'O'));
    if (/O/.test(b)) bases.push(b.replace(/O/g, '0'));
  });
  var cand = [];
  bases.forEach(function (b) {
    var noSize = b.replace(/\s+\([^)]*\)\s*$/, '').trim();
    [b, noSize].forEach(function (x) {
      cand.push(x); cand.push(x + '-S'); cand.push(x + '-T-S'); cand.push(x + 'T-S'); cand.push(x + '-T');
      if (/-S$/i.test(x)) cand.push(x.replace(/-S$/i, ''));
    });
  });
  var seen = {};
  for (var i = 0; i < cand.length; i += 1) {
    var key = cand[i]; if (!key || seen[key]) continue; seen[key] = 1;
    var hit = priceUpper[key.toUpperCase()];
    if (hit) return { price: hit.price, matched: hit.spec };
  }
  return null;
}

function getProductionVolume(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var values = getProductionVolumeSheet().getDataRange().getValues();
  var manual = values.length <= 1 ? [] : values.slice(1).filter(function(r) { return String(r[0] || '').trim(); }).map(function(r) {
    return { month: String(r[0] || ''), line: String(r[1] || ''), actual_qty: Number(r[2] || 0), updated_by: String(r[3] || ''), updated_at: String(r[4] || ''), source: 'manual' };
  });
  var priceUpper = getUnitPriceMap(); // อาจเป็น null ถ้าเข้าถึงชีตราคาไม่ได้
  // ไลน์ที่ตั้งค่า productionLogSources ไว้ ให้ยอดจาก ProductionLog จริงทับค่าที่กรอกมือเสมอ
  // (ค่ากรอกมือยังอยู่เป็น fallback เผื่อดึงข้อมูลจริงไม่สำเร็จ)
  Object.keys(SPARE_APP_CONFIG.productionLogSources || {}).forEach(function(line) {
    var external = getExternalProductionVolumeForLine(line);
    if (!external) return;
    var sourcePriceUpper = getSourceUnitPriceMap(line); // null ถ้าไลน์นี้ไม่มีชีตราคาของตัวเอง
    external.forEach(function(row) {
      var idx = -1;
      for (var i = 0; i < manual.length; i += 1) {
        if (manual[i].line === line && manual[i].month === row.month) { idx = i; break; }
      }
      var entry = { month: row.month, line: line, actual_qty: row.actual_qty, updated_by: 'ProductionLog (auto)', updated_at: '', source: 'auto' };
      // คำนวณมูลค่าผลิต = ผลรวม (ยอดแต่ละรุ่น × ราคาที่จับคู่ได้) จาก breakdown รายรุ่น
      if (row.by_model && (priceUpper || sourcePriceUpper)) {
        var value = 0, unpricedQty = 0, unpriced = {};
        Object.keys(row.by_model).forEach(function(model) {
          var q = Number(row.by_model[model] || 0);
          var hit = matchModelPrice(model, priceUpper) || matchModelPrice(model, sourcePriceUpper);
          if (hit) value += q * hit.price;
          else { unpricedQty += q; unpriced[model] = q; }
        });
        entry.production_value = value;
        entry.unpriced_qty = unpricedQty;
        if (Object.keys(unpriced).length) entry.unpriced_models = unpriced;
      }
      if (idx === -1) manual.push(entry); else manual[idx] = entry;
    });
  });
  return manual;
}

function upsertProductionVolume(payload) {
  var user = requireProductionCostEditor({ authToken: payload.authToken });
  var month = String(payload.month || '').trim();
  var line = String(payload.line || '').trim();
  var qty = Number(payload.actual_qty);
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('รูปแบบเดือนไม่ถูกต้อง (yyyy-MM)');
  if (!line) throw new Error('กรุณาระบุ Line');
  if (!isFinite(qty) || qty < 0) throw new Error('ยอดผลิตต้องเป็นตัวเลขไม่ติดลบ');
  var sheet = getProductionVolumeSheet();
  var values = sheet.getDataRange().getValues();
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '') === month && String(values[i][1] || '') === line) {
      sheet.getRange(i + 1, 1, 1, PRODUCTION_VOLUME_HEADERS.length).setValues([[month, line, qty, user.username, now]]);
      return { status: 'success', mode: 'update' };
    }
  }
  sheet.appendRow([month, line, qty, user.username, now]);
  return { status: 'success', mode: 'insert' };
}

function getProductionCostConfig(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var values = getProductionCostConfigSheet().getDataRange().getValues();
  if (values.length <= 1) return [];
  return values.slice(1).filter(function(r) { return String(r[0] || '').trim(); }).map(function(r) {
    return { line: String(r[0] || ''), unit_price: Number(r[1] || 0), target_pct: Number(r[2] || 0), updated_by: String(r[3] || ''), updated_at: String(r[4] || '') };
  });
}

function upsertProductionCostConfig(payload) {
  var user = requireProductionCostEditor({ authToken: payload.authToken });
  var line = String(payload.line || '').trim();
  var unitPrice = Number(payload.unit_price);
  var targetPct = Number(payload.target_pct);
  if (!line) throw new Error('กรุณาระบุ Line');
  if (!isFinite(unitPrice) || unitPrice < 0) throw new Error('ราคา/หน่วยต้องเป็นตัวเลขไม่ติดลบ');
  if (!isFinite(targetPct) || targetPct < 0) throw new Error('เป้าหมาย % ต้องเป็นตัวเลขไม่ติดลบ');
  var sheet = getProductionCostConfigSheet();
  var values = sheet.getDataRange().getValues();
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '') === line) {
      sheet.getRange(i + 1, 1, 1, PRODUCTION_COST_CONFIG_HEADERS.length).setValues([[line, unitPrice, targetPct, user.username, now]]);
      return { status: 'success', mode: 'update' };
    }
  }
  sheet.appendRow([line, unitPrice, targetPct, user.username, now]);
  return { status: 'success', mode: 'insert' };
}

// =============================
// MACHINES (master list ต่อไลน์ + ผูกกับอะไหล่แบบหลายเครื่อง)
// =============================
function getMachinesSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.machinesSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(MACHINE_HEADERS);
  return sheet;
}

function rowToMachine(r) {
  return {
    machine_id: String(r[0] || ''),
    line: String(r[1] || ''),
    machine_name: String(r[2] || ''),
    active: String(r[3]).toUpperCase() !== 'FALSE',
    created_by: String(r[4] || ''),
    created_at: String(r[5] || ''),
    updated_by: String(r[6] || ''),
    updated_at: String(r[7] || '')
  };
}

function getMachines(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var values = getMachinesSheet().getDataRange().getValues();
  var list = values.length <= 1 ? [] : values.slice(1)
    .filter(function(r) { return String(r[0] || '').trim(); })
    .map(rowToMachine);
  var line = String(payload.line || '').trim();
  if (line) list = list.filter(function(m) { return m.line === line; });
  if (String(payload.includeInactive || '') !== '1') list = list.filter(function(m) { return m.active; });
  return list;
}

function addMachine(payload) {
  var user = requireAdminUser({ authToken: payload.authToken });
  var line = String(payload.line || '').trim();
  var name = String(payload.machine_name || '').trim();
  if (!line) throw new Error('กรุณาระบุ Line');
  if (!name) throw new Error('กรุณาระบุชื่อเครื่องจักร');
  var sheet = getMachinesSheet();
  var values = sheet.getDataRange().getValues();
  var dup = values.slice(1).some(function(r) {
    return String(r[1] || '').trim() === line && String(r[2] || '').trim().toLowerCase() === name.toLowerCase();
  });
  if (dup) throw new Error('มีชื่อเครื่องจักรนี้อยู่แล้วในไลน์นี้');
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var machineId = 'MC-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + Utilities.getUuid().slice(0, 8);
  sheet.appendRow([machineId, line, name, true, user.username, now, user.username, now]);
  return { status: 'success', machine_id: machineId };
}

function updateMachine(payload) {
  var user = requireAdminUser({ authToken: payload.authToken });
  var machineId = String(payload.machine_id || '').trim();
  if (!machineId) throw new Error('ไม่พบรหัสเครื่องจักร');
  var sheet = getMachinesSheet();
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '') === machineId) {
      var name = payload.machine_name !== undefined ? String(payload.machine_name).trim() : String(values[i][2] || '');
      if (!name) throw new Error('กรุณาระบุชื่อเครื่องจักร');
      var active = payload.active !== undefined
        ? (String(payload.active) === '1' || String(payload.active).toLowerCase() === 'true')
        : (String(values[i][3]).toUpperCase() !== 'FALSE');
      var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
      sheet.getRange(i + 1, 3).setValue(name);
      sheet.getRange(i + 1, 4).setValue(active);
      sheet.getRange(i + 1, 7, 1, 2).setValues([[user.username, now]]);
      return { status: 'success' };
    }
  }
  throw new Error('ไม่พบเครื่องจักรนี้');
}

function deleteMachine(payload) {
  requireAdminUser({ authToken: payload.authToken });
  var machineId = String(payload.machine_id || '').trim();
  if (!machineId) throw new Error('ไม่พบรหัสเครื่องจักร');
  var sheet = getMachinesSheet();
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '') === machineId) {
      sheet.deleteRow(i + 1);
      return { status: 'success' };
    }
  }
  throw new Error('ไม่พบเครื่องจักรนี้');
}

// =============================
// MACHINE STATUS — สถานะเครื่องจักรรายเครื่อง (ทำงาน/ซ่อมบำรุง/หยุด/รออะไหล่)
// =============================
function getMachineStatusSheet() {
  var sheet = getOrCreateSheet(SpreadsheetApp.getActiveSpreadsheet(), SPARE_APP_CONFIG.machineStatusSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(MACHINE_STATUS_HEADERS);
  else ensureMachineStatusHeaders(sheet, MACHINE_STATUS_HEADERS);
  return sheet;
}

function getMachineStatusLogSheet() {
  var sheet = getOrCreateSheet(SpreadsheetApp.getActiveSpreadsheet(), SPARE_APP_CONFIG.machineStatusLogSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(MACHINE_STATUS_LOG_HEADERS);
  else ensureMachineStatusHeaders(sheet, MACHINE_STATUS_LOG_HEADERS);
  return sheet;
}

// ชีตที่สร้างจากเวอร์ชันก่อนยังไม่มีคอลัมน์ท้าย (Impact JSON) — เติมเฉพาะหัวที่ขาด ข้อมูลเดิมไม่ขยับ
function ensureMachineStatusHeaders(sheet, headers) {
  if (sheet.getLastColumn() < headers.length) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
}

function machineStatusNow() {
  return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
}

// เวลาในชีตอาจกลายเป็น Date object (Sheets แปลงให้เอง) — คืน string รูปแบบเดียวกันเสมอ
function machineStatusTimeText(value) {
  if (value instanceof Date) return Utilities.formatDate(value, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  return String(value || '');
}

function machineStatusParseTime(text) {
  var raw = String(text || '').trim();
  if (!raw) return null;
  var d = new Date(raw.replace(' ', 'T') + (/[zZ]|[+-]\d{2}:?\d{2}$/.test(raw) ? '' : '+07:00'));
  return isNaN(d.getTime()) ? null : d;
}

function machineStatusParseParts(raw) {
  if (!raw) return [];
  var parsed = raw;
  if (typeof raw === 'string') {
    try { parsed = JSON.parse(raw); } catch (err) { return []; }
  }
  return Array.isArray(parsed) ? parsed : [];
}

// อะไหล่ที่ผูกกับเครื่อง: เลือกจากสต็อก (มี key) หรือพิมพ์เอง (manual) — ตัดให้สั้นและปลอดภัยก่อนเก็บ
function sanitizeMachineStatusParts(raw) {
  var list = machineStatusParseParts(raw);
  if (list.length > MACHINE_STATUS_MAX_PARTS) throw new Error('ผูกอะไหล่ได้สูงสุด ' + MACHINE_STATUS_MAX_PARTS + ' รายการต่อเครื่อง');
  var clip = function(v, n) { return String(v === undefined || v === null ? '' : v).trim().slice(0, n); };
  return list.map(function(p) {
    var qty = Math.round(Number(p && p.qty_needed));
    return {
      key: clip(p && p.key, 300),
      no: clip(p && p.no, 40),
      name: clip(p && p.name, 150),
      model: clip(p && p.model, 150),
      sheet: clip(p && p.sheet, 80),
      unit: clip(p && p.unit, 20),
      qty_needed: isFinite(qty) && qty > 0 ? Math.min(qty, 9999) : 1,
      stock_at_save: isFinite(Number(p && p.stock_at_save)) ? Number(p.stock_at_save) : '',
      manual: !!(p && (p.manual === true || String(p.manual) === 'true'))
    };
  }).filter(function(p) { return p.name; });
}

function machineStatusParseImpact(raw) {
  var parsed = raw;
  if (typeof raw === 'string') {
    if (!raw) return {};
    try { parsed = JSON.parse(raw); } catch (err) { return {}; }
  }
  return parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {};
}

// ผลกระทบของ "รันได้บางส่วน" — เก็บเฉพาะช่องที่ติ๊กเลือก (ไม่ติ๊กกำลังผลิตลด ก็ไม่เก็บ %)
function sanitizeMachineImpact(raw) {
  var src = machineStatusParseImpact(raw);
  var impacts = [];
  (Array.isArray(src.impacts) ? src.impacts : []).forEach(function(k) {
    var key = String(k || '').trim();
    if (MACHINE_IMPACT_KEYS.indexOf(key) > -1 && impacts.indexOf(key) === -1) impacts.push(key);
  });
  var out = { impacts: impacts, capacity_pct: '', models: '', risk_until: '' };
  if (impacts.indexOf('slow') > -1 && src.capacity_pct !== undefined && src.capacity_pct !== null && String(src.capacity_pct).trim() !== '') {
    var pct = Math.round(Number(src.capacity_pct));
    if (!isFinite(pct) || pct < 1 || pct > 99) throw new Error('กำลังผลิตที่เหลือต้องอยู่ระหว่าง 1–99%');
    out.capacity_pct = pct;
  }
  if (impacts.indexOf('partial_models') > -1) out.models = String(src.models || '').trim().slice(0, 150);
  if (impacts.indexOf('at_risk') > -1) {
    var until = String(src.risk_until || '').trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(until) || isNaN(new Date(until + 'T00:00:00+07:00').getTime())) {
      throw new Error('"เสี่ยงหยุด" ต้องระบุวันที่ที่ต้องเปลี่ยนให้ทัน');
    }
    out.risk_until = until;
  }
  return out;
}

function machineStatusRowToObject(r) {
  return {
    machine_id: String(r[0] || ''),
    line: String(r[1] || ''),
    machine_name: String(r[2] || ''),
    status: String(r[3] || 'running'),
    reason_type: String(r[4] || ''),
    parts: machineStatusParseParts(String(r[5] || '')),
    comment: String(r[6] || ''),
    pr_ref: String(r[7] || ''),
    since: machineStatusTimeText(r[8]),
    case_id: String(r[9] || ''),
    updated_by: String(r[10] || ''),
    updated_at: machineStatusTimeText(r[11]),
    impact: machineStatusParseImpact(String(r[12] || ''))
  };
}

function machineStatusLogRowToObject(r) {
  return {
    log_id: String(r[0] || ''),
    case_id: String(r[1] || ''),
    machine_id: String(r[2] || ''),
    line: String(r[3] || ''),
    machine_name: String(r[4] || ''),
    from_status: String(r[5] || ''),
    to_status: String(r[6] || ''),
    reason_type: String(r[7] || ''),
    parts: machineStatusParseParts(String(r[8] || '')),
    comment: String(r[9] || ''),
    pr_ref: String(r[10] || ''),
    changed_by: String(r[11] || ''),
    changed_at: machineStatusTimeText(r[12]),
    prev_duration_min: Number(r[13] || 0),
    impact: machineStatusParseImpact(String(r[14] || ''))
  };
}

// ทุกคนในไลน์เปลี่ยนสถานะเครื่องของไลน์ตัวเองได้ — Admin และคนที่ไม่ได้ผูกไลน์ (ดูแลทุกไลน์) ได้ทุกไลน์
// บัญชีดูอย่างเดียว (preset ผู้บริหาร) ถูกกันที่ requireWarehouseWriter ก่อนถึงตรงนี้
function machineStatusUserCanEditLine(user, line) {
  if (normalizeRole(user && user.role) === 'admin') return true;
  var myLine = String((user && user.line) || '').trim();
  if (!myLine) return true;
  return myLine === String(line || '').trim();
}

// รวม master เครื่องจักร (Machines) กับสถานะล่าสุด — เครื่องที่ยังไม่เคยตั้งสถานะถือว่า "ทำงาน"
function getMachineStatusBoard(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'view');
  var line = String(payload.line || '').trim();
  var machines = getMachines({ authToken: payload.authToken, line: line });
  var values = getMachineStatusSheet().getDataRange().getValues();
  var byId = {};
  values.slice(1).forEach(function(r) {
    var id = String(r[0] || '').trim();
    if (id) byId[id] = machineStatusRowToObject(r);
  });
  var list = machines.map(function(m) {
    var st = byId[m.machine_id];
    var out = st ? st : {
      machine_id: m.machine_id, status: 'running', reason_type: '', parts: [], comment: '', pr_ref: '',
      since: '', case_id: '', updated_by: '', updated_at: '', impact: {}
    };
    // ชื่อ/ไลน์ยึดตาม master เสมอ (Admin เปลี่ยนชื่อเครื่องทีหลังการ์ดต้องเปลี่ยนตาม)
    out.line = m.line;
    out.machine_name = m.machine_name;
    out.can_edit = machineStatusUserCanEditLine(user, m.line);
    return out;
  });
  return { status: 'success', machines: list, generated_at: machineStatusNow() };
}

function updateMachineStatus(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return updateMachineStatusUnlocked(payload); } finally { lock.releaseLock(); }
}

function updateMachineStatusUnlocked(payload) {
  var user = requireWarehouseWriter({ authToken: payload.authToken }, 'view');
  var machineId = String(payload.machine_id || '').trim();
  if (!machineId) throw new Error('ไม่พบรหัสเครื่องจักร');
  var status = String(payload.status || '').trim();
  if (MACHINE_STATUS_KEYS.indexOf(status) === -1) throw new Error('สถานะไม่ถูกต้อง');

  var machine = null;
  getMachines({ authToken: payload.authToken, includeInactive: '1' }).some(function(m) {
    if (m.machine_id === machineId) { machine = m; return true; }
    return false;
  });
  if (!machine) throw new Error('ไม่พบเครื่องจักรนี้ในทะเบียน');
  if (!machine.active) throw new Error('เครื่องนี้ถูกปิดใช้งานในทะเบียนแล้ว');
  if (!machineStatusUserCanEditLine(user, machine.line)) throw new Error('เปลี่ยนสถานะได้เฉพาะเครื่องในไลน์ของคุณ (' + (user.line || '-') + ')');

  // "รันได้บางส่วน" ยังผลิตได้ จึงไม่ถามสาเหตุที่หยุด — ให้บอกผลกระทบ + อะไหล่ที่รอแทน
  var degraded = status === 'degraded';
  var reason = (status === 'running' || degraded) ? '' : String(payload.reason_type || '').trim();
  if (status === 'waiting_parts') reason = 'spare_part';
  if (status !== 'running' && !degraded && MACHINE_REASON_KEYS.indexOf(reason) === -1) throw new Error('กรุณาเลือกสาเหตุที่เครื่องไม่ได้ทำงาน');
  var parts = status === 'running' ? [] : sanitizeMachineStatusParts(payload.parts_json || payload.parts);
  if (status === 'waiting_parts' && !parts.length) throw new Error('สถานะ "รออะไหล่" ต้องระบุอะไหล่อย่างน้อย 1 รายการ');
  var impact = degraded ? sanitizeMachineImpact(payload.impact_json || payload.impact) : {};
  if (degraded && !parts.length && !impact.impacts.length) throw new Error('"รันได้บางส่วน" ต้องระบุอะไหล่ที่รอ หรือผลกระทบอย่างน้อย 1 อย่าง');
  if (degraded && parts.length) reason = 'spare_part';
  var comment = String(payload.comment || '').trim().slice(0, 500);
  if (status !== 'running' && reason === 'other' && !comment) throw new Error('สาเหตุ "อื่นๆ" ต้องพิมพ์คอมเมนต์อธิบาย');
  var prRef = status === 'running' ? '' : String(payload.pr_ref || '').trim().slice(0, 80);

  var sheet = getMachineStatusSheet();
  var values = sheet.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '').trim() === machineId) { rowIndex = i; break; }
  }
  var prev = rowIndex > -1 ? machineStatusRowToObject(values[rowIndex]) : null;
  var prevStatus = prev ? prev.status : 'running';
  var now = machineStatusNow();
  var statusChanged = prevStatus !== status;

  // Since = เวลาที่เข้าสู่สถานะปัจจุบัน — แก้แค่คอมเมนต์/อะไหล่ในสถานะเดิม ห้ามรีเซ็ตเวลา ไม่งั้นนับชั่วโมงหยุดผิด
  var since = (!statusChanged && prev && prev.since) ? prev.since : now;
  var caseId = '';
  if (status !== 'running') {
    caseId = (prev && prev.case_id && prevStatus !== 'running') ? prev.case_id
      : 'MSC-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + Utilities.getUuid().slice(0, 6);
  }
  var logCaseId = caseId || (prev && prev.case_id) || '';

  var prevDurationMin = 0;
  if (statusChanged && prev && prev.since) {
    var sinceDate = machineStatusParseTime(prev.since);
    if (sinceDate) prevDurationMin = Math.max(0, Math.round((Date.now() - sinceDate.getTime()) / 60000));
  }

  var partsJson = JSON.stringify(parts);
  var impactJson = degraded ? JSON.stringify(impact) : '';
  var row = [machineId, machine.line, machine.machine_name, status, reason, partsJson, comment, prRef, since, caseId, user.username || '', now, impactJson];
  if (rowIndex > -1) sheet.getRange(rowIndex + 1, 1, 1, MACHINE_STATUS_HEADERS.length).setValues([row]);
  else sheet.appendRow(row);

  getMachineStatusLogSheet().appendRow([
    'MSL-' + Utilities.getUuid(), logCaseId, machineId, machine.line, machine.machine_name,
    prevStatus, status, reason, partsJson, comment, prRef, user.username || '', now, prevDurationMin, impactJson
  ]);

  var saved = machineStatusRowToObject(row);
  saved.can_edit = true;
  return { status: 'success', machine: saved };
}

// ประวัติการเปลี่ยนสถานะ — ใช้ทั้ง Timeline รายเครื่อง และสถิติรวม (ชั่วโมงหยุด/อะไหล่ที่ทำให้หยุดบ่อย)
function getMachineStatusHistory(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var machineId = String(payload.machine_id || '').trim();
  var line = String(payload.line || '').trim();
  var days = Math.min(400, Math.max(1, Number(payload.days || 90) || 90));
  var cutoff = new Date(Date.now() - days * 24 * 60 * 60 * 1000);
  var values = getMachineStatusLogSheet().getDataRange().getValues();
  var out = [];
  for (var i = values.length - 1; i >= 1 && out.length < 3000; i -= 1) {
    var item = machineStatusLogRowToObject(values[i]);
    if (!item.log_id) continue;
    if (machineId && item.machine_id !== machineId) continue;
    if (line && item.line !== line) continue;
    var at = machineStatusParseTime(item.changed_at);
    if (at && at < cutoff) break;
    out.push(item);
  }
  return { status: 'success', history: out, days: days };
}

// ════════════════════════════════════════════════════════════════════════
// 🏷️ ทะเบียนชิ้น (Part Tags)
// ตอนเบิกออก ถ้า Category ของอะไหล่ถูกตั้งให้ "ต้องออกเลข" ระบบจะสร้างเลขประจำชิ้น
// วิ่งต่อจากเลขล่าสุดของ prefix นั้น 1 เลขต่อ 1 ชิ้น (qty 3 = 3 เลข) แล้วส่งเลขกลับไป
// ให้หน้าเว็บโชว์ ช่างจะได้เขียน/แปะเลขนั้นลงบนของจริงและตามสถานะได้ภายหลัง
// ════════════════════════════════════════════════════════════════════════
function getPartTagsSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.partTagsSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(PART_TAG_HEADERS);
  return sheet;
}

function getPartTagGroupsSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.partTagGroupsSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(PART_TAG_GROUP_HEADERS);
  return sheet;
}

function getPartTagGroupItemsSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.partTagGroupItemsSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(PART_TAG_GROUP_ITEM_HEADERS);
  return sheet;
}

// prefix เริ่มต้นจากชื่อกลุ่ม — เอาเฉพาะ A-Z/0-9 4 ตัวแรก ถ้าเป็นไทยล้วนจะได้ค่าว่าง จึงใช้ TAG
function defaultPartTagPrefix(name) {
  var cleaned = String(name || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  return cleaned ? cleaned.slice(0, 4) : 'TAG';
}

// identity key ของอะไหล่ 1 รายการ — ต้องตรงกับ getItemIdentityKey ฝั่งหน้าเว็บที่กัน "No." ซ้ำ
// ข้าม sheet อยู่แล้ว (no + sheetName + model + partName) ใช้ตัดสินว่าชิ้นนี้อยู่ในกลุ่มแท็กไหน
function normalizePartTagItemKey(partNo, sheetName, model, partName) {
  return [partNo, sheetName, model, partName].map(function (v) {
    return String(v === undefined || v === null ? '' : v).trim();
  }).join('::').toLowerCase();
}

function rowToPartTagGroup(r) {
  var startNumber = parseInt(r[3], 10);
  var digits = parseInt(r[4], 10);
  return {
    group_id: String(r[0] || ''),
    name: String(r[1] || ''),
    prefix: String(r[2] || ''),
    // เลขเริ่มต้น/จำนวนหลัก — ใช้ตอนยังไม่เคยออกเลขให้ prefix นี้เลย เพื่อให้ "สานต่อ" เลขจากระบบ
    // เดิม (เช่น CWM System ใช้ SC-001..SC-039 แล้ว อยากให้กลุ่มนี้ออกต่อจาก SC-040)
    start_number: (!isNaN(startNumber) && startNumber > 0) ? startNumber : 1,
    digits: (!isNaN(digits) && digits > 0) ? digits : 5,
    active: String(r[5]).toUpperCase() !== 'FALSE',
    created_by: String(r[6] || ''),
    created_at: String(r[7] || ''),
    updated_by: String(r[8] || ''),
    updated_at: String(r[9] || '')
  };
}

function rowToPartTagGroupItem(r) {
  return {
    group_id: String(r[0] || ''),
    part_no: String(r[1] || ''),
    sheet_name: String(r[2] || ''),
    model: String(r[3] || ''),
    part_name: String(r[4] || ''),
    category: String(r[5] || ''),
    added_by: String(r[6] || ''),
    added_at: String(r[7] || '')
  };
}

function getPartTagGroupsList() {
  var values = getPartTagGroupsSheet().getDataRange().getValues();
  if (values.length <= 1) return [];
  return values.slice(1).filter(function (r) { return String(r[0] || '').trim(); }).map(rowToPartTagGroup);
}

// groupId ระบุ = กรองเฉพาะสมาชิกของกลุ่มนั้น, ไม่ระบุ = คืนสมาชิกทุกกลุ่ม (ใช้ตอนหา rule ของอะไหล่ที่กำลังเบิก)
function getPartTagGroupItemsList(groupId) {
  var values = getPartTagGroupItemsSheet().getDataRange().getValues();
  if (values.length <= 1) return [];
  var list = values.slice(1).filter(function (r) { return String(r[0] || '').trim(); }).map(rowToPartTagGroupItem);
  if (groupId) list = list.filter(function (it) { return it.group_id === groupId; });
  return list;
}

function getPartTagGroups(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var groups = getPartTagGroupsList();
  var countByGroup = {};
  getPartTagGroupItemsList().forEach(function (it) { countByGroup[it.group_id] = (countByGroup[it.group_id] || 0) + 1; });
  groups.forEach(function (g) { g.item_count = countByGroup[g.group_id] || 0; });
  return {
    status: 'success',
    statuses: PART_TAG_STATUSES,
    max_per_transaction: Number(SPARE_APP_CONFIG.partTagMaxPerTransaction) || 50,
    groups: groups
  };
}

// รวมกลุ่ม+สมาชิกเป็น flat list เดียว ให้หน้าเว็บโหลดครั้งเดียวแล้วเช็คได้ทุกแถวใน Issue Cart
// โดยไม่ต้องยิง request แยกทีละชิ้น (เฉพาะกลุ่มที่ active เท่านั้น)
function getPartTagAssignments(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var groupById = {};
  getPartTagGroupsList().forEach(function (g) { groupById[g.group_id] = g; });
  // เลขถัดไปของแต่ละกลุ่ม — ให้หน้าเว็บเสนอเป็นค่าเริ่มต้นได้สำหรับของที่ยังไม่มีเลขติดมา
  var existingTagRows = getPartTagsSheet().getDataRange().getValues();
  var nextByGroup = {};
  Object.keys(groupById).forEach(function (gid) {
    var g = groupById[gid];
    nextByGroup[gid] = g.prefix + '-' +
      padPartTagRunning(nextPartTagRunning(existingTagRows, g.prefix, g.start_number), g.digits);
  });
  var assignments = getPartTagGroupItemsList().map(function (it) {
    var group = groupById[it.group_id];
    if (!group) return null; // สมาชิกกำพร้า (กลุ่มถูกลบไปแล้วแต่ลบไม่ครบ) — ข้ามไปเงียบๆ
    return {
      key: normalizePartTagItemKey(it.part_no, it.sheet_name, it.model, it.part_name),
      part_no: it.part_no, sheet_name: it.sheet_name, model: it.model, part_name: it.part_name,
      group_id: it.group_id, group_name: group.name, prefix: group.prefix,
      start_number: group.start_number, digits: group.digits, active: group.active,
      next_tag_no: nextByGroup[it.group_id] || ''
    };
  }).filter(Boolean);
  return { status: 'success', assignments: assignments };
}

function createPartTagGroup(payload) {
  var user = requireAdminUser({ authToken: payload.authToken });
  var name = String(payload.name || '').trim();
  if (!name) throw new Error('กรุณาระบุชื่อกลุ่มแท็ก');
  var dup = getPartTagGroupsList().some(function (g) { return g.name.trim().toLowerCase() === name.toLowerCase(); });
  if (dup) throw new Error('มีกลุ่มแท็กชื่อนี้อยู่แล้ว');
  var prefix = String(payload.prefix || '').trim().toUpperCase().replace(/[^A-Z0-9-]/g, '');
  if (!prefix) prefix = defaultPartTagPrefix(name);
  var startNumber = parseInt(payload.start_number, 10);
  if (isNaN(startNumber) || startNumber < 1) startNumber = 1;
  var digits = parseInt(payload.digits, 10);
  if (isNaN(digits) || digits < 1) digits = 5;
  if (digits > 10) digits = 10; // กันพิมพ์ผิดเป็นเลขหลักเยอะเกินจำเป็น
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var groupId = 'PTG-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + Utilities.getUuid().slice(0, 8);
  getPartTagGroupsSheet().appendRow([groupId, name, prefix, startNumber, digits, true, user.username, now, user.username, now]);
  return { status: 'success', group_id: groupId };
}

function updatePartTagGroup(payload) {
  var user = requireAdminUser({ authToken: payload.authToken });
  var groupId = String(payload.group_id || '').trim();
  if (!groupId) throw new Error('ไม่พบกลุ่มแท็ก');
  var sheet = getPartTagGroupsSheet();
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '') !== groupId) continue;
    var name = payload.name !== undefined ? String(payload.name).trim() : String(values[i][1] || '');
    if (!name) throw new Error('กรุณาระบุชื่อกลุ่มแท็ก');
    var prefix = payload.prefix !== undefined
      ? (String(payload.prefix).trim().toUpperCase().replace(/[^A-Z0-9-]/g, '') || defaultPartTagPrefix(name))
      : String(values[i][2] || '');
    var startNumber = payload.start_number !== undefined ? parseInt(payload.start_number, 10) : Number(values[i][3]);
    if (isNaN(startNumber) || startNumber < 1) startNumber = 1;
    var digits = payload.digits !== undefined ? parseInt(payload.digits, 10) : Number(values[i][4]);
    if (isNaN(digits) || digits < 1) digits = 5;
    if (digits > 10) digits = 10;
    var active = payload.active !== undefined
      ? (String(payload.active) === '1' || String(payload.active).toLowerCase() === 'true')
      : (String(values[i][5]).toUpperCase() !== 'FALSE');
    var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    sheet.getRange(i + 1, 1, 1, PART_TAG_GROUP_HEADERS.length)
      .setValues([[groupId, name, prefix, startNumber, digits, active, values[i][6] || user.username, values[i][7] || now, user.username, now]]);
    return { status: 'success' };
  }
  throw new Error('ไม่พบกลุ่มแท็กนี้');
}

// ลบกลุ่ม + สมาชิกทั้งหมดของกลุ่มนั้น (cascade) — เลขที่เคยออกไปแล้วใน PartTags ยังอยู่ครบ ไม่ถูกลบ
function deletePartTagGroup(payload) {
  requireAdminUser({ authToken: payload.authToken });
  var groupId = String(payload.group_id || '').trim();
  if (!groupId) throw new Error('ไม่พบกลุ่มแท็ก');
  var sheet = getPartTagGroupsSheet();
  var values = sheet.getDataRange().getValues();
  var found = false;
  for (var i = values.length - 1; i >= 1; i -= 1) {
    if (String(values[i][0] || '') === groupId) { sheet.deleteRow(i + 1); found = true; break; }
  }
  if (!found) throw new Error('ไม่พบกลุ่มแท็กนี้');
  var itemsSheet = getPartTagGroupItemsSheet();
  var itemsValues = itemsSheet.getDataRange().getValues();
  for (var j = itemsValues.length - 1; j >= 1; j -= 1) {
    if (String(itemsValues[j][0] || '') === groupId) itemsSheet.deleteRow(j + 1);
  }
  return { status: 'success' };
}

function getPartTagGroupItems(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var groupId = String(payload.group_id || '').trim();
  if (!groupId) throw new Error('ไม่พบกลุ่มแท็ก');
  return { status: 'success', items: getPartTagGroupItemsList(groupId) };
}

function addPartTagGroupItem(payload) {
  var user = requireAdminUser({ authToken: payload.authToken });
  var groupId = String(payload.group_id || '').trim();
  if (!groupId) throw new Error('ไม่พบกลุ่มแท็ก');
  var partName = String(payload.part_name || '').trim();
  if (!partName) throw new Error('กรุณาระบุชื่ออะไหล่');
  var partNo = String(payload.part_no || '').trim();
  var sheetName = String(payload.sheet_name || '').trim();
  var model = String(payload.model || '').trim();
  var key = normalizePartTagItemKey(partNo, sheetName, model, partName);
  var dup = getPartTagGroupItemsList(groupId).some(function (it) {
    return normalizePartTagItemKey(it.part_no, it.sheet_name, it.model, it.part_name) === key;
  });
  if (dup) throw new Error('อะไหล่นี้อยู่ในกลุ่มนี้แล้ว');
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  getPartTagGroupItemsSheet().appendRow([groupId, partNo, sheetName, model, partName, String(payload.category || ''), user.username, now]);
  return { status: 'success' };
}

function removePartTagGroupItem(payload) {
  requireAdminUser({ authToken: payload.authToken });
  var groupId = String(payload.group_id || '').trim();
  var key = normalizePartTagItemKey(payload.part_no, payload.sheet_name, payload.model, payload.part_name);
  var sheet = getPartTagGroupItemsSheet();
  var values = sheet.getDataRange().getValues();
  for (var i = values.length - 1; i >= 1; i -= 1) {
    if (String(values[i][0] || '') !== groupId) continue;
    if (normalizePartTagItemKey(values[i][1], values[i][2], values[i][3], values[i][4]) === key) {
      sheet.deleteRow(i + 1);
      return { status: 'success' };
    }
  }
  throw new Error('ไม่พบอะไหล่นี้ในกลุ่ม');
}

// หากลุ่มแท็กที่ "ชิ้นนี้เป๊ะๆ" (partNo+sheetName+model+partName) เป็นสมาชิกอยู่ และกลุ่มนั้น active อยู่
function resolvePartTagRule(payload) {
  var items = getPartTagGroupItemsList();
  var key = normalizePartTagItemKey(payload.partNo, payload.sheetName, payload.model, payload.partName);
  var match = items.filter(function (it) {
    return normalizePartTagItemKey(it.part_no, it.sheet_name, it.model, it.part_name) === key;
  })[0];
  // สมาชิกที่บันทึกไว้ตอน Sheet Name ยังว่าง (เพิ่มมือในชีท หรือมาจาก pool ที่ไม่มีชื่อชีต)
  // ให้เทียบแบบไม่สนชีตเพื่อไม่ให้ตกหล่น — จำกัดเฉพาะแถวที่ Sheet Name ว่างจริงๆ เท่านั้น
  // จะได้ไม่กระทบการกัน "No." ซ้ำข้ามชีตของแถวที่ระบุชีตไว้ครบ
  if (!match) {
    var keyNoSheet = normalizePartTagItemKey(payload.partNo, '', payload.model, payload.partName);
    match = items.filter(function (it) {
      return !String(it.sheet_name || '').trim() &&
        normalizePartTagItemKey(it.part_no, '', it.model, it.part_name) === keyNoSheet;
    })[0];
  }
  // สุดท้ายเทียบแค่ No.+Sheet — กัน model/name ไม่ตรงกันเป๊ะๆ เพราะ Admin เพิ่มสมาชิกจาก
  // pool ค้นหาข้ามไลน์ (raw, ไม่ normalize) แต่ตอนเบิกจริง payload มาจาก partsData
  // (ผ่าน normalizeRecord) ซึ่งอาจฟอร์แมตบางฟิลด์ต่างกันเล็กน้อย ทั้งที่เป็นแถวเดียวกันจริงๆ
  // No.+Sheet คือคีย์เดียวกับที่แอปนี้ใช้กัน "No." ซ้ำข้ามชีตอยู่แล้วในจุดอื่นๆ
  if (!match) {
    var looseKey = normalizePartTagItemKey(payload.partNo, payload.sheetName, '', '');
    match = items.filter(function (it) {
      return normalizePartTagItemKey(it.part_no, it.sheet_name, '', '') === looseKey;
    })[0];
  }
  if (!match) return { require_tag: false, prefix: '', start_number: 1, digits: 5 };
  var group = getPartTagGroupsList().filter(function (g) { return g.group_id === match.group_id; })[0];
  if (!group || !group.active) return { require_tag: false, prefix: '', start_number: 1, digits: 5 };
  return { require_tag: true, prefix: group.prefix, start_number: group.start_number, digits: group.digits, group_name: group.name };
}

function rowToPartTag(r) {
  return {
    tag_no: String(r[0] || ''),
    part_no: String(r[1] || ''),
    part_name: String(r[2] || ''),
    model: String(r[3] || ''),
    category: String(r[4] || ''),
    line: String(r[5] || ''),
    sheet_name: String(r[6] || ''),
    unit: String(r[7] || ''),
    machine: String(r[8] || ''),
    reason: String(r[9] || ''),
    // ต้อง normalize ทุกคอลัมน์ที่เป็นวัน-เวลา — Sheets แปลงสตริงที่ appendRow เขียนลง
    // ไปเป็น Date object ให้เอง ถ้าอ่านด้วย String(dateObj) ตรงๆ จะได้ toString() ดิบ
    // (เช่น "Fri Jul 31 2026 13:01:57 GMT+0700 (เวลาอินโดจีน)") ซึ่งทั้งแสดงผลรก
    // และเมื่อส่งค่านี้กลับไปที่ returnLogEntry เป็น timestamp มันจะ parse ไม่ตรงกับ
    // เวลาจริงในแถว Log (ดู normalizeLogTimestamp / logTimestampsMatch) ทำให้หา
    // รายการเบิกต้นทางไม่เจอ คืนของไม่ได้เลย
    issued_at: normalizeLogTimestamp(r[10]),
    issued_by: String(r[11] || ''),
    status: String(r[12] || ''),
    status_at: normalizeLogTimestamp(r[13]),
    status_by: String(r[14] || ''),
    remark: String(r[15] || ''),
    installed_at: normalizeLogTimestamp(r[16]),
    removed_at: normalizeLogTimestamp(r[17]),
    log_ref: normalizeLogTimestamp(r[18])
  };
}

// ลบเลขประจำชิ้นที่ออกจากแถว Log นั้น — ใช้ตอน "คืนรายการ" เพื่อให้เลขเดิมกลับมาใช้ได้
// (nextPartTagRunning ไล่จากเลขที่มีอยู่จริง พอลบแถวออกเลขเดิมจึงถูกหยิบมาใช้ซ้ำเอง)
// แถวเก่าที่ออกก่อนมีคอลัมน์ Log Ref จะ fallback ไปเทียบเวลาเบิก + ชื่ออะไหล่แทน
function deletePartTagsForLogEntry(logTimestamp, partName) {
  var removed = [];
  try {
    var target = normalizeLogTimestamp(logTimestamp);
    if (!target) return removed;
    var wantName = String(partName || '').trim().toLowerCase();
    var sheet = getPartTagsSheet();
    var values = sheet.getDataRange().getValues();
    var logRefIdx = PART_TAG_HEADERS.indexOf('Log Ref');
    var issuedAtIdx = PART_TAG_HEADERS.indexOf('Issued At');
    for (var i = values.length - 1; i >= 1; i -= 1) {
      var row = values[i];
      if (!String(row[0] || '').trim()) continue;
      var ref = normalizeLogTimestamp(row[logRefIdx]);
      var matched = ref ? (ref === target) : false;
      if (!matched) {
        // แถวเก่าไม่มี Log Ref — เทียบเวลาเบิกกับชื่ออะไหล่แทน
        var issuedAt = normalizeLogTimestamp(row[issuedAtIdx]);
        var rowName = String(row[2] || '').trim().toLowerCase();
        matched = !ref && issuedAt === target && (!wantName || rowName === wantName);
      }
      if (!matched) continue;
      removed.push(String(row[0] || ''));
      sheet.deleteRow(i + 1);
    }
  } catch (err) {
    // ลบเลขไม่สำเร็จต้องไม่ทำให้การคืน (ที่คืนสต็อกไปแล้ว) พัง — แจ้งไว้ใน log พอ
    Logger.log('deletePartTagsForLogEntry warning: ' + (err && err.message ? err.message : err));
  }
  return removed.reverse();
}

// เลขวิ่งถัดไปของ prefix — ไล่จากเลขที่มีอยู่จริงในชีท เอาค่ามากสุด +1
// (เรียกอยู่ใต้ LockService ของ processTransaction แล้ว จึงไม่ออกเลขซ้ำกันเอง)
// startNumber: ถ้ายังไม่เคยมีเลขของ prefix นี้ในทะเบียนเลย ให้เริ่มที่เลขนี้แทน 1
// (ใช้ตอน "สานต่อ" เลขจากระบบเดิมที่ใช้อยู่ก่อนแล้ว เช่น CWM System ใช้ SC-001..SC-039 อยู่นอกระบบนี้)
function nextPartTagRunning(existingRows, prefix, startNumber) {
  var max = 0;
  var head = String(prefix || '') + '-';
  for (var i = 1; i < existingRows.length; i += 1) {
    var tag = String(existingRows[i][0] || '');
    if (tag.indexOf(head) !== 0) continue;
    var running = parseInt(tag.slice(head.length), 10);
    if (!isNaN(running) && running > max) max = running;
  }
  if (max > 0) return max + 1;
  var start = Number(startNumber) || 1;
  return start > 0 ? start : 1;
}

// payload.process ของการเบิกอาจถูกต่อท้ายด้วย ' | note: ...' จากหน้าเว็บ
// คอลัมน์ Line ในทะเบียนต้องเก็บแค่ชื่อไลน์ ไม่เอาโน๊ตติดมาด้วย
function partTagLineFromProcess(process) {
  return String(process || '').split('| note:')[0].replace(/\s+$/, '');
}

function padPartTagRunning(n, digits) {
  var width = Number(digits) || 5;
  var s = String(n);
  while (s.length < width) s = '0' + s;
  return s;
}

// สร้างเลขประจำชิ้นสำหรับการเบิกออก 1 ครั้ง — คืน { tags: [...], skipped_reason: '' }
// ห้าม throw: การออกเลขล้มเหลวต้องไม่ทำให้การเบิก (ที่ตัด stock ไปแล้ว) พังทั้งรายการ
function parsePartTagNosInput(raw) {
  return String(raw || '').split(/[,\n]/).map(function (s) { return String(s || '').trim(); })
    .filter(function (s) { return !!s; });
}

// ตรวจเลขที่ช่างกรอกมาก่อนแตะ stock — ถ้าผิดต้อง throw ตั้งแต่ยังไม่ได้เขียนอะไรลงชีท
// ของในคลังมีเลขติดอยู่แล้ว เลขเดิมจึงถูกเบิกซ้ำได้เมื่อชิ้นนั้นถูกถอด/คืนกลับมา
// แต่ถ้าเลขนั้น "ยังติดตั้งอยู่" แปลว่ากรอกผิดชิ้น ต้องบล็อกไว้
function validatePartTagNosForIssue(payload, pieces) {
  var rule = resolvePartTagRule(payload);
  if (!rule.require_tag) return { require_tag: false, tags: [] };
  var wanted = parsePartTagNosInput(payload.tagNos);
  if (!wanted.length) return { require_tag: true, tags: [], rule: rule }; // ไม่ได้กรอกมา → ออกเลขให้อัตโนมัติ
  if (wanted.length !== pieces) {
    throw new Error('จำนวนเลขประจำชิ้นไม่ตรงกับจำนวนที่เบิก: กรอกมา ' + wanted.length +
      ' เลข แต่เบิก ' + pieces + ' ชิ้น');
  }
  var seen = {};
  for (var d = 0; d < wanted.length; d += 1) {
    var key = wanted[d].toLowerCase();
    if (seen[key]) throw new Error('เลขประจำชิ้นซ้ำกันในรายการเดียวกัน: ' + wanted[d]);
    seen[key] = true;
  }
  var values = getPartTagsSheet().getDataRange().getValues();
  for (var i = 1; i < values.length; i += 1) {
    var existingNo = String(values[i][0] || '').trim();
    if (!existingNo) continue;
    for (var w = 0; w < wanted.length; w += 1) {
      if (existingNo.toLowerCase() !== wanted[w].toLowerCase()) continue;
      var status = String(values[i][12] || '').trim();
      if (status === PART_TAG_STATUS_INSTALLED) {
        throw new Error('เลข ' + existingNo + ' ยังติดตั้งอยู่ที่เครื่อง ' + (String(values[i][8] || '') || '-') +
          ' — ตรวจเลขบนตัวของอีกครั้ง หรือถอดชิ้นนั้นออกจากระบบก่อน');
      }
    }
  }
  return { require_tag: true, tags: wanted, rule: rule };
}

function createPartTagsForIssue(payload, issuedBy, qtyPieces, txnTimestamp) {
  var result = { tags: [], required: false, skipped_reason: '' };
  try {
    var rule = resolvePartTagRule(payload);
    result.required = !!rule.require_tag;
    if (!rule.require_tag) return result;
    var pieces = Math.floor(Math.abs(Number(qtyPieces) || 0));
    if (pieces <= 0) return result;
    var cap = Number(SPARE_APP_CONFIG.partTagMaxPerTransaction) || 50;
    if (pieces > cap) {
      result.skipped_reason = 'จำนวน ' + pieces + ' ชิ้นเกินลิมิตออกเลขต่อครั้ง (' + cap + ') — ยังไม่ได้ออกเลขให้ กรุณาแยกเบิกหรือแจ้งผู้ดูแลระบบ';
      return result;
    }
    var suppliedTags = parsePartTagNosInput(payload.tagNos);
    var sheet = getPartTagsSheet();
    var existing = sheet.getDataRange().getValues();
    var running = nextPartTagRunning(existing, rule.prefix, rule.start_number);
    // ใช้เวลาเดียวกับแถว Log ที่คู่กัน เพื่อให้ผูกกลับหากันได้ตอนคืนรายการ
    var now = String(txnTimestamp || '') || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    // หาแถวเดิมของแต่ละเลขไว้ก่อน — ชิ้นที่เคยถอด/คืนกลับมาแล้วเบิกออกไปใหม่ ต้องอัปเดต
    // แถวเดิมของมัน ไม่ใช่สร้างแถวใหม่ซ้ำเลขเดียวกัน
    var rowIndexByTagNo = {};
    for (var e = 1; e < existing.length; e += 1) {
      var no = String(existing[e][0] || '').trim();
      if (no) rowIndexByTagNo[no.toLowerCase()] = e + 1; // แถวจริงในชีท (1-based)
    }

    var autoUsed = 0;
    var newRows = [];
    for (var i = 0; i < pieces; i += 1) {
      // เลขที่ช่างอ่านจากตัวของมาก่อนเสมอ ถ้าไม่ได้กรอก (ของยังไม่มีเลข) ค่อยออกเลขใหม่ให้
      var tagNo = suppliedTags[i] || (rule.prefix + '-' + padPartTagRunning(running + autoUsed, rule.digits));
      if (!suppliedTags[i]) autoUsed += 1;
      result.tags.push(tagNo);
      var rowValues = [
        tagNo,
        payload.partNo || '',
        payload.partName || '',
        payload.model || '',
        payload.category || '',
        partTagLineFromProcess(payload.process),
        payload.sheetName || '',
        payload.unit || 'PCS',
        payload.machine || '',
        payload.reason || '',
        now,
        issuedBy || '',
        // บังคับเลือกเครื่องตั้งแต่ตอนเบิกแล้ว จึงถือว่าติดตั้งเลย ไม่ต้องมาไล่กดเปลี่ยนทีหลัง
        PART_TAG_STATUS_ON_ISSUE,
        now,
        issuedBy || '',
        payload.reasonRemark || '',
        now, // Installed At
        '',  // Removed At (เบิกออกไปรอบใหม่ = ล้างวันถอดของรอบก่อน)
        now  // Log Ref — timestamp ของแถว Log ที่ออกเลขนี้
      ];
      var existingRow = rowIndexByTagNo[String(tagNo).toLowerCase()];
      if (existingRow) {
        sheet.getRange(existingRow, 1, 1, PART_TAG_HEADERS.length).setValues([rowValues]);
      } else {
        newRows.push(rowValues);
      }
    }
    if (newRows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, PART_TAG_HEADERS.length).setValues(newRows);
    }
  } catch (err) {
    result.tags = [];
    result.skipped_reason = 'ออกเลขประจำชิ้นไม่สำเร็จ: ' + (err && err.message ? err.message : err);
    Logger.log('createPartTagsForIssue warning: ' + result.skipped_reason);
  }
  return result;
}

function getPartTags(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var values = getPartTagsSheet().getDataRange().getValues();
  var list = values.length <= 1 ? [] : values.slice(1)
    .filter(function (r) { return String(r[0] || '').trim(); })
    .map(rowToPartTag);
  var tagNo = String(payload.tag_no || '').trim().toLowerCase();
  var partNo = String(payload.part_no || '').trim().toLowerCase();
  var machine = String(payload.machine || '').trim().toLowerCase();
  var status = String(payload.status || '').trim();
  var line = String(payload.line || '').trim().toLowerCase();
  var q = String(payload.q || '').trim().toLowerCase();
  if (tagNo) list = list.filter(function (t) { return t.tag_no.toLowerCase().indexOf(tagNo) > -1; });
  if (partNo) list = list.filter(function (t) { return t.part_no.toLowerCase() === partNo; });
  if (machine) list = list.filter(function (t) { return t.machine.toLowerCase().indexOf(machine) > -1; });
  if (status) list = list.filter(function (t) { return t.status === status; });
  if (line) list = list.filter(function (t) { return t.line.toLowerCase().indexOf(line) > -1; });
  if (q) {
    list = list.filter(function (t) {
      return [t.tag_no, t.part_no, t.part_name, t.model, t.machine, t.issued_by, t.remark]
        .join(' ').toLowerCase().indexOf(q) > -1;
    });
  }
  var limit = Number(payload.limit || 0);
  list = list.reverse(); // ล่าสุดขึ้นก่อน
  if (limit > 0) list = list.slice(0, limit);
  return { status: 'success', statuses: PART_TAG_STATUSES, tags: list };
}

function updatePartTagStatus(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'issue_part');
  var tagNo = String(payload.tag_no || '').trim();
  if (!tagNo) throw new Error('ไม่พบเลขประจำชิ้น');
  var nextStatus = String(payload.status || '').trim();
  if (PART_TAG_STATUSES.indexOf(nextStatus) === -1) {
    throw new Error('สถานะไม่ถูกต้อง (ใช้ได้: ' + PART_TAG_STATUSES.join(', ') + ')');
  }
  var sheet = getPartTagsSheet();
  var values = sheet.getDataRange().getValues();
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '').trim() === tagNo) {
      var machine = payload.machine !== undefined ? String(payload.machine).trim() : String(values[i][8] || '');
      var remark = payload.remark !== undefined ? String(payload.remark).trim() : String(values[i][15] || '');
      // จับวันที่ติดตั้ง/ถอด ให้เหมือน CWM System (ถอดแล้ว 2026-07-28)
      // ติดตั้งใหม่รอบถัดไป = เขียน Installed At ทับ และล้าง Removed At ให้เริ่มนับรอบใหม่
      var installedAt = String(values[i][16] || '');
      var removedAt = String(values[i][17] || '');
      if (nextStatus === PART_TAG_STATUS_INSTALLED) {
        installedAt = now;
        removedAt = '';
      } else if (nextStatus === PART_TAG_STATUS_REMOVED) {
        removedAt = now;
      }
      sheet.getRange(i + 1, 9).setValue(machine);
      sheet.getRange(i + 1, 13, 1, 3).setValues([[nextStatus, now, user.username]]);
      sheet.getRange(i + 1, 16, 1, 3).setValues([[remark, installedAt, removedAt]]);
      return { status: 'success', tag_no: tagNo, new_status: nextStatus, installed_at: installedAt, removed_at: removedAt };
    }
  }
  throw new Error('ไม่พบเลขประจำชิ้น ' + tagNo + ' ในทะเบียน');
}

function getPurchaseHistoryImportLogSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.purchaseHistoryImportLogSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(PURCHASE_HISTORY_IMPORT_LOG_HEADERS);
  return sheet;
}

function normalizePurchaseImportValue(value) {
  return String(value || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function buildPurchaseImportDuplicateKeys(item) {
  var line = normalizePurchaseImportValue(item.line);
  var model = normalizePurchaseImportValue(item.model);
  var qty = Number(item.qty_ordered || 0);
  var hash = normalizePurchaseImportValue(item.source_file_hash);
  var fileName = normalizePurchaseImportValue(item.source_file_name);
  var period = normalizePurchaseImportValue(item.request_period);
  return {
    hashKey: hash && line && model && qty > 0 ? [hash, line, model, qty].join('|') : '',
    fallbackKey: fileName && period && line && model && qty > 0 ? [fileName, period, line, model, qty].join('|') : ''
  };
}

function buildPurchaseImportRequestId(item) {
  var hashOrFile = normalizePurchaseImportValue(item.source_file_hash).slice(0, 12) || normalizePurchaseImportValue(item.source_file_name);
  var parts = [hashOrFile, item.line, item.model, Number(item.qty_ordered || 0)].map(function(value) {
    return normalizePurchaseImportValue(value).replace(/[^a-z0-9ก-๙._-]+/g, '-').replace(/^-+|-+$/g, '');
  }).filter(Boolean);
  return ('PDF-' + (parts.join('-') || Utilities.getUuid())).slice(0, 180);
}

function findPurchaseImportDuplicate(values, item) {
  var target = buildPurchaseImportDuplicateKeys(item);
  for (var i = 1; i < values.length; i += 1) {
    var row = values[i];
    if (toBoolean(row[22], false)) continue;
    var current = buildPurchaseImportDuplicateKeys({
      line: row[5], model: row[9], qty_ordered: row[10], source_file_name: row[26], source_file_hash: row[27], request_period: row[30]
    });
    if (target.hashKey && current.hashKey === target.hashKey) return { rowIndex: i, historyId: String(row[0] || ''), keyType: 'hash' };
    if (!target.hashKey && target.fallbackKey && current.fallbackKey === target.fallbackKey) return { rowIndex: i, historyId: String(row[0] || ''), keyType: 'fallback' };
  }
  return null;
}

function checkPurchaseHistoryImportDuplicates(payload) {
  requirePurchaseHistoryEditor({ authToken: payload.authToken });
  var items = Array.isArray(payload.items) ? payload.items : [];
  var values = getPurchaseHistorySheet().getDataRange().getValues();
  var seen = {};
  return {
    status: 'success',
    duplicates: items.map(function(item, index) {
      var duplicate = findPurchaseImportDuplicate(values, item);
      if (duplicate) return { index: index, history_id: duplicate.historyId, key_type: duplicate.keyType };
      var keys = buildPurchaseImportDuplicateKeys(item);
      var key = keys.hashKey || keys.fallbackKey;
      if (key && seen[key] !== undefined) return { index: index, history_id: '', key_type: 'batch', duplicate_of_index: seen[key] };
      if (key) seen[key] = index;
      return null;
    }).filter(Boolean)
  };
}

function importPurchaseHistoryPdfBatch(payload) {
  var user = requirePurchaseHistoryEditor({ authToken: payload.authToken });
  var items = Array.isArray(payload.items) ? payload.items : [];
  var files = Array.isArray(payload.files) ? payload.files : [];
  var batchId = String(payload.import_batch_id || ('PHIMP-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + Utilities.getUuid().slice(0, 8)));
  var sheet = getPurchaseHistorySheet();
  var values = sheet.getDataRange().getValues();
  var imported = 0;
  var skipped = 0;
  var reviewRequired = 0;
  var fileStats = {};

  files.forEach(function(file) {
    fileStats[file.file_name] = { total: Number(file.total_rows || 0), imported: 0, skipped: 0, review: Number(file.review_required_rows || 0), reviewItemsSeen: 0 };
  });

  items.forEach(function(item) {
    var fileName = String(item.source_file_name || '');
    if (!fileStats[fileName]) fileStats[fileName] = { total: 0, imported: 0, skipped: 0, review: 0, reviewItemsSeen: 0 };
    if (item.review_required || !String(item.part_name || '').trim() || !String(item.model || '').trim() || Number(item.qty_ordered || 0) <= 0) {
      reviewRequired += 1;
      fileStats[fileName].reviewItemsSeen += 1;
      if (fileStats[fileName].reviewItemsSeen > fileStats[fileName].review) fileStats[fileName].review += 1;
      return;
    }
    var duplicate = findPurchaseImportDuplicate(values, item);
    var duplicateAction = String(item.duplicate_action || payload.duplicate_action || 'skip').toLowerCase();
    if (duplicate && duplicateAction !== 'replace') {
      skipped += 1;
      fileStats[fileName].skipped += 1;
      return;
    }
    if (duplicate && duplicateAction === 'replace') {
      item.request_id = values[duplicate.rowIndex][1];
      item.part_id = values[duplicate.rowIndex][6] || item.part_id;
    }
    var priceText = String(item.unit_price === undefined || item.unit_price === null ? '' : item.unit_price).trim();
    var result = upsertPurchaseHistoryRecord({
      request_id: item.request_id || buildPurchaseImportRequestId(item),
      history_id: duplicate ? duplicate.historyId : undefined,
      source: 'PR Report', date: item.requested_date || new Date(), line: item.line || '', part_id: item.part_id || '',
      part_name: item.part_name || '', brand: item.brand || '', model: item.model || '', qty_ordered: Number(item.qty_ordered || 0), unit: item.unit || '',
      unit_price: priceText, currency: priceText ? (item.currency || 'THB') : '', status: item.status === 'Requested' ? 'Requested' : 'PR Created',
      requested_by: item.requested_by || '', updated_by: user.username, remark: item.remark || '', import_batch_id: batchId,
      source_file_name: fileName, source_file_hash: item.source_file_hash || '', price_status: priceText ? 'Confirmed' : 'TBC',
      created_by: user.username, request_period: item.request_period || '', force_status: duplicateAction === 'replace'
    });
    if (!result.skipped) {
      imported += 1;
      fileStats[fileName].imported += 1;
      // append new row to local copy so duplicate detection in subsequent iterations stays accurate
      // without making an extra Sheets API call per item
      if (result.row) values.push(result.row);
    }
  });

  var importedAt = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var logSheet = getPurchaseHistoryImportLogSheet();
  Object.keys(fileStats).forEach(function(fileName) {
    var stat = fileStats[fileName];
    logSheet.appendRow([batchId, fileName, user.username, importedAt, stat.total, stat.imported, stat.skipped, stat.review]);
  });
  reviewRequired = Object.keys(fileStats).reduce(function(total, fileName) { return total + Number(fileStats[fileName].review || 0); }, 0);
  return { status: 'success', import_batch_id: batchId, imported_rows: imported, skipped_duplicate_rows: skipped, review_required_rows: reviewRequired };
}


function createPurchaseHistoryBatch(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  requireWarehouseWriter({ authToken: payload.authToken }, 'view_logs');
  var items = Array.isArray(payload.items) ? payload.items : [];
  if (!items.length) throw new Error('ไม่พบรายการสำหรับบันทึก Purchase History');
  var month = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM');
  var results = [];
  items.forEach(function(item, index) {
    var qty = Number(item.qty_ordered || item.qtyOrdered || 0);
    if (!isFinite(qty) || qty <= 0) return;
    var partKey = String(item.part_id || item.partId || item.model || index + 1).replace(/[^a-zA-Z0-9_-]/g, '_');
    var requestId = item.request_id || item.requestId || ('AUTOPR-' + month + '-' + partKey);
    var result = upsertPurchaseHistoryRecord({
      request_id: requestId, history_id: 'PH-' + requestId, match_open_item: true, source: item.request_id ? 'PR Report' : 'Auto PR',
      date: payload.date || new Date(), line: item.line || '', part_id: item.part_id || item.partId || '', part_name: item.part_name || item.partName || '',
      brand: item.brand || '', model: item.model || '', qty_ordered: qty, unit: item.unit || '', unit_price: item.unit_price,
      currency: item.currency || '', status: 'PR Created', requested_by: item.requested_by || session.user.username,
      updated_by: session.user.username, remark: item.remark || ''
    });
    if (!result.skipped) results.push(result);
  });
  return { status: 'success', count: results.length, history_ids: results.map(function(result) { return result.history_id; }) };
}

function addManualPurchaseHistory(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  requireWarehouseWriter({ authToken: payload.authToken }, 'view_logs');
  var qty = Number(payload.qty_ordered || 0);
  if (!isFinite(qty) || qty <= 0) throw new Error('Qty Ordered ต้องมากกว่า 0');
  if (!String(payload.part_name || '').trim()) throw new Error('กรุณาระบุ Part Name');
  var status = String(payload.status || 'Requested').trim();
  if (PURCHASE_HISTORY_STATUSES.indexOf(status) === -1) throw new Error('Status ไม่ถูกต้อง');
  var result = upsertPurchaseHistoryRecord({
    source: 'Manual',
    date: payload.date || new Date(),
    line: payload.line || '',
    part_name: String(payload.part_name || '').trim(),
    brand: payload.brand || '',
    model: payload.model || '',
    qty_ordered: qty,
    unit: payload.unit || '',
    unit_price: payload.unit_price !== undefined && payload.unit_price !== '' ? Number(payload.unit_price) : undefined,
    currency: payload.currency || (payload.unit_price ? 'THB' : ''),
    status: status,
    requested_by: String(payload.requested_by || session.user.username || '').trim(),
    updated_by: session.user.username,
    remark: payload.remark || '',
    attachment_url: String(payload.attachment_url || payload.attachmentUrl || '').trim(),
    attachment_name: String(payload.attachment_name || payload.attachmentName || '').trim(),
    force_status: true
  });
  return { status: 'success', history: result };
}

// บิลใบเดียวมักมีหลายรายการ — บันทึกรอบเดียวจบแทนที่จะยิงทีละแถว
// หัวใบ (ไลน์/สถานะ/วันที่/ผู้ขอ/สกุลเงิน/หมายเหตุ/ไฟล์แนบ) ใช้ร่วมกันทุกแถว
// แถวไหนพัง เก็บข้อความไว้รายงานกลับไป แต่แถวที่ผ่านแล้วยังบันทึกให้ครบ
function addManualPurchaseHistoryBatch(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  requireWarehouseWriter({ authToken: payload.authToken }, 'view_logs');
  var items = payload.items;
  if (typeof items === 'string') {
    try { items = JSON.parse(items); } catch (parseErr) { items = []; }
  }
  if (!Array.isArray(items) || !items.length) throw new Error('ไม่พบรายการสำหรับบันทึก');
  if (items.length > 50) throw new Error('บันทึกได้สูงสุด 50 รายการต่อครั้ง');
  var status = String(payload.status || 'Requested').trim();
  if (PURCHASE_HISTORY_STATUSES.indexOf(status) === -1) throw new Error('Status ไม่ถูกต้อง');
  var attachmentUrl = String(payload.attachment_url || payload.attachmentUrl || '').trim();
  var attachmentName = String(payload.attachment_name || payload.attachmentName || '').trim();
  var requestedBy = String(payload.requested_by || session.user.username || '').trim();
  var saved = [];
  var errors = [];
  items.forEach(function(item, index) {
    try {
      var qty = Number(item.qty_ordered || item.qtyOrdered || 0);
      if (!isFinite(qty) || qty <= 0) throw new Error('Qty Ordered ต้องมากกว่า 0');
      var partName = String(item.part_name || item.partName || '').trim();
      if (!partName) throw new Error('กรุณาระบุ Part Name');
      var unitPrice = item.unit_price !== undefined && item.unit_price !== '' ? Number(item.unit_price) : undefined;
      var result = upsertPurchaseHistoryRecord({
        source: 'Manual',
        date: payload.date || new Date(),
        line: payload.line || '',
        part_id: String(item.part_id || item.partId || '').trim(),
        part_name: partName,
        brand: item.brand || '',
        model: item.model || '',
        qty_ordered: qty,
        unit: item.unit || '',
        unit_price: unitPrice,
        currency: payload.currency || (unitPrice ? 'THB' : ''),
        status: status,
        requested_by: requestedBy,
        updated_by: session.user.username,
        remark: payload.remark || '',
        attachment_url: attachmentUrl,
        attachment_name: attachmentName,
        force_status: true
      });
      saved.push(result.history_id || '');
    } catch (rowErr) {
      errors.push('แถวที่ ' + (index + 1) + ': ' + (rowErr && rowErr.message ? rowErr.message : rowErr));
    }
  });
  if (!saved.length) throw new Error(errors.join(' · ') || 'บันทึกไม่สำเร็จ');
  return { status: 'success', count: saved.length, history_ids: saved, errors: errors };
}

// =============================
// MISC EXPENSES — ค่าใช้จ่ายสิ้นเปลือง (ของซื้อนอกระบบอะไหล่)
// =============================

function getMiscExpenseSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.miscExpenseSheetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(MISC_EXPENSE_HEADERS);
    return sheet;
  }
  // คอลัมน์ใหม่ถูกเพิ่มต่อท้ายเสมอ ตำแหน่งคอลัมน์เดิมจึงไม่ขยับ — เติมเฉพาะหัวที่ยังขาด
  if (sheet.getLastColumn() < MISC_EXPENSE_HEADERS.length) {
    sheet.getRange(1, 1, 1, MISC_EXPENSE_HEADERS.length).setValues([MISC_EXPENSE_HEADERS]);
  }
  return sheet;
}

function getMiscExpenseAuditSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.miscExpenseAuditSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(MISC_EXPENSE_AUDIT_HEADERS);
  return sheet;
}

function appendMiscExpenseAudit(user, expenseId, actionType, oldValue, newValue, reason) {
  getMiscExpenseAuditSheet().appendRow([
    Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'), user || '', expenseId || '', actionType || '',
    JSON.stringify(oldValue || {}), JSON.stringify(newValue || {}), reason || ''
  ]);
}

function miscExpenseRowToObject(row) {
  return {
    expense_id: String(row[0] || ''), date: formatPurchaseHistoryDate(row[1], false), month: formatPurchaseHistoryMonth(row[2]),
    line: String(row[3] || ''), category: String(row[4] || ''), item_name: String(row[5] || ''),
    qty: Number(row[6] || 0), unit: String(row[7] || ''), unit_price: Number(row[8] || 0), total_amount: Number(row[9] || 0),
    vendor: String(row[10] || ''), receipt_no: String(row[11] || ''), receipt_url: String(row[12] || ''),
    paid_by: String(row[13] || ''), remark: String(row[14] || ''), deleted: toBoolean(row[15], false),
    created_by: String(row[16] || ''), created_at: formatPurchaseHistoryDate(row[17], true),
    updated_by: String(row[18] || ''), updated_at: formatPurchaseHistoryDate(row[19], true), bill_id: String(row[20] || '')
  };
}

// Leader กรอกได้ (คนซื้อของจริงคือหน้างาน ถ้าล็อกเป็น Admin อย่างเดียวจะไม่มีใครกรอก
// แล้วตัวเลขค่าใช้จ่ายจะว่างเปล่าไปเลย) — แต่แก้/ลบต้อง Admin ดู requireMiscExpenseAdmin
function requireMiscExpenseEditor(payload) {
  var session = getSessionUser(payload);
  var user = findUserByUsername(session.user.username);
  var role = normalizeRole(user && user.role);
  if (role !== 'admin' && role !== 'leader') throw new Error('เฉพาะ Admin / Leader เท่านั้นที่บันทึกค่าใช้จ่ายสิ้นเปลืองได้');
  return user;
}

function requireMiscExpenseAdmin(payload) {
  var session = getSessionUser(payload);
  var user = findUserByUsername(session.user.username);
  if (normalizeRole(user && user.role) !== 'admin') throw new Error('เฉพาะ Admin เท่านั้นที่แก้ไข/ลบค่าใช้จ่ายสิ้นเปลืองได้');
  return user;
}

function normalizeMiscExpenseLine(value) {
  var raw = String(value || '').trim();
  for (var i = 0; i < MISC_EXPENSE_LINES.length; i += 1) {
    if (MISC_EXPENSE_LINES[i].toLowerCase() === raw.toLowerCase()) return MISC_EXPENSE_LINES[i];
  }
  return '';
}

function normalizeMiscExpenseCategory(value) {
  var raw = String(value || '').trim();
  for (var i = 0; i < MISC_EXPENSE_CATEGORIES.length; i += 1) {
    if (MISC_EXPENSE_CATEGORIES[i] === raw) return MISC_EXPENSE_CATEGORIES[i];
  }
  return '';
}

// รับได้ทั้ง 'yyyy-MM-dd' (จาก input[type=date]) และ Date — คืน 'yyyy-MM-dd' เสมอ
// ห้ามรับวันที่อนาคต (พิมพ์ปีผิดแล้วยอดไปโผล่เดือนที่ยังมาไม่ถึง หาไม่เจอ)
function normalizeMiscExpenseDate(value) {
  var raw = String(value || '').trim();
  var date = raw ? new Date(/^\d{4}-\d{2}-\d{2}$/.test(raw) ? raw + 'T00:00:00+07:00' : raw) : new Date();
  if (isNaN(date.getTime())) throw new Error('วันที่ไม่ถูกต้อง');
  if (date.getTime() > Date.now() + 24 * 60 * 60 * 1000) throw new Error('บันทึกวันที่ล่วงหน้าไม่ได้');
  return Utilities.formatDate(date, 'Asia/Bangkok', 'yyyy-MM-dd');
}

function buildMiscExpenseFields(payload) {
  var line = normalizeMiscExpenseLine(payload.line);
  if (!line) throw new Error('กรุณาเลือก Line (หรือ ' + MISC_EXPENSE_SHARED_LINE + ')');
  var category = normalizeMiscExpenseCategory(payload.category);
  if (!category) throw new Error('กรุณาเลือกหมวดค่าใช้จ่าย');
  var itemName = String(payload.item_name || payload.itemName || '').trim();
  if (!itemName) throw new Error('กรุณาระบุรายการที่ซื้อ');
  var qty = Number(payload.qty === undefined || payload.qty === '' ? 1 : payload.qty);
  if (!isFinite(qty) || qty <= 0) throw new Error('จำนวนต้องมากกว่า 0');
  var total = Number(payload.total_amount !== undefined ? payload.total_amount : payload.totalAmount);
  if (category === MISC_EXPENSE_DISCOUNT_CATEGORY) {
    // ส่วนลดรับได้ทั้ง 55 และ -55 แต่เก็บเป็นลบเสมอ
    if (!isFinite(total) || total === 0) throw new Error('กรุณาระบุจำนวนส่วนลด');
    total = -Math.abs(total);
  } else if (!isFinite(total) || total < 0) throw new Error('ยอดรวมต้องเป็นตัวเลขไม่ติดลบ');
  return {
    date: normalizeMiscExpenseDate(payload.date),
    line: line,
    category: category,
    itemName: itemName,
    qty: qty,
    unit: String(payload.unit || '').trim() || 'ชิ้น',
    unitPrice: Math.round((total / qty) * 100) / 100,
    total: Math.round(total * 100) / 100,
    vendor: String(payload.vendor || '').trim(),
    receiptNo: String(payload.receipt_no || payload.receiptNo || '').trim(),
    receiptUrl: String(payload.receipt_url || payload.receiptUrl || '').trim(),
    paidBy: String(payload.paid_by || payload.paidBy || '').trim(),
    remark: String(payload.remark || '').trim()
  };
}

function getMiscExpenses(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var values = getMiscExpenseSheet().getDataRange().getValues();
  if (values.length <= 1) return [];
  return values.slice(1).map(miscExpenseRowToObject)
    .filter(function(item) { return item.expense_id && !item.deleted; })
    .sort(function(a, b) { return String(b.date).localeCompare(String(a.date)) || String(b.created_at).localeCompare(String(a.created_at)); });
}

function addMiscExpense(payload) {
  var user = requireMiscExpenseEditor({ authToken: payload.authToken });
  var f = buildMiscExpenseFields(payload);
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var expenseId = 'ME-' + Utilities.getUuid();
  var row = [
    expenseId, f.date, f.date.slice(0, 7), f.line, f.category, f.itemName, f.qty, f.unit, f.unitPrice, f.total,
    f.vendor, f.receiptNo, f.receiptUrl, f.paidBy || user.username || '', f.remark, false,
    user.username || '', timestamp, user.username || '', timestamp, 'MEB-' + Utilities.getUuid()
  ];
  getMiscExpenseSheet().appendRow(row);
  appendMiscExpenseAudit(user.username, expenseId, 'CREATE', {}, miscExpenseRowToObject(row), '');
  return { status: 'success', expense: miscExpenseRowToObject(row) };
}

function findMiscExpenseRowIndex(values, expenseId) {
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][0] || '') === expenseId && !toBoolean(values[i][15], false)) return i;
  }
  return -1;
}

function updateMiscExpense(payload) {
  var user = requireMiscExpenseAdmin({ authToken: payload.authToken });
  var expenseId = String(payload.expense_id || payload.expenseId || '').trim();
  if (!expenseId) throw new Error('ไม่พบ Expense ID');
  var reason = String(payload.reason || '').trim();
  if (!reason) throw new Error('กรุณาระบุเหตุผลการแก้ไข');
  var sheet = getMiscExpenseSheet();
  var values = sheet.getDataRange().getValues();
  var rowIndex = findMiscExpenseRowIndex(values, expenseId);
  if (rowIndex === -1) throw new Error('ไม่พบรายการค่าใช้จ่ายนี้');
  var existing = values[rowIndex];
  var oldObject = miscExpenseRowToObject(existing);
  var pick = function(key, fallback) { return payload[key] !== undefined && payload[key] !== null ? payload[key] : fallback; };
  var merged = buildMiscExpenseFields({
    date: pick('date', oldObject.date), line: pick('line', oldObject.line), category: pick('category', oldObject.category),
    item_name: pick('item_name', oldObject.item_name), qty: pick('qty', oldObject.qty), unit: pick('unit', oldObject.unit),
    total_amount: pick('total_amount', oldObject.total_amount), vendor: pick('vendor', oldObject.vendor),
    receipt_no: pick('receipt_no', oldObject.receipt_no), receipt_url: pick('receipt_url', oldObject.receipt_url),
    paid_by: pick('paid_by', oldObject.paid_by), remark: pick('remark', oldObject.remark)
  });
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var row = [
    expenseId, merged.date, merged.date.slice(0, 7), merged.line, merged.category, merged.itemName, merged.qty, merged.unit,
    merged.unitPrice, merged.total, merged.vendor, merged.receiptNo, merged.receiptUrl, merged.paidBy, merged.remark, false,
    existing[16] || '', existing[17] || timestamp, user.username || '', timestamp, existing[20] || ''
  ];
  sheet.getRange(rowIndex + 1, 1, 1, MISC_EXPENSE_HEADERS.length).setValues([row]);
  appendMiscExpenseAudit(user.username, expenseId, 'UPDATE', oldObject, miscExpenseRowToObject(row), reason);
  return { status: 'success', expense: miscExpenseRowToObject(row) };
}

// 1 บิลจากร้านค้ามีหลายรายการหลายหมวด — บันทึกรวดเดียวเป็นชุด แล้วแตกเป็น 1 แถวต่อ 1 รายการ
// (เก็บรายแถวเพื่อให้แยกหมวดและรวมยอดต่อหมวดได้ ส่วน Bill ID ผูกให้รู้ว่ามาจากบิลใบเดียวกัน)
function addMiscExpenseBatch(payload) {
  var user = requireMiscExpenseEditor({ authToken: payload.authToken });
  var rawItems = payload.items;
  if (typeof rawItems === 'string') {
    try { rawItems = JSON.parse(rawItems); } catch (err) { throw new Error('รูปแบบรายการไม่ถูกต้อง'); }
  }
  if (!rawItems || !rawItems.length) throw new Error('ต้องมีอย่างน้อย 1 รายการ');
  if (rawItems.length > 50) throw new Error('บันทึกได้สูงสุด 50 รายการต่อ 1 บิล');
  var shared = {
    date: payload.date, line: payload.line, vendor: payload.vendor,
    receipt_no: payload.receipt_no || payload.receiptNo, receipt_url: payload.receipt_url || payload.receiptUrl,
    paid_by: payload.paid_by || payload.paidBy, remark: payload.remark
  };
  // ตรวจทุกแถวให้ผ่านก่อน แล้วค่อยเขียนทีเดียว — กันเคสเขียนไปครึ่งบิลแล้วเจอแถวเสียตรงกลาง
  var fields = rawItems.map(function(item, index) {
    try {
      return buildMiscExpenseFields({
        date: shared.date, line: shared.line, vendor: shared.vendor,
        receipt_no: shared.receipt_no, receipt_url: shared.receipt_url,
        paid_by: shared.paid_by, remark: item.remark !== undefined ? item.remark : shared.remark,
        category: item.category, item_name: item.item_name || item.itemName,
        qty: item.qty, unit: item.unit,
        total_amount: item.total_amount !== undefined ? item.total_amount : item.totalAmount
      });
    } catch (err) {
      throw new Error('รายการที่ ' + (index + 1) + ': ' + (err && err.message ? err.message : err));
    }
  });
  var billTotal = fields.reduce(function(sum, f) { return sum + f.total; }, 0);
  if (billTotal < 0) throw new Error('ส่วนลดมากกว่ายอดรวมของบิลไม่ได้');
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var billId = 'MEB-' + Utilities.getUuid();
  var rows = fields.map(function(f) {
    return [
      'ME-' + Utilities.getUuid(), f.date, f.date.slice(0, 7), f.line, f.category, f.itemName, f.qty, f.unit, f.unitPrice, f.total,
      f.vendor, f.receiptNo, f.receiptUrl, f.paidBy || user.username || '', f.remark, false,
      user.username || '', timestamp, user.username || '', timestamp, billId
    ];
  });
  var sheet = getMiscExpenseSheet();
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, MISC_EXPENSE_HEADERS.length).setValues(rows);
  var grandTotal = rows.reduce(function(sum, row) { return sum + Number(row[9] || 0); }, 0);
  appendMiscExpenseAudit(user.username, billId, 'CREATE_BILL', {}, { items: rows.length, total_amount: grandTotal, vendor: rows[0][10], receipt_no: rows[0][11] }, '');
  return { status: 'success', bill_id: billId, count: rows.length, total_amount: grandTotal, expenses: rows.map(miscExpenseRowToObject) };
}

// ลบแบบ soft delete — เก็บแถวไว้ในชีตเสมอ (เงินที่จ่ายไปแล้วต้องตามรอยย้อนหลังได้)
function deleteMiscExpense(payload) {
  var user = requireMiscExpenseAdmin({ authToken: payload.authToken });
  var expenseId = String(payload.expense_id || payload.expenseId || '').trim();
  if (!expenseId) throw new Error('ไม่พบ Expense ID');
  var reason = String(payload.reason || '').trim();
  if (!reason) throw new Error('กรุณาระบุเหตุผลการลบ');
  var sheet = getMiscExpenseSheet();
  var values = sheet.getDataRange().getValues();
  var rowIndex = findMiscExpenseRowIndex(values, expenseId);
  if (rowIndex === -1) throw new Error('ไม่พบรายการค่าใช้จ่ายนี้');
  var oldObject = miscExpenseRowToObject(values[rowIndex]);
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  sheet.getRange(rowIndex + 1, 16).setValue(true);
  sheet.getRange(rowIndex + 1, 19, 1, 2).setValues([[user.username || '', timestamp]]);
  appendMiscExpenseAudit(user.username, expenseId, 'DELETE', oldObject, {}, reason);
  return { status: 'success', expense_id: expenseId };
}

// รูปบิล — เก็บใน Drive โฟลเดอร์เดียวกับไฟล์แนบอื่น แยกโฟลเดอร์ย่อยตามเดือนไว้หาย้อนหลังตอนปิดบัญชี
function uploadMiscExpenseReceipt(payload) {
  var user = requireMiscExpenseEditor({ authToken: payload.authToken });
  var dataUrl = String(payload.dataUrl || payload.fileBase64 || '');
  if (!dataUrl) throw new Error('ไม่พบข้อมูลรูปภาพ');
  var mimeType = getDataUrlMimeType(dataUrl);
  var allowed = { 'image/jpeg': true, 'image/png': true, 'image/webp': true };
  if (!mimeType || !allowed[mimeType]) throw new Error('รูปบิลรองรับเฉพาะ jpg, png, webp');
  var month = String(payload.month || '').trim() || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM');
  var root = DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID);
  var monthFolder = getOrCreateChildFolder(getOrCreateChildFolder(root, 'misc-expenses'), month);
  var ext = mimeType === 'image/png' ? 'png' : (mimeType === 'image/webp' ? 'webp' : 'jpg');
  var fileName = 'RECEIPT-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + (user.username || 'user') + '.' + ext;
  var blob = Utilities.newBlob(Utilities.base64Decode(dataUrl.split(',')[1] || ''), mimeType, fileName);
  var file = monthFolder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    Logger.log('uploadMiscExpenseReceipt setSharing warning: ' + (err && err.message ? err.message : err));
  }
  return { status: 'success', receipt_url: 'https://drive.google.com/uc?export=view&id=' + file.getId(), file_id: file.getId() };
}

// =============================
// CONSUMABLES — คลังของสิ้นเปลือง (ฟิตติ้ง/น็อต/สตัด/เทป/ถุงมือ ฯลฯ) แบบเบิก-จ่ายจริง
// ต่างจาก MiscExpenses (ตัดเป็นค่าใช้จ่ายตอนซื้อ ไม่มีสต็อก) — ตรงนี้มียอดคงเหลือ เบิกแล้วตัดทันที
// Consumables = 1 แถวต่อ 1 รายการ (ยอดคงเหลือล่าสุด) / ConsumableLog = ทุกความเคลื่อนไหว
// (ISSUE เบิก / RESTOCK เติม / ADJUST นับปรับยอด) ใช้ทำประวัติ ใบเบิก และกราฟ Insight
// =============================

function getConsumableSheet() {
  var sheet = getOrCreateSheet(SpreadsheetApp.getActiveSpreadsheet(), SPARE_APP_CONFIG.consumableSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(CONSUMABLE_HEADERS);
  else if (sheet.getLastColumn() < CONSUMABLE_HEADERS.length) sheet.getRange(1, 1, 1, CONSUMABLE_HEADERS.length).setValues([CONSUMABLE_HEADERS]);
  return sheet;
}

function getConsumableLogSheet() {
  var sheet = getOrCreateSheet(SpreadsheetApp.getActiveSpreadsheet(), SPARE_APP_CONFIG.consumableLogSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(CONSUMABLE_LOG_HEADERS);
  else if (sheet.getLastColumn() < CONSUMABLE_LOG_HEADERS.length) sheet.getRange(1, 1, 1, CONSUMABLE_LOG_HEADERS.length).setValues([CONSUMABLE_LOG_HEADERS]);
  return sheet;
}

function consumableRowToObject(row) {
  return {
    item_id: String(row[0] || ''), name: String(row[1] || ''), category: String(row[2] || ''), spec: String(row[3] || ''),
    unit: String(row[4] || ''), icon: String(row[5] || ''), qty: Number(row[6] || 0), min: Number(row[7] || 0), max: Number(row[8] || 0),
    location: String(row[9] || ''), unit_price: Number(row[10] || 0), active: toBoolean(row[11], true),
    updated_by: String(row[12] || ''), updated_at: formatPurchaseHistoryDate(row[13], true),
    created_by: String(row[14] || ''), created_at: formatPurchaseHistoryDate(row[15], true),
    image_url: String(row[16] || '')
  };
}

function consumableLogRowToObject(row) {
  return {
    txn_id: String(row[0] || ''), ticket_no: String(row[1] || ''), date_time: formatPurchaseHistoryDate(row[2], true),
    type: String(row[3] || ''), item_id: String(row[4] || ''), item_name: String(row[5] || ''), category: String(row[6] || ''),
    qty: Number(row[7] || 0), unit: String(row[8] || ''), unit_price: Number(row[9] || 0), amount: Number(row[10] || 0),
    line: String(row[11] || ''), machine: String(row[12] || ''), purpose: String(row[13] || ''),
    requester: String(row[14] || ''), recorded_by: String(row[15] || ''), balance_after: Number(row[16] || 0), remark: String(row[17] || '')
  };
}

// เติม/แก้แคตตาล็อก/นับปรับยอด = Admin หรือ Leader (คนดูแลคลังหน้างาน) — ส่วนเบิกให้ทุกคนที่ทำงานคลังได้
function requireConsumableKeeper(payload) {
  var session = getSessionUser(payload);
  var user = findUserByUsername(session.user.username);
  var role = normalizeRole(user && user.role);
  if (role !== 'admin' && role !== 'leader') throw new Error('เฉพาะ Admin / Leader เท่านั้นที่จัดการคลังของสิ้นเปลืองได้');
  return user;
}

function parseConsumableItemsPayload(raw) {
  var items = raw;
  if (typeof items === 'string') {
    try { items = JSON.parse(items); } catch (err) { throw new Error('รูปแบบรายการไม่ถูกต้อง'); }
  }
  if (!items || !items.length) throw new Error('ต้องมีอย่างน้อย 1 รายการ');
  if (items.length > 60) throw new Error('ทำได้สูงสุด 60 รายการต่อครั้ง');
  return items;
}

// รวมรายการซ้ำ (กดใส่ตะกร้า 2 รอบ) แล้วเช็คยอดทั้งชุดก่อนเขียน — ของไม่พอแม้ตัวเดียวก็ไม่ตัดอะไรเลย
// คืน { lines: [{ item, qty, balance }] } หรือ throw พร้อมรายชื่อที่ไม่พอ
function planConsumableWithdraw(itemsById, requested) {
  var merged = {};
  var order = [];
  requested.forEach(function(req, index) {
    var id = String(req && (req.item_id || req.itemId) || '').trim();
    var qty = Number(req && req.qty);
    if (!id) throw new Error('รายการที่ ' + (index + 1) + ': ไม่พบรหัสของ');
    if (!isFinite(qty) || qty <= 0) throw new Error('รายการที่ ' + (index + 1) + ': จำนวนต้องมากกว่า 0');
    if (!merged[id]) { merged[id] = 0; order.push(id); }
    merged[id] += qty;
  });
  var shortages = [];
  var lines = order.map(function(id) {
    var item = itemsById[id];
    if (!item || !item.active) throw new Error('ไม่พบรายการ ' + id + ' ในคลัง (อาจถูกปิดใช้งาน)');
    var qty = Math.round(merged[id] * 1000) / 1000;
    if (qty > item.qty) shortages.push(item.name + ' (เหลือ ' + item.qty + ' ' + (item.unit || '') + ' / ขอ ' + qty + ')');
    return { item: item, qty: qty, balance: Math.round((item.qty - qty) * 1000) / 1000 };
  });
  if (shortages.length) throw new Error('ของไม่พอเบิก: ' + shortages.join(' · '));
  return { lines: lines };
}

// เลขใบเบิกอ่านง่าย พูดต่อกันทางวิทยุได้: CS-yyMMdd-001 วิ่งใหม่ทุกวัน
function nextConsumableTicketNo(prefix, existingTickets) {
  var maxSeq = 0;
  (existingTickets || []).forEach(function(t) {
    var s = String(t || '');
    if (s.indexOf(prefix + '-') !== 0) return;
    var n = parseInt(s.slice(prefix.length + 1), 10);
    if (isFinite(n) && n > maxSeq) maxSeq = n;
  });
  return prefix + '-' + ('00' + (maxSeq + 1)).slice(-3);
}

function readConsumableItems(sheet) {
  var values = sheet.getDataRange().getValues();
  var byId = {};
  var rowIndexById = {};
  for (var i = 1; i < values.length; i += 1) {
    var obj = consumableRowToObject(values[i]);
    if (!obj.item_id) continue;
    byId[obj.item_id] = obj;
    rowIndexById[obj.item_id] = i + 1;
  }
  return { values: values, byId: byId, rowIndexById: rowIndexById };
}

function consumableLogRow(o) {
  return [
    'CL-' + Utilities.getUuid(), o.ticketNo || '', o.timestamp, o.type, o.item.item_id, o.item.name, o.item.category,
    o.qty, o.item.unit, o.item.unit_price, Math.round(o.qty * (o.item.unit_price || 0) * 100) / 100,
    o.line || '', o.machine || '', o.purpose || '', o.requester || '', o.recordedBy || '', o.balance, o.remark || ''
  ];
}

// ประวัติย้อนหลังส่งไปแค่ช่วงที่หน้าเว็บใช้จริง (ประวัติ/Insight/พยากรณ์วันหมด) — กันชีตโตแล้วโหลดช้า
function getConsumables(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var items = readConsumableItems(getConsumableSheet());
  var list = Object.keys(items.byId).map(function(id) { return items.byId[id]; });
  var days = Math.min(Math.max(Number(payload.days || 120), 7), 400);
  var cutoff = Utilities.formatDate(new Date(Date.now() - days * 24 * 60 * 60 * 1000), 'Asia/Bangkok', 'yyyy-MM-dd');
  var logValues = getConsumableLogSheet().getDataRange().getValues();
  var logs = [];
  for (var i = logValues.length - 1; i >= 1 && logs.length < 5000; i -= 1) {
    var log = consumableLogRowToObject(logValues[i]);
    if (!log.txn_id) continue;
    if (String(log.date_time).slice(0, 10) < cutoff) continue;
    logs.push(log);
  }
  return { status: 'success', items: list, logs: logs, days: days };
}

function withdrawConsumables(payload) {
  var user = requireWarehouseWriter({ authToken: payload.authToken }, 'view');
  var requested = parseConsumableItemsPayload(payload.items);
  var line = normalizeMiscExpenseLine(payload.line);
  if (!line) throw new Error('กรุณาเลือก Line ที่นำของไปใช้ (หรือ ' + MISC_EXPENSE_SHARED_LINE + ')');
  var purpose = String(payload.purpose || '').trim();
  if (!purpose) throw new Error('กรุณาเลือกงานที่นำไปใช้');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getConsumableSheet();
    var items = readConsumableItems(sheet);
    var plan = planConsumableWithdraw(items.byId, requested);
    var now = new Date();
    var timestamp = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    var logSheet = getConsumableLogSheet();
    var prefix = 'CS-' + Utilities.formatDate(now, 'Asia/Bangkok', 'yyMMdd');
    var lastRow = logSheet.getLastRow();
    // เลขใบเบิกของวันนี้อยู่ท้ายชีตเสมอ (เขียนต่อท้ายตามเวลา) — อ่านแค่ 400 แถวท้ายพอ ไม่ต้องอ่านทั้งชีต
    var tail = lastRow > 1 ? logSheet.getRange(Math.max(2, lastRow - 399), 2, Math.min(400, lastRow - 1), 1).getValues() : [];
    var ticketNo = nextConsumableTicketNo(prefix, tail.map(function(r) { return r[0]; }));
    var requester = String(payload.requester || '').trim() || user.username || '';
    var logRows = plan.lines.map(function(l) {
      sheet.getRange(items.rowIndexById[l.item.item_id], 7).setValue(l.balance);
      sheet.getRange(items.rowIndexById[l.item.item_id], 13, 1, 2).setValues([[user.username || '', timestamp]]);
      return consumableLogRow({
        ticketNo: ticketNo, timestamp: timestamp, type: 'ISSUE', item: l.item, qty: l.qty, balance: l.balance,
        line: line, machine: String(payload.machine || '').trim(), purpose: purpose,
        requester: requester, recordedBy: user.username || '', remark: String(payload.remark || '').trim()
      });
    });
    logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, CONSUMABLE_LOG_HEADERS.length).setValues(logRows);
    var lowStock = plan.lines.filter(function(l) { return l.item.min > 0 && l.balance <= l.item.min; })
      .map(function(l) { return { item_id: l.item.item_id, name: l.item.name, qty: l.balance, min: l.item.min, unit: l.item.unit }; });
    return { status: 'success', ticket_no: ticketNo, date_time: timestamp, logs: logRows.map(consumableLogRowToObject), low_stock: lowStock };
  } finally {
    lock.releaseLock();
  }
}

function restockConsumables(payload) {
  var user = requireConsumableKeeper({ authToken: payload.authToken });
  var requested = parseConsumableItemsPayload(payload.items);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getConsumableSheet();
    var items = readConsumableItems(sheet);
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    var remark = String(payload.remark || '').trim();
    var logRows = requested.map(function(req, index) {
      var id = String(req.item_id || req.itemId || '').trim();
      var item = items.byId[id];
      var qty = Number(req.qty);
      if (!item) throw new Error('รายการที่ ' + (index + 1) + ': ไม่พบของในคลัง');
      if (!isFinite(qty) || qty <= 0) throw new Error('รายการที่ ' + (index + 1) + ': จำนวนต้องมากกว่า 0');
      var price = req.unit_price === undefined || req.unit_price === '' ? item.unit_price : Number(req.unit_price);
      if (!isFinite(price) || price < 0) throw new Error('รายการที่ ' + (index + 1) + ': ราคาต่อหน่วยไม่ถูกต้อง');
      item.unit_price = price;
      item.qty = Math.round((item.qty + qty) * 1000) / 1000;
      var rowIndex = items.rowIndexById[id];
      sheet.getRange(rowIndex, 7).setValue(item.qty);
      sheet.getRange(rowIndex, 11).setValue(price);
      sheet.getRange(rowIndex, 13, 1, 2).setValues([[user.username || '', timestamp]]);
      return consumableLogRow({ timestamp: timestamp, type: 'RESTOCK', item: item, qty: qty, balance: item.qty, recordedBy: user.username || '', requester: user.username || '', remark: remark });
    });
    var logSheet = getConsumableLogSheet();
    logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, CONSUMABLE_LOG_HEADERS.length).setValues(logRows);
    return { status: 'success', count: logRows.length, logs: logRows.map(consumableLogRowToObject) };
  } finally {
    lock.releaseLock();
  }
}

// นับของจริงแล้วยอดไม่ตรง → ตั้งยอดใหม่ + เก็บส่วนต่างไว้ใน Log (ต้องมีเหตุผลเสมอ)
function adjustConsumableStock(payload) {
  var user = requireConsumableKeeper({ authToken: payload.authToken });
  var id = String(payload.item_id || payload.itemId || '').trim();
  var newQty = Number(payload.qty);
  if (!isFinite(newQty) || newQty < 0) throw new Error('ยอดที่นับได้ต้องเป็นตัวเลขไม่ติดลบ');
  var reason = String(payload.reason || '').trim();
  if (!reason) throw new Error('กรุณาระบุเหตุผลการปรับยอด');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getConsumableSheet();
    var items = readConsumableItems(sheet);
    var item = items.byId[id];
    if (!item) throw new Error('ไม่พบของในคลัง');
    var delta = Math.round((newQty - item.qty) * 1000) / 1000;
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    sheet.getRange(items.rowIndexById[id], 7).setValue(newQty);
    sheet.getRange(items.rowIndexById[id], 13, 1, 2).setValues([[user.username || '', timestamp]]);
    var row = consumableLogRow({ timestamp: timestamp, type: 'ADJUST', item: item, qty: delta, balance: newQty, recordedBy: user.username || '', requester: user.username || '', remark: reason });
    getConsumableLogSheet().appendRow(row);
    return { status: 'success', item_id: id, qty: newQty, delta: delta, log: consumableLogRowToObject(row) };
  } finally {
    lock.releaseLock();
  }
}

function buildConsumableFields(payload, existing) {
  var pick = function(key, fallback) { return payload[key] !== undefined && payload[key] !== null ? payload[key] : fallback; };
  var name = String(pick('name', existing ? existing.name : '') || '').trim();
  if (!name) throw new Error('กรุณาระบุชื่อของ');
  var category = String(pick('category', existing ? existing.category : '') || '').trim();
  if (CONSUMABLE_CATEGORIES.indexOf(category) === -1) category = 'อื่นๆ';
  var num = function(key, fallback, label) {
    var raw = pick(key, fallback);
    var n = raw === '' || raw === undefined || raw === null ? 0 : Number(raw);
    if (!isFinite(n) || n < 0) throw new Error(label + ' ต้องเป็นตัวเลขไม่ติดลบ');
    return n;
  };
  return {
    name: name, category: category,
    spec: String(pick('spec', existing ? existing.spec : '') || '').trim(),
    unit: String(pick('unit', existing ? existing.unit : '') || '').trim() || 'ชิ้น',
    icon: String(pick('icon', existing ? existing.icon : '') || '').trim().slice(0, 8),
    min: num('min', existing ? existing.min : 0, 'Min'),
    max: num('max', existing ? existing.max : 0, 'Max'),
    location: String(pick('location', existing ? existing.location : '') || '').trim(),
    unitPrice: num('unit_price', existing ? existing.unit_price : 0, 'ราคาต่อหน่วย'),
    active: toBoolean(pick('active', existing ? existing.active : true), true),
    imageUrl: String(pick('image_url', existing ? existing.image_url : '') || '').trim()
  };
}

// เพิ่ม/แก้ข้อมูลของ — ยอดคงเหลือแก้ตรงนี้ไม่ได้ (ต้องผ่านเติม/นับปรับยอด ที่มีร่องรอยใน Log)
// ยกเว้นตอนสร้างใหม่ ใส่ยอดตั้งต้นได้ และจะถูกบันทึกเป็น RESTOCK "ยอดตั้งต้น"
function upsertConsumable(payload) {
  var user = requireConsumableKeeper({ authToken: payload.authToken });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getConsumableSheet();
    var items = readConsumableItems(sheet);
    var id = String(payload.item_id || payload.itemId || '').trim();
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    if (id && items.byId[id]) {
      var existing = items.byId[id];
      var f = buildConsumableFields(payload, existing);
      var rowIndex = items.rowIndexById[id];
      sheet.getRange(rowIndex, 1, 1, CONSUMABLE_HEADERS.length).setValues([[
        id, f.name, f.category, f.spec, f.unit, f.icon, existing.qty, f.min, f.max, f.location, f.unitPrice, f.active,
        user.username || '', timestamp, existing.created_by, existing.created_at, f.imageUrl
      ]]);
      return { status: 'success', item: consumableRowToObject(sheet.getRange(rowIndex, 1, 1, CONSUMABLE_HEADERS.length).getValues()[0]) };
    }
    var fields = buildConsumableFields(payload, null);
    var initialQty = Number(payload.qty || 0);
    if (!isFinite(initialQty) || initialQty < 0) throw new Error('ยอดตั้งต้นต้องเป็นตัวเลขไม่ติดลบ');
    var newId = id || ('CS' + ('0000' + (Object.keys(items.byId).length + 1)).slice(-4));
    while (items.byId[newId]) newId = 'CS' + Utilities.getUuid().slice(0, 6).toUpperCase();
    var row = [
      newId, fields.name, fields.category, fields.spec, fields.unit, fields.icon, initialQty, fields.min, fields.max, fields.location, fields.unitPrice, fields.active,
      user.username || '', timestamp, user.username || '', timestamp, fields.imageUrl
    ];
    sheet.appendRow(row);
    var item = consumableRowToObject(row);
    if (initialQty > 0) {
      getConsumableLogSheet().appendRow(consumableLogRow({ timestamp: timestamp, type: 'RESTOCK', item: item, qty: initialQty, balance: initialQty, recordedBy: user.username || '', requester: user.username || '', remark: 'ยอดตั้งต้น' }));
    }
    return { status: 'success', item: item };
  } finally {
    lock.releaseLock();
  }
}

// นำเข้าหลายรายการทีเดียว (วาง CSV จากหน้าเว็บ) — ทยอยเพิ่มได้เรื่อยๆ: รายการที่ ชื่อ+สเปค ตรงกับของเดิม
// จะถูกข้าม ไม่สร้างซ้ำ จึงวางไฟล์เดิมที่มีแถวใหม่ต่อท้ายซ้ำได้ปลอดภัย
function consumableDedupKey(name, spec) {
  return String(name || '').replace(/\s+/g, ' ').trim().toLowerCase() + '|' + String(spec || '').replace(/\s+/g, ' ').trim().toLowerCase();
}

function importConsumables(payload) {
  var user = requireConsumableKeeper({ authToken: payload.authToken });
  var rawItems = payload.items;
  if (typeof rawItems === 'string') {
    try { rawItems = JSON.parse(rawItems); } catch (err) { throw new Error('รูปแบบรายการไม่ถูกต้อง'); }
  }
  if (!rawItems || !rawItems.length) throw new Error('ไม่มีรายการให้นำเข้า');
  if (rawItems.length > 300) throw new Error('นำเข้าได้สูงสุด 300 รายการต่อครั้ง');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getConsumableSheet();
    var items = readConsumableItems(sheet);
    var seen = {};
    Object.keys(items.byId).forEach(function(id) { seen[consumableDedupKey(items.byId[id].name, items.byId[id].spec)] = true; });
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    var seq = Object.keys(items.byId).length;
    var rows = [], logRows = [], skipped = [];
    // ตรวจทุกแถวก่อน แล้วค่อยเขียนทีเดียว — แถวเสียแถวเดียวไม่ทำให้ได้ข้อมูลครึ่งๆ กลางๆ
    rawItems.forEach(function(raw, index) {
      var f;
      try { f = buildConsumableFields(raw || {}, null); } catch (err) { throw new Error('แถวที่ ' + (index + 1) + ': ' + (err && err.message ? err.message : err)); }
      var key = consumableDedupKey(f.name, f.spec);
      if (seen[key]) { skipped.push(f.name + (f.spec ? ' ' + f.spec : '')); return; }
      seen[key] = true;
      var qty = Number(raw.qty || 0);
      if (!isFinite(qty) || qty < 0) throw new Error('แถวที่ ' + (index + 1) + ': ยอดตั้งต้นต้องเป็นตัวเลขไม่ติดลบ');
      var id;
      do { seq += 1; id = 'CS' + ('0000' + seq).slice(-4); } while (items.byId[id]);
      var row = [id, f.name, f.category, f.spec, f.unit, f.icon, qty, f.min, f.max, f.location, f.unitPrice, f.active,
        user.username || '', timestamp, user.username || '', timestamp, f.imageUrl];
      rows.push(row);
      if (qty > 0) logRows.push(consumableLogRow({ timestamp: timestamp, type: 'RESTOCK', item: consumableRowToObject(row), qty: qty, balance: qty, recordedBy: user.username || '', requester: user.username || '', remark: 'ยอดตั้งต้น (นำเข้า)' }));
    });
    if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, CONSUMABLE_HEADERS.length).setValues(rows);
    if (logRows.length) {
      var logSheet = getConsumableLogSheet();
      logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, CONSUMABLE_LOG_HEADERS.length).setValues(logRows);
    }
    return { status: 'success', added: rows.length, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

// รูปของสิ้นเปลือง — หน้างานจำของจากรูปได้เร็วกว่าชื่อ (ฟิตติ้งหน้าตาคล้ายกันหมด)
// เก็บใน Drive โฟลเดอร์ consumables/ แยกจากไฟล์แนบอื่น หน้าเว็บย่อรูปก่อนส่งแล้ว
function uploadConsumableImage(payload) {
  var user = requireConsumableKeeper({ authToken: payload.authToken });
  var dataUrl = String(payload.dataUrl || payload.fileBase64 || '');
  if (!dataUrl) throw new Error('ไม่พบข้อมูลรูปภาพ');
  var mimeType = getDataUrlMimeType(dataUrl);
  var allowed = { 'image/jpeg': true, 'image/png': true, 'image/webp': true };
  if (!mimeType || !allowed[mimeType]) throw new Error('รูปรองรับเฉพาะ jpg, png, webp');
  var folder = getOrCreateChildFolder(DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID), 'consumables');
  var ext = mimeType === 'image/png' ? 'png' : (mimeType === 'image/webp' ? 'webp' : 'jpg');
  var itemId = String(payload.item_id || payload.itemId || 'new').replace(/[^A-Za-z0-9_-]/g, '') || 'new';
  var fileName = itemId + '-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + (user.username || 'user') + '.' + ext;
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(dataUrl.split(',')[1] || ''), mimeType, fileName));
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    Logger.log('uploadConsumableImage setSharing warning: ' + (err && err.message ? err.message : err));
  }
  return { status: 'success', image_url: 'https://drive.google.com/uc?export=view&id=' + file.getId(), file_id: file.getId() };
}

// แคตตาล็อกเริ่มต้น 1 คลิก (เฉพาะตอนคลังยังว่าง) — ยอด 0 ทั้งหมด ให้ไปเติมยอดจริงเอง
function seedConsumables(payload) {
  var user = requireConsumableKeeper({ authToken: payload.authToken });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getConsumableSheet();
    if (sheet.getLastRow() > 1) throw new Error('คลังมีรายการอยู่แล้ว — สร้างชุดเริ่มต้นได้เฉพาะตอนคลังว่าง');
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    var rows = CONSUMABLE_STARTER_KIT.map(function(s, index) {
      return ['CS' + ('0000' + (index + 1)).slice(-4), s[0], s[1], s[2], s[3], s[4], 0, s[5], s[6], '', 0, true, user.username || '', timestamp, user.username || '', timestamp, ''];
    });
    sheet.getRange(2, 1, rows.length, CONSUMABLE_HEADERS.length).setValues(rows);
    return { status: 'success', count: rows.length };
  } finally {
    lock.releaseLock();
  }
}

// ไฟล์แนบของ Purchase History (รูปบิล/ใบเสนอราคา/ใบส่งของ) — เก็บใน Drive แยกโฟลเดอร์ของตัวเอง
// purchase-history/<yyyy-MM>/ เพื่อให้ไล่หาย้อนหลังตอนปิดบัญชีได้ ไม่ปนกับไฟล์แนบของงานอื่น
function uploadPurchaseHistoryAttachment(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  var user = requireWarehouseWriter({ authToken: payload.authToken }, 'view_logs');
  var dataUrl = String(payload.dataUrl || payload.fileBase64 || '');
  if (!dataUrl) throw new Error('ไม่พบข้อมูลไฟล์');
  var mimeType = getDataUrlMimeType(dataUrl);
  var allowed = {
    'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf'
  };
  if (!mimeType || !allowed[mimeType]) throw new Error('ไฟล์แนบรองรับเฉพาะ jpg, png, webp, pdf');
  var base64Content = dataUrl.split(',')[1] || '';
  if (!base64Content) throw new Error('ไฟล์แนบเสียหาย');
  var month = String(payload.month || '').trim();
  if (!/^\d{4}-\d{2}$/.test(month)) month = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM');
  var root = DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID);
  var monthFolder = getOrCreateChildFolder(getOrCreateChildFolder(root, 'purchase-history'), month);
  // ตั้งชื่อไฟล์ให้เดาได้ว่าเป็นของใคร รายการไหน วันไหน — เปิดใน Drive แล้วรู้เรื่องโดยไม่ต้องเปิดไฟล์
  var stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss');
  var label = String(payload.partName || payload.part_name || '').trim().replace(/[\/:*?"<>|]/g, ' ').slice(0, 40);
  var fileName = 'PH-' + stamp + (label ? '-' + label : '') + '-' + (user.username || session.user.username || 'user') + '.' + allowed[mimeType];
  var blob = Utilities.newBlob(Utilities.base64Decode(base64Content), mimeType, fileName);
  var file = monthFolder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    Logger.log('uploadPurchaseHistoryAttachment setSharing warning: ' + (err && err.message ? err.message : err));
  }
  // รูปใช้ลิงก์ uc เพื่อให้ <img> โหลดได้ตรงๆ ส่วน PDF ใช้ลิงก์ /view ที่เปิดอ่านในเบราว์เซอร์ได้เลย
  var url = mimeType === 'application/pdf'
    ? 'https://drive.google.com/file/d/' + file.getId() + '/view'
    : 'https://drive.google.com/uc?export=view&id=' + file.getId();
  return { status: 'success', attachment_url: url, attachment_name: fileName, file_id: file.getId(), mime_type: mimeType };
}

function syncPurchaseHistoryForRequest(requestRow, status, updatedBy, remark, preserveExistingQty) {
  var statusMap = { Pending: 'Requested', Approved: 'Requested', 'On Hold': 'Requested', 'Converted to PR': 'PR Created', Purchased: 'Ordered', Received: 'Received', Rejected: 'Cancelled', Closed: 'Cancelled' };
  var purchaseStatus = statusMap[status] || 'Requested';
  return upsertPurchaseHistoryRecord({
    request_id: requestRow.request_id, history_id: 'PH-' + requestRow.request_id, source: 'Purchase Request', date: requestRow.requested_date,
    line: requestRow.line, part_id: requestRow.item_id, part_name: requestRow.item_name, brand: requestRow.brand, model: requestRow.model,
    qty_ordered: preserveExistingQty ? undefined : requestRow.request_qty, unit: requestRow.unit || '', unit_price: requestRow.unit_price,
    currency: requestRow.currency || '', requested_by: requestRow.requested_by, status: purchaseStatus,
    ordered_date: purchaseStatus === 'Ordered' ? new Date() : '', received_date: purchaseStatus === 'Received' ? new Date() : '',
    received_qty: purchaseStatus === 'Received' ? Number(requestRow.request_qty || 0) : undefined,
    updated_by: updatedBy || '', remark: remark !== undefined ? remark : requestRow.remark
  });
}

function syncPurchaseHistoryOnReceive(payload, updatedBy) {
  var sheet = getPurchaseHistorySheet();
  var values = sheet.getDataRange().getValues();
  var remaining = Number(payload.qty || 0);
  var partId = normalizePurchaseHistoryKeyPart(payload.partNo);
  var line = normalizePurchaseHistoryKeyPart(payload.process);
  var modelNorm = normalizePurchaseHistoryModel(payload.model);
  var modelOk = isMeaningfulPurchaseHistoryModel(payload.model);
  var nameNorm = normalizePurchaseHistoryName(payload.partName);
  var brandOk = isMeaningfulPurchaseHistoryBrand(payload.brand);
  var brandNorm = normalizePurchaseHistoryName(payload.brand);
  var openStatuses = { 'Requested': true, 'PR Created': true, 'Ordered': true, 'Partial Received': true };
  var matched = 0;
  for (var i = 1; i < values.length && remaining > 0; i += 1) {
    var row = values[i];
    if (toBoolean(row[22], false) || !openStatuses[String(row[16] || '')]) continue;
    // จับคู่โดยดึงทุกฟิลด์มาเทียบตามลำดับ: NO+Line → รุ่น → ชื่อ (+ยี่ห้อกันชื่อซ้ำต่างยี่ห้อ)
    var matches = false;
    var rowLineMatch = !line || normalizePurchaseHistoryKeyPart(row[5]) === line;
    // 1) part_id ตรงกัน = match ทันที — แต่เลข NO เป็นแค่ลำดับในแต่ละ Sheet/Line เท่านั้น
    //    ไม่ unique ทั้งระบบ จึงต้องอยู่ Line เดียวกันด้วยเสมอ ไม่งั้นข้ามไปเทียบรุ่น/ชื่อแทน
    if (partId && line && rowLineMatch && normalizePurchaseHistoryKeyPart(row[6]) === partId) {
      matches = true;
    } else if (rowLineMatch) {
      // ต้องอยู่ Line เดียวกัน เพื่อกันหักยอดผิดไลน์
      var rowModelOk = isMeaningfulPurchaseHistoryModel(row[9]);
      if (modelOk && rowModelOk) {
        // 2) ทั้งคู่มีรุ่น -> ตัดสินด้วยรุ่นเป็นหลัก (รุ่นต่างกัน = คนละตัว แม้ชื่อจะซ้ำ)
        matches = normalizePurchaseHistoryModel(row[9]) === modelNorm;
      } else if (nameNorm && normalizePurchaseHistoryName(row[7]) === nameNorm) {
        // 3) ฝั่งใดไม่มีรุ่น (อะไหล่ที่ไม่มี Model/Brand) -> เทียบชื่อ
        //    ถ้าทั้งคู่มียี่ห้อชัดเจนแต่คนละยี่ห้อ -> ถือว่าคนละตัว
        var rowBrandOk = isMeaningfulPurchaseHistoryBrand(row[8]);
        matches = !(brandOk && rowBrandOk && normalizePurchaseHistoryName(row[8]) !== brandNorm);
      }
    }
    if (!matches) continue;
    var orderedQty = Number(row[10] || 0), receivedBefore = Number(row[19] || 0), outstanding = Math.max(orderedQty - receivedBefore, 0);
    if (outstanding <= 0) continue;
    var applied = Math.min(outstanding, remaining), receivedTotal = receivedBefore + applied;
    upsertPurchaseHistoryRecord({
      request_id: row[1], part_id: row[6], status: receivedTotal >= orderedQty ? 'Received' : 'Partial Received',
      received_date: new Date(), received_qty: receivedTotal, updated_by: updatedBy || payload.by || '', remark: row[21]
    });
    remaining -= applied; matched += 1;
  }
  return { matched: matched, unmatched_qty: remaining };
}

// ตรวจสอบ/ Reconcile: หักยอด PO ที่ยังค้างอยู่ ย้อนหลังกับประวัติการรับเข้าทั้งหมด
// (ครอบคลุมเคสที่คำขอซื้อถูกสร้างขึ้น "ทีหลัง" การรับของจริง ซึ่งระบบหักยอดแบบ
// real-time ตอนรับของ (syncPurchaseHistoryOnReceive) ไม่มีโอกาสจับคู่ให้ เพราะ
// มันทำงานเฉพาะตอนมีการรับของใหม่เกิดขึ้นเท่านั้น ไม่ย้อนสแกนของเก่า)
function purchaseHistoryReconcileKey(line, partId, model, name) {
  var l = normalizePurchaseHistoryKeyPart(line);
  var pid = normalizePurchaseHistoryKeyPart(partId);
  if (pid) return 'P|' + l + '|' + pid;
  if (isMeaningfulPurchaseHistoryModel(model)) return 'M|' + l + '|' + normalizePurchaseHistoryModel(model);
  return 'N|' + l + '|' + normalizePurchaseHistoryName(name);
}
function reconcilePurchaseHistory(payload) {
  var user = requirePurchaseHistoryEditor({ authToken: payload.authToken });
  var sheet = getPurchaseHistorySheet();
  var values = sheet.getDataRange().getValues();
  var openStatuses = { 'Requested': true, 'PR Created': true, 'Ordered': true, 'Partial Received': true };

  var openByKey = {};
  for (var i = 1; i < values.length; i += 1) {
    var row = values[i];
    if (toBoolean(row[22], false) || !openStatuses[String(row[16] || '')]) continue;
    var key = purchaseHistoryReconcileKey(row[5], row[6], row[9], row[7]);
    (openByKey[key] = openByKey[key] || []).push({ rowIndex: i, orderedQty: Number(row[10] || 0), receivedBefore: Number(row[19] || 0), date: row[3] });
  }
  var openKeys = Object.keys(openByKey);
  if (!openKeys.length) return { status: 'success', updated: 0, qty_applied: 0 };
  openKeys.forEach(function(k) { openByKey[k].sort(function(a, b) { return new Date(a.date) - new Date(b.date); }); });

  var logRows = getLogRows().filter(function(l) { return String(l.type || '').toLowerCase().indexOf('input') > -1; });
  var inputByKey = {};
  logRows.forEach(function(l) {
    var key = purchaseHistoryReconcileKey(l.process, l.partNo, l.model, l.partName);
    if (openByKey[key] === undefined) return; // ข้ามถ้าไม่มี PO เปิดค้างสำหรับชิ้นนี้ ลดงานคำนวณ
    inputByKey[key] = (inputByKey[key] || 0) + Math.abs(Number(l.qty || 0));
  });

  var updatedCount = 0, totalApplied = 0;
  openKeys.forEach(function(key) {
    var avail = Number(inputByKey[key] || 0);
    if (avail <= 0) return;
    var rows = openByKey[key];
    for (var j = 0; j < rows.length && avail > 0; j += 1) {
      var r = rows[j];
      var outstanding = Math.max(r.orderedQty - r.receivedBefore, 0);
      if (outstanding <= 0) continue;
      var applied = Math.min(outstanding, avail);
      var receivedTotal = r.receivedBefore + applied;
      var existingRow = values[r.rowIndex];
      upsertPurchaseHistoryRecord({
        request_id: existingRow[1], part_id: existingRow[6], status: receivedTotal >= r.orderedQty ? 'Received' : 'Partial Received',
        received_date: new Date(), received_qty: receivedTotal, updated_by: user.username, remark: existingRow[21]
      });
      avail -= applied; updatedCount += 1; totalApplied += applied;
    }
  });
  return { status: 'success', updated: updatedCount, qty_applied: totalApplied };
}

function bulkUpdateOrderRequestStatus(payload) {
  var ids = Array.isArray(payload.request_ids) ? payload.request_ids : [];
  var targetStatus = String(payload.status || '');
  var allowed = { Purchased: 'request_order_approve', Received: 'request_order_approve', Rejected: 'request_order_reject' };
  if (!ids.length) throw new Error('กรุณาเลือกรายการอย่างน้อย 1 รายการ');
  if (!allowed[targetStatus]) throw new Error('สถานะ Bulk Update ไม่ถูกต้อง');
  var user = requirePermission({ authToken: payload.authToken }, allowed[targetStatus]);
  if (ORDER_REQUEST_STATUSES.indexOf(targetStatus) === -1) throw new Error('สถานะไม่ถูกต้อง: ' + targetStatus);

  var sheet = getOrderRequestSheet();
  var values = sheet.getDataRange().getValues();
  var headers = values[0] || [];
  var idx = {};
  headers.forEach(function(h, i) { idx[h] = i; });
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var idSet = {};
  ids.forEach(function(id) { idSet[String(id)] = true; });
  var updatedCount = 0;

  for (var i = 1; i < values.length; i += 1) {
    if (!idSet[String(values[i][idx.request_id])]) continue;
    var updatedRow = values[i].slice();
    updatedRow[idx.status] = targetStatus;
    updatedRow[idx.admin_comment] = payload.admin_comment || '';
    updatedRow[idx.updated_at] = now;
    if (targetStatus === 'Approved') {
      updatedRow[idx.approved_by] = user.username || '';
      updatedRow[idx.approved_date] = now;
    }
    sheet.getRange(i + 1, 1, 1, updatedRow.length).setValues([updatedRow]);
    try {
      syncPurchaseHistoryForRequest(toRequestObject(headers, updatedRow), targetStatus, user.username, payload.admin_comment || values[i][idx.remark] || '', true);
    } catch (historyErr) {
      Logger.log('bulkUpdateOrderRequestStatus PurchaseHistory warning [' + values[i][idx.request_id] + ']: ' + (historyErr && historyErr.message ? historyErr.message : historyErr));
    }
    updatedCount += 1;
  }

  return { status: 'success', updated_status: targetStatus, count: updatedCount };
}


function getOrderRequestSheet() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.requestSheetName);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(ORDER_REQUEST_HEADERS);
    } else {
      var currentHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), ORDER_REQUEST_HEADERS.length)).getValues()[0];
      ORDER_REQUEST_HEADERS.forEach(function(header) {
        if (currentHeaders.indexOf(header) !== -1) return;
        var nextColumn = sheet.getLastColumn() + 1;
        sheet.getRange(1, nextColumn).setValue(header);
        currentHeaders.push(header);
      });
    }
    return sheet;
  } catch (err) {
    Logger.log('getOrderRequestSheet error: ' + (err && err.message ? err.message : err));
    throw err;
  }
}

function toRequestObject(headers, row) {
  var out = {};
  headers.forEach(function(h, i) { out[h] = row[i]; });
  return out;
}

function ensureOrderRequestsSheetReady(payload) {
  try {
    requirePermission({ authToken: payload.authToken }, 'view');
    var sheet = getOrderRequestSheet();
    return { status: 'success', sheet: sheet.getName(), ready: true };
  } catch (err) {
    Logger.log('ensureOrderRequestsSheetReady error: ' + (err && err.message ? err.message : err));
    throw err;
  }
}

// หา request_id ของคำขอที่ถูกบันทึกด้วย client_uid นี้ไปแล้ว (ไล่จากแถวล่างสุดขึ้นไป
// เพราะคำขอที่เพิ่งส่งอยู่ท้ายชีตเสมอ) ไม่เจอคืนค่าว่าง
function findOrderRequestIdByClientUid(sheet, idx, clientUid) {
  if (!clientUid || idx.client_uid === undefined || idx.request_id === undefined) return '';
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return '';
  var uids = sheet.getRange(2, idx.client_uid + 1, lastRow - 1, 1).getValues();
  for (var i = uids.length - 1; i >= 0; i -= 1) {
    if (String(uids[i][0]).trim() === clientUid) {
      return String(sheet.getRange(i + 2, idx.request_id + 1).getValue() || '');
    }
  }
  return '';
}

function createOrderRequest(payload) {
  // ล็อกแบบเดียวกับ approvePR — กันสองคำขอที่ยิงพร้อมกันเช็ค client_uid ไม่เจอทั้งคู่
  // แล้วต่างคนต่าง append จนได้แถวซ้ำ
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var session = getSessionUser({ authToken: payload.authToken });
    var user = findUserByUsername(session.user.username);
    requirePermission({ authToken: payload.authToken }, 'request_order_create');
    var sheet = getOrderRequestSheet();
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var idx = {};
    headers.forEach(function(h, i) { idx[h] = i; });

    // เคสจริงที่ผู้ใช้เจอ: กดส่ง → ของเข้าชีตแล้ว แต่เน็ตหลุดตอนรับคำตอบ เว็บขึ้น "ไม่สำเร็จ"
    // ผู้ใช้เลยกดส่งซ้ำ → ได้คำขอซ้ำ 2 ใบ ตอนนี้ใบที่สองจะเจอ client_uid เดิม
    // แล้วคืนใบเดิมกลับไปเป็น success แทนการสร้างแถวใหม่
    var clientUid = String(payload.client_uid || '').trim();
    var duplicateOf = findOrderRequestIdByClientUid(sheet, idx, clientUid);
    if (duplicateOf) {
      Logger.log('createOrderRequest duplicate suppressed: ' + clientUid + ' → ' + duplicateOf);
      return { status: 'success', request_id: duplicateOf, duplicate: true, purchase_history_recorded: true };
    }

    var now = new Date();
    var requestId = 'REQ-' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '-' + Utilities.getUuid().slice(0, 8);
    var attachmentUrl = String(payload.attachment_url || '');
    if (/^data:image\//i.test(attachmentUrl)) {
      attachmentUrl = uploadOrderRequestAttachmentToDrive({
        dataUrl: attachmentUrl,
        requestId: requestId,
        line: payload.line || '',
        requestedBy: user.username || ''
      });
    }
    var stamp = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    var values = {
      request_id: requestId,
      requested_date: payload.requested_date || stamp,
      requested_by: user.username,
      requester_role: user.role,
      item_id: payload.item_id || '',
      item_name: payload.item_name || '',
      model: payload.model || '',
      brand: payload.brand || '',
      category: payload.category || '',
      line: payload.line || '',
      current_stock: Number(payload.current_stock || 0),
      min: Number(payload.min || 0),
      max: Number(payload.max || 0),
      request_qty: Number(payload.request_qty || 0),
      priority: payload.priority || 'Normal',
      reason: payload.reason || '',
      expected_use_date: payload.expected_use_date || '',
      remark: payload.remark || '',
      attachment_url: attachmentUrl,
      status: 'Pending',
      admin_comment: '',
      approved_by: '',
      approved_date: '',
      converted_pr_id: '',
      updated_at: stamp,
      unit: payload.unit || '',
      unit_price: payload.unit_price === undefined ? '' : payload.unit_price,
      currency: payload.currency || '',
      client_uid: clientUid
    };
    // เขียนตามลำดับหัวคอลัมน์จริงในชีต ไม่ยึดลำดับใน ORDER_REQUEST_HEADERS ตายตัว
    // (ชีตเก่าที่ยังไม่มี client_uid จะถูก getOrderRequestSheet เติมคอลัมน์ให้ก่อนแล้ว)
    var row = headers.map(function(h) {
      var v = values[h];
      return v === undefined ? '' : v;
    });
    sheet.appendRow(row);
    var purchaseHistoryRecorded = true;
    try {
      syncPurchaseHistoryForRequest(toRequestObject(headers, row), 'Pending', user.username, payload.remark || '');
    } catch (historyErr) {
      purchaseHistoryRecorded = false;
      Logger.log('createOrderRequest PurchaseHistory warning: ' + (historyErr && historyErr.message ? historyErr.message : historyErr));
    }
    return { status: 'success', request_id: requestId, purchase_history_recorded: purchaseHistoryRecorded };
  } catch (err) {
    Logger.log('createOrderRequest error: ' + (err && err.message ? err.message : err));
    throw err;
  } finally {
    lock.releaseLock();
  }
}

function uploadOrderRequestAttachmentToDrive(payload) {
  var dataUrl = String(payload.dataUrl || '');
  if (!dataUrl) return '';
  var mimeType = getDataUrlMimeType(dataUrl);
  if (!mimeType) throw new Error('รูปแบบไฟล์แนบไม่ถูกต้อง');
  // PDF = เอกสารประกอบการขอซื้อ/ใบเสนอราคา ของที่ไม่มีในระบบ (เช่น แบตโน้ตบุ๊ก)
  var allowed = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf' };
  if (!allowed[mimeType]) throw new Error('ไฟล์แนบรองรับเฉพาะ jpg, png, webp, pdf');

  var root = DriveApp.getFolderById('1XWO5rGpku35gSTMAh4HDOCHa6GJIkoS3');
  var reqRoot = getOrCreateChildFolder(root, 'order-requests');
  var lineFolder = getOrCreateChildFolder(reqRoot, String(payload.line || 'UnknownLine'));
  var requesterFolder = getOrCreateChildFolder(lineFolder, String(payload.requestedBy || 'unknown-user'));

  var ext = allowed[mimeType];
  var fileName = String(payload.requestId || ('REQ-' + Date.now())) + '-' + Date.now() + '.' + ext;
  var base64Content = dataUrl.split(',')[1] || '';
  var blob = Utilities.newBlob(Utilities.base64Decode(base64Content), mimeType, fileName);
  var file = requesterFolder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    Logger.log('uploadOrderRequestAttachmentToDrive setSharing warning: ' + (err && err.message ? err.message : err));
  }
  // PDF ใช้ลิงก์หน้าดูไฟล์ของ Drive (เปิดอ่านได้) — หน้าเว็บแยกจากรูปด้วยรูปแบบลิงก์ /file/d/
  if (ext === 'pdf') return 'https://drive.google.com/file/d/' + file.getId() + '/view';
  return 'https://drive.google.com/uc?export=view&id=' + file.getId();
}

function uploadRequestAttachment(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  var user = findUserByUsername(session.user.username);
  requirePermission({ authToken: payload.authToken }, 'request_order_create');
  var dataUrl = String(payload.dataUrl || payload.fileBase64 || '');
  if (!dataUrl) throw new Error('ไม่พบข้อมูลรูปภาพ');
  var requestId = 'REQUPLOAD-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  var attachmentUrl = uploadOrderRequestAttachmentToDrive({
    dataUrl: dataUrl,
    requestId: requestId,
    line: payload.line || '',
    requestedBy: user.username || ''
  });
  var fileIdMatch = attachmentUrl.match(/id=([^&]+)/) || attachmentUrl.match(/\/file\/d\/([^/]+)/);
  return {
    status: 'success',
    attachment_url: attachmentUrl,
    file_id: fileIdMatch ? fileIdMatch[1] : '',
    view_url: fileIdMatch ? ('https://drive.google.com/file/d/' + fileIdMatch[1] + '/view') : ''
  };
}

function getOrderRequests(payload) {
  try {
    var session = getSessionUser({ authToken: payload.authToken });
    var user = findUserByUsername(session.user.username);
    var canViewAll = hasPermissionForUser(user, 'request_order_view_all');
    var canViewOwn = hasPermissionForUser(user, 'request_order_view_own');
    if (!canViewAll && !canViewOwn) throw new Error('ไม่มีสิทธิ์ดูคำขอซื้อ');
    var sheet = getOrderRequestSheet();
    var values = sheet.getDataRange().getValues();
    if (values.length <= 1) return [];
    var headers = values[0];
    return values.slice(1).map(function(r) { return toRequestObject(headers, r); }).filter(function(item) {
      if (canViewAll) return true;
      return String(item.requested_by || '') === String(user.username || '');
    });
  } catch (err) {
    Logger.log('getOrderRequests error: ' + (err && err.message ? err.message : err));
    throw err;
  }
}

function updateOrderRequestStatus(payload, nextStatus) {
  if (ORDER_REQUEST_STATUSES.indexOf(nextStatus) === -1) throw new Error('สถานะไม่ถูกต้อง: ' + nextStatus);
  var session = getSessionUser({ authToken: payload.authToken });
  var user = findUserByUsername(session.user.username);
  var sheet = getOrderRequestSheet();
  var values = sheet.getDataRange().getValues();
  var headers = values[0];
  var idx = {};
  headers.forEach(function(h, i) { idx[h] = i; });
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][idx.request_id]) === String(payload.request_id)) {
      var updatedRow = values[i].slice();
      updatedRow[idx.status] = nextStatus;
      updatedRow[idx.admin_comment] = payload.admin_comment || '';
      updatedRow[idx.updated_at] = now;
      if (nextStatus === 'Approved') {
        updatedRow[idx.approved_by] = user.username || '';
        updatedRow[idx.approved_date] = now;
      }
      sheet.getRange(i + 1, 1, 1, updatedRow.length).setValues([updatedRow]);
      try {
        syncPurchaseHistoryForRequest(toRequestObject(headers, updatedRow), nextStatus, user.username, payload.admin_comment || values[i][idx.remark] || '', true);
      } catch (historyErr) {
        Logger.log('updateOrderRequestStatus PurchaseHistory warning: ' + (historyErr && historyErr.message ? historyErr.message : historyErr));
      }
      return { status: 'success', request_id: payload.request_id, updated_status: nextStatus };
    }
  }
  throw new Error('ไม่พบ request_id');
}

var ORDER_REQUEST_EDITABLE_FIELDS = ['item_name', 'model', 'brand', 'category', 'line', 'request_qty', 'unit', 'reason', 'remark'];
var ORDER_REQUEST_EDITABLE_STATUSES = { Pending: true, 'On Hold': true };

// แก้ไขรายละเอียดคำขอซื้อ (ชื่อ/รุ่น/แบรนด์/Line/จำนวน/หน่วย/เหตุผล/หมายเหตุ) —
// ให้ Admin แก้ไขข้อมูลที่ผู้ขอกรอกผิด/ไม่ครบ ก่อนอนุมัติ แก้ได้เฉพาะรายการที่ยังไม่อนุมัติ (Pending/On Hold)
function editOrderRequest(payload) {
  requirePermission({ authToken: payload.authToken }, 'request_order_edit');
  var session = getSessionUser({ authToken: payload.authToken });
  var user = findUserByUsername(session.user.username);
  var requestId = String(payload.request_id || '').trim();
  if (!requestId) throw new Error('ไม่พบ request_id');
  var sheet = getOrderRequestSheet();
  var values = sheet.getDataRange().getValues();
  var headers = values[0];
  var idx = {};
  headers.forEach(function(h, i) { idx[h] = i; });
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  for (var i = 1; i < values.length; i += 1) {
    if (String(values[i][idx.request_id]) !== requestId) continue;
    var row = values[i].slice();
    var currentStatus = String(row[idx.status] || 'Pending');
    if (!ORDER_REQUEST_EDITABLE_STATUSES[currentStatus]) {
      throw new Error('แก้ไขได้เฉพาะรายการที่ยังไม่อนุมัติ (Pending / On Hold) เท่านั้น — สถานะปัจจุบัน: ' + currentStatus);
    }
    ORDER_REQUEST_EDITABLE_FIELDS.forEach(function(field) {
      if (payload[field] === undefined) return;
      var col = idx[field];
      if (col === undefined) return;
      row[col] = (field === 'request_qty') ? Number(payload[field] || 0) : String(payload[field]).trim();
    });
    if (!String(row[idx.item_name] || '').trim()) throw new Error('กรุณาระบุชื่ออะไหล่');
    if (!(Number(row[idx.request_qty]) > 0)) throw new Error('จำนวนต้องมากกว่า 0');
    row[idx.updated_at] = now;
    var editNote = '✏️ แก้ไขโดย ' + (user.username || '') + ' เมื่อ ' + now;
    var existingComment = String(row[idx.admin_comment] || '').trim();
    row[idx.admin_comment] = existingComment ? (existingComment + ' | ' + editNote) : editNote;
    sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
    try {
      syncPurchaseHistoryForRequest(toRequestObject(headers, row), currentStatus, user.username, row[idx.remark] || '', true);
    } catch (historyErr) {
      Logger.log('editOrderRequest PurchaseHistory warning: ' + (historyErr && historyErr.message ? historyErr.message : historyErr));
    }
    return { status: 'success', request_id: requestId };
  }
  throw new Error('ไม่พบ request_id');
}

function approveOrderRequest(payload) { requirePermission({ authToken: payload.authToken }, 'request_order_approve'); return updateOrderRequestStatus(payload, 'Approved'); }
function rejectOrderRequest(payload) { requirePermission({ authToken: payload.authToken }, 'request_order_reject'); return updateOrderRequestStatus(payload, 'Rejected'); }
function holdOrderRequest(payload) { requirePermission({ authToken: payload.authToken }, 'request_order_approve'); return updateOrderRequestStatus(payload, 'On Hold'); }
function closeOrderRequest(payload) { requirePermission({ authToken: payload.authToken }, 'request_order_close'); return updateOrderRequestStatus(payload, 'Closed'); }
function markOrderRequestPurchased(payload) { requirePermission({ authToken: payload.authToken }, 'request_order_approve'); return updateOrderRequestStatus(payload, 'Purchased'); }
function markOrderRequestReceived(payload) { requirePermission({ authToken: payload.authToken }, 'request_order_approve'); return updateOrderRequestStatus(payload, 'Received'); }
// request_ids มาได้ทั้ง array (POST) และสตริงคั่นด้วย , (GET/JSONP แปลง array เป็นสตริง)
function parseOrderRequestIdList(raw) {
  var list = Array.isArray(raw) ? raw : String(raw || '').split(',');
  return list.map(function(v) { return String(v || '').trim(); }).filter(Boolean);
}
function convertOrderRequestsToPR(payload) {
  requirePermission({ authToken: payload.authToken }, 'request_order_convert_pr');
  var ids = parseOrderRequestIdList(payload.request_ids);
  if (!ids.length) throw new Error('ต้องมี request_ids อย่างน้อย 1 รายการ');
  var convertedPrId = payload.converted_pr_id || ('PR-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss'));
  return markOrderRequestsConvertedToPr(payload.authToken, ids, convertedPrId, payload.admin_comment || '');
}
// ผูกคำขอซื้อกับ PR: สถานะ → "Converted to PR" + เก็บเลข PR จริงไว้ที่ converted_pr_id
function markOrderRequestsConvertedToPr(authToken, ids, convertedPrId, adminComment) {
  var sheet = getOrderRequestSheet();
  var values = sheet.getDataRange().getValues();
  var headers = values[0] || [];
  var idxRid = headers.indexOf('request_id');
  var idxPr = headers.indexOf('converted_pr_id');
  if (idxRid === -1 || idxPr === -1) throw new Error('โครงสร้างชีท OrderRequests ไม่ถูกต้อง');

  ids.forEach(function(id) {
    updateOrderRequestStatus({ authToken: authToken, request_id: id, admin_comment: adminComment || '' }, 'Converted to PR');
    for (var i = 1; i < values.length; i += 1) {
      if (String(values[i][idxRid]) === String(id)) {
        sheet.getRange(i + 1, idxPr + 1).setValue(convertedPrId);
        try {
          updatePurchaseHistoryForRequest(id, { request_type: 'PR' });
        } catch (historyErr) {
          Logger.log('convertOrderRequestsToPR PurchaseHistory warning: ' + (historyErr && historyErr.message ? historyErr.message : historyErr));
        }
        break;
      }
    }
  });
  return { status: 'success', converted_pr_id: convertedPrId, count: ids.length };
}

// =============================
// PURCHASE REQUEST (PR) — ประตูอนุมัติก่อนปริ้น + audit
// เก็บ 3 ชีทแยก: PRHeaders / PRLines / PRAudit
// กติกา: qty_requested ล็อก ห้ามเขียนทับ, qty_approved เท่านั้นที่หัวหน้าแก้ได้
// สถานะ: DRAFT -> PENDING -> APPROVED / REJECTED (ปริ้นได้เฉพาะ APPROVED)
// =============================
function prStr(v) { return v === undefined || v === null ? '' : String(v); }

function getPrSheetWithHeaders(sheetName, headers) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, sheetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  } else {
    // เพิ่มคอลัมน์ที่ขาดแบบ additive (ไม่ทำลายของเดิม) เหมือน getOrderRequestSheet
    var currentHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), headers.length)).getValues()[0];
    headers.forEach(function(header) {
      if (currentHeaders.indexOf(header) !== -1) return;
      var nextColumn = sheet.getLastColumn() + 1;
      sheet.getRange(1, nextColumn).setValue(header);
      currentHeaders.push(header);
    });
  }
  return sheet;
}
function getPrHeaderSheet() { return getPrSheetWithHeaders(SPARE_APP_CONFIG.prHeaderSheetName, PR_HEADER_HEADERS); }
function getPrLinesSheet() { return getPrSheetWithHeaders(SPARE_APP_CONFIG.prLinesSheetName, PR_LINE_HEADERS); }
function getPrAuditSheet() { return getPrSheetWithHeaders(SPARE_APP_CONFIG.prAuditSheetName, PR_AUDIT_HEADERS); }

function prIndexMap(headerRow) {
  var idx = {};
  (headerRow || []).forEach(function(h, i) { idx[String(h)] = i; });
  return idx;
}

function appendPrAudit(prId, action, actor, line, oldQty, newQty, detail) {
  try {
    getPrAuditSheet().appendRow([
      Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'),
      prStr(prId), prStr(action), prStr(actor), prStr(line),
      (oldQty === undefined || oldQty === null ? '' : oldQty),
      (newQty === undefined || newQty === null ? '' : newQty),
      prStr(detail)
    ]);
  } catch (auditErr) {
    Logger.log('appendPrAudit warning [' + prId + '/' + action + ']: ' + (auditErr && auditErr.message ? auditErr.message : auditErr));
  }
}

function parsePrLinesInput(raw) {
  if (!raw) return [];
  var parsed = raw;
  if (typeof raw === 'string') {
    try { parsed = JSON.parse(raw); } catch (err) { throw new Error('รูปแบบ lines_json ไม่ถูกต้อง'); }
  }
  return Array.isArray(parsed) ? parsed : [];
}

// หัวหน้า (leader/supervisor) เห็น+อนุมัติได้เฉพาะไลน์ตัวเอง; admin/manager (pr_view_all) ข้ามไลน์ได้
// หัวหน้าที่ยังไม่ถูกกำหนดไลน์ (user.line ว่าง) จะไม่ถูกจำกัด เพื่อไม่ให้ระบบล็อกตัวเอง
function prUserCanAccessLine(user, prLine) {
  if (user.permissions && user.permissions.pr_view_all) return true;
  var myLine = String(user.line || '').trim();
  if (!myLine) return true;
  return String(prLine || '').trim() === myLine;
}

function prHeaderRowToCard(hIdx, row) {
  return {
    pr_id: prStr(row[hIdx.pr_id]),
    status: prStr(row[hIdx.status]),
    created_by: prStr(row[hIdx.created_by]),
    created_at: prStr(row[hIdx.created_at]),
    line: prStr(row[hIdx.line]),
    dept: prStr(row[hIdx.dept]),
    item_count: Number(row[hIdx.item_count] || 0),
    total_amount: Number(row[hIdx.total_amount] || 0),
    approved_by: prStr(row[hIdx.approved_by]),
    approved_at: prStr(row[hIdx.approved_at]),
    reject_reason: prStr(row[hIdx.reject_reason]),
    updated_at: prStr(row[hIdx.updated_at]),
    assigned_to: hIdx.assigned_to !== undefined ? prStr(row[hIdx.assigned_to]) : '',
    gr_tracked: prIsTracked(hIdx, row),
    ordered_by: hIdx.ordered_by !== undefined ? prStr(row[hIdx.ordered_by]) : '',
    ordered_at: hIdx.ordered_at !== undefined ? normalizeLogTimestamp(row[hIdx.ordered_at]) : '',
    po_no: hIdx.po_no !== undefined ? prStr(row[hIdx.po_no]) : '',
    vendor: hIdx.vendor !== undefined ? prStr(row[hIdx.vendor]) : '',
    closed_at: hIdx.closed_at !== undefined ? normalizeLogTimestamp(row[hIdx.closed_at]) : '',
    close_reason: hIdx.close_reason !== undefined ? prStr(row[hIdx.close_reason]) : ''
  };
}

// อ่านการ์ด PR ตามสถานะที่ต้องการ (filter ตาม role/line ของผู้ใช้)
function listPrCardsForUser(user, statuses) {
  var wanted = {};
  (statuses || []).forEach(function(s) { wanted[s] = true; });
  var sheet = getPrHeaderSheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var hIdx = prIndexMap(data[0]);
  var cards = [];
  for (var i = 1; i < data.length; i += 1) {
    var row = data[i];
    var status = prStr(row[hIdx.status]);
    if (!wanted[status]) continue;
    if (!prUserCanAccessLine(user, prStr(row[hIdx.line]))) continue;
    // PR ที่ระบุผู้อนุมัติไว้ — โชว์เฉพาะผู้ถูกมอบหมาย / คนเห็นทุกไลน์ / คนสร้างเอง (ติดตามใบตัวเอง)
    var assignedTo = hIdx.assigned_to !== undefined ? prStr(row[hIdx.assigned_to]).trim() : '';
    if (assignedTo && assignedTo !== user.username && prStr(row[hIdx.created_by]) !== user.username && !(user.permissions && user.permissions.pr_view_all)) continue;
    cards.push(prHeaderRowToCard(hIdx, row));
  }
  cards.sort(function(a, b) {
    return String(b.created_at || '').localeCompare(String(a.created_at || ''));
  });
  return cards;
}

function findPrHeaderRow(data, hIdx, prId) {
  for (var i = 1; i < data.length; i += 1) {
    if (String(data[i][hIdx.pr_id]) === String(prId)) return i;
  }
  return -1;
}

// เอกสารแนบของ PR — รับเฉพาะลิงก์ Google Drive ที่ได้จาก uploadPrAttachment กันคนยัดลิงก์แปลกปลอม
// จำกัด 10 ไฟล์ต่อใบ กันเซลล์บวม
var PR_ATTACH_MAX_FILES = 10;
function parsePrAttachmentsInput(raw) {
  var list = raw;
  if (typeof raw === 'string') {
    if (!raw.trim()) return [];
    try { list = JSON.parse(raw); } catch (err) { return []; }
  }
  if (!Array.isArray(list)) return [];
  return list.map(function(att) {
    return { url: String((att && att.url) || '').trim(), name: String((att && att.name) || '').trim().slice(0, 120) };
  }).filter(function(att) {
    return /^https:\/\/drive\.google\.com\//.test(att.url);
  }).slice(0, PR_ATTACH_MAX_FILES);
}

// อัปโหลดเอกสารแนบก่อนส่ง PR ให้อนุมัติ — เก็บใน Drive โฟลเดอร์ pr-attachments/<yyyy-MM>/
function uploadPrAttachment(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'pr_create');
  var dataUrl = String(payload.dataUrl || payload.fileBase64 || '');
  if (!dataUrl) throw new Error('ไม่พบข้อมูลไฟล์');
  var mimeType = getDataUrlMimeType(dataUrl);
  var allowed = {
    'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx', 'application/vnd.ms-excel': 'xls',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx', 'application/msword': 'doc'
  };
  if (!mimeType || !allowed[mimeType]) throw new Error('เอกสารแนบรองรับเฉพาะ รูป, PDF, Excel, Word');
  var base64Content = dataUrl.split(',')[1] || '';
  if (!base64Content) throw new Error('ไฟล์แนบเสียหาย');
  var month = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM');
  var root = DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID);
  var monthFolder = getOrCreateChildFolder(getOrCreateChildFolder(root, 'pr-attachments'), month);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss');
  var original = String(payload.fileName || '').trim().replace(/\.[^.]+$/, '').replace(/[\/:*?"<>|]/g, ' ').slice(0, 60);
  var fileName = 'PRDOC-' + stamp + (original ? '-' + original : '') + '-' + (user.username || 'user') + '.' + allowed[mimeType];
  var blob = Utilities.newBlob(Utilities.base64Decode(base64Content), mimeType, fileName);
  var file = monthFolder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    Logger.log('uploadPrAttachment setSharing warning: ' + (err && err.message ? err.message : err));
  }
  return { status: 'success', attachment_url: 'https://drive.google.com/file/d/' + file.getId() + '/view', attachment_name: String(payload.fileName || fileName), file_id: file.getId(), mime_type: mimeType };
}

// สร้าง PR ใหม่ -> สถานะ PENDING (ปริ้นไม่ได้จนกว่าจะอนุมัติ) แบบ atomic
function createPR(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return createPRUnlocked(payload); } finally { lock.releaseLock(); }
}
function createPRUnlocked(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'pr_create');
  var lines = parsePrLinesInput(payload.lines_json || payload.lines);
  if (!lines.length) throw new Error('ต้องมีรายการอย่างน้อย 1 บรรทัดใน PR');

  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var headerLine = String(payload.line || user.line || '').trim();
  var dept = String(payload.dept || '').trim();

  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  // ระบบ PR → GR เปิดแล้ว: เลข PR ออกจาก server แบบรันต่อเนื่องเสมอ (ไม่ใช้เลขที่หน้าเว็บสุ่มมา)
  // และติดธง gr_tracked ให้ใบนี้ถูกติดตามการรับของ
  var tracked = isPrGrSystemEnabled();
  var prId = tracked ? generatePrRunningId(hData, hIdx, new Date()) : (String(payload.pr_id || '').trim() ||
    ('PR-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100)));
  if (findPrHeaderRow(hData, hIdx, prId) !== -1) throw new Error('pr_id ซ้ำในระบบ: ' + prId);
  // แก้ไขแล้วส่งใหม่จาก PR ที่ถูกตีกลับ — เช็คใบเดิมก่อนสร้าง (ต้องเป็นของตัวเองและยังอยู่สถานะตีกลับ)
  // สร้างใบใหม่เสร็จแล้วค่อยปิดใบเดิมเป็นยกเลิก ใบเดิมจะได้ไม่ค้างอยู่ในแท็บ "ถูกตีกลับ"
  var resubmitOf = String(payload.resubmit_of || '').trim();
  if (resubmitOf) {
    var oldRow = findPrHeaderRow(hData, hIdx, resubmitOf);
    if (oldRow === -1) throw new Error('ไม่พบ PR เดิมที่จะส่งใหม่: ' + resubmitOf);
    if (prStr(hData[oldRow][hIdx.created_by]) !== user.username) throw new Error('ส่งใหม่ได้เฉพาะ PR ที่ตัวเองสร้าง');
    if (prStr(hData[oldRow][hIdx.status]) !== 'REJECTED') throw new Error('PR ' + resubmitOf + ' ไม่ได้อยู่สถานะตีกลับแล้ว');
  }

  var linesSheet = getPrLinesSheet();
  var lHeaderRow = linesSheet.getRange(1, 1, 1, linesSheet.getLastColumn()).getValues()[0];
  var lIdx = prIndexMap(lHeaderRow);
  var totalAmount = 0;
  var lineRows = lines.map(function(ln, i) {
    var qtyReq = Number(ln.qty_requested !== undefined ? ln.qty_requested : ln.qty) || 0;
    if (qtyReq <= 0) throw new Error('qty_requested ต้องมากกว่า 0 (บรรทัด ' + (i + 1) + ')');
    var price = Number(ln.unit_price || 0) || 0;
    totalAmount += qtyReq * price;
    var rowArr = new Array(lHeaderRow.length).fill('');
    rowArr[lIdx.pr_id] = prId;
    rowArr[lIdx.line_no] = i + 1;
    rowArr[lIdx.part_no] = prStr(ln.part_no || ln.no);
    rowArr[lIdx.part_name] = prStr(ln.part_name || ln.name);
    rowArr[lIdx.model] = prStr(ln.model);
    rowArr[lIdx.brand] = prStr(ln.brand);
    rowArr[lIdx.category] = prStr(ln.category);
    rowArr[lIdx.unit] = prStr(ln.unit || 'PCS');
    rowArr[lIdx.qty_requested] = qtyReq;       // ล็อก — ห้ามแก้หลังจากนี้
    rowArr[lIdx.qty_approved] = qtyReq;          // เริ่มต้นเท่ากับที่ขอ ให้หัวหน้าปรับลดได้
    rowArr[lIdx.unit_price] = price;
    rowArr[lIdx.remark] = prStr(ln.remark);
    // สแนปช็อตรูปไว้ตอนสร้าง PR — ผู้อนุมัติจะได้เห็นรูปประกอบตอนตรวจ/แก้ยอด โดยไม่ต้องพึ่ง
    // cache ฝั่ง client ของไลน์นั้น (ซึ่งอาจไม่มีถ้าไม่เคยเปิดไลน์นี้มาก่อน) หรือ master ที่อาจถูกแก้ทีหลัง
    if (lIdx.image_url !== undefined) rowArr[lIdx.image_url] = prStr(ln.image_url || ln.image || '');
    if (tracked) rowArr[lIdx.qty_received] = 0;
    return rowArr;
  });
  linesSheet.getRange(linesSheet.getLastRow() + 1, 1, lineRows.length, lHeaderRow.length).setValues(lineRows);

  // ผู้อนุมัติที่ถูกระบุ (optional) — ถ้าระบุมา ต้องเป็น user ที่มีสิทธิ์อนุมัติไลน์นี้จริง
  // PR ที่ระบุคนไว้จะโชว์ใน Inbox เฉพาะคนนั้น (+ คนเห็นทุกไลน์ + คนสร้างเอง) — เป็นการ routing
  // ไม่ใช่ lock: คนที่มีสิทธิ์คนอื่นยังอนุมัติแทนได้ถ้าเปิด PR ตรงๆ (กันใบค้างตอนคนถูกระบุไม่อยู่)
  var assignedTo = String(payload.assign_to || '').trim();
  if (assignedTo) {
    var assignee = findUserByUsername(assignedTo);
    if (!assignee || !assignee.isActive || !assignee.permissions || !assignee.permissions.pr_approve || !prUserCanAccessLine(assignee, headerLine)) {
      throw new Error('ผู้อนุมัติที่ระบุ (' + assignedTo + ') ไม่มีสิทธิ์อนุมัติ PR ของไลน์นี้');
    }
  }

  var headerRowArr = new Array(hData[0].length).fill('');
  headerRowArr[hIdx.pr_id] = prId;
  headerRowArr[hIdx.status] = 'PENDING';
  headerRowArr[hIdx.created_by] = user.username;
  headerRowArr[hIdx.created_at] = now;
  headerRowArr[hIdx.line] = headerLine;
  headerRowArr[hIdx.dept] = dept;
  headerRowArr[hIdx.item_count] = lines.length;
  headerRowArr[hIdx.total_amount] = totalAmount;
  headerRowArr[hIdx.updated_at] = now;
  if (hIdx.assigned_to !== undefined) headerRowArr[hIdx.assigned_to] = assignedTo;
  if (tracked) headerRowArr[hIdx.gr_tracked] = 'Y';
  // สแนปช็อตกราฟงบ Spare part ตอนกดส่งอนุมัติ (HTML ที่หน้า builder เห็นอยู่ตรงๆ) — แนบให้
  // หัวหน้าเห็นภาพรวมงบตอนตรวจ ไม่ต้องเปิดหน้า PR builder เองแยกต่างหาก จำกัดความยาวกันเซลล์บวม
  if (hIdx.budget_snapshot_html !== undefined) {
    headerRowArr[hIdx.budget_snapshot_html] = String(payload.budget_snapshot_html || '').slice(0, 20000);
  }
  // เอกสารแนบที่คนส่งอัปโหลดไว้ก่อนกดส่งอนุมัติ (ใบเสนอราคา/รูป/สเปก) — เก็บเป็น JSON [{url,name}]
  if (hIdx.attachments_json !== undefined) {
    var prAttachments = parsePrAttachmentsInput(payload.attachments_json);
    if (prAttachments.length) headerRowArr[hIdx.attachments_json] = JSON.stringify(prAttachments);
  }
  headerSheet.appendRow(headerRowArr);

  appendPrAudit(prId, 'CREATE', user.username, headerLine, '', '', lines.length + ' รายการ' + (assignedTo ? ' · มอบหมายให้ ' + assignedTo : ''));
  // บันทึกร่องรอยการ Bypass งบ Spare part (ถ้าผู้ใช้ยืนยันเปิด PR ทั้งที่เกินงบ) — เก็บว่าใคร/
  // เกินไลน์ไหนเท่าไหร่/เหตุผล เพื่อให้หัวหน้าเห็นตอนอนุมัติและตรวจสอบย้อนหลังได้
  if (toBoolean(payload.budget_bypass, false)) {
    var bypassReason = String(payload.bypass_reason || '').trim() || '(ไม่ระบุเหตุผล)';
    var bypassDetail = '⚠️ เปิด PR ทั้งที่เกินงบ Spare part — เหตุผล: ' + bypassReason;
    var overInfo = String(payload.budget_over_detail || '').trim();
    if (overInfo) bypassDetail += ' | ' + overInfo;
    appendPrAudit(prId, 'BUDGET_BYPASS', user.username, headerLine, '', '', bypassDetail);
  }
  var resubmitWarning = '';
  if (resubmitOf) {
    appendPrAudit(prId, 'RESUBMIT', user.username, headerLine, '', '', 'แก้ไขแล้วส่งใหม่จาก ' + resubmitOf);
    // ใบใหม่ถูกบันทึกไปแล้ว — ปิดใบเดิมพลาดห้าม throw (ไม่งั้นคนกดซ้ำแล้วได้ PR ใหม่เบิ้ล) ส่งคำเตือนกลับแทน
    try {
      cancelPRUnlocked({ authToken: payload.authToken, pr_id: resubmitOf, reason: 'แก้ไขแล้วส่งใหม่เป็น ' + prId });
    } catch (resubmitErr) {
      resubmitWarning = 'ส่ง PR ใหม่แล้ว แต่ปิดใบเดิม ' + resubmitOf + ' ไม่สำเร็จ: ' + (resubmitErr && resubmitErr.message ? resubmitErr.message : resubmitErr);
      Logger.log('createPR resubmit warning: ' + resubmitWarning);
    }
  }
  // PR ที่ทำจาก "ขอซื้ออะไหล่" — ผูกคำขอต้นทางกับ PR ใบนี้ (สถานะ "แปลงเป็น PR แล้ว" + เลข PR)
  // คำขอจะได้ไม่ค้างเป็น "อนุมัติแล้ว" ให้ดึงไปทำ PR ซ้ำ · PR ถูกบันทึกแล้ว ห้าม throw (กดซ้ำ = PR เบิ้ล)
  var sourceRequestIds = parseOrderRequestIdList(payload.source_request_ids);
  if (sourceRequestIds.length) {
    try {
      markOrderRequestsConvertedToPr(payload.authToken, sourceRequestIds, prId, 'แปลงเป็น ' + prId);
    } catch (reqErr) {
      var reqWarn = 'ส่ง PR แล้ว แต่อัปเดตสถานะคำขอซื้อไม่สำเร็จ: ' + (reqErr && reqErr.message ? reqErr.message : reqErr);
      Logger.log('createPR source request warning: ' + reqWarn);
      resubmitWarning = resubmitWarning ? resubmitWarning + ' · ' + reqWarn : reqWarn;
    }
  }
  return { status: 'success', pr_id: prId, pr_status: 'PENDING', item_count: lines.length, total_amount: totalAmount, resubmit_of: resubmitOf, warning: resubmitWarning, linked_request_count: sourceRequestIds.length };
}

// ดึง PR ใบเดียว (header + lines) สำหรับหน้าตรวจ+แก้ยอด
function getPRForApproval(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'view');
  var prId = String(payload.pr_id || '').trim();
  if (!prId) throw new Error('ต้องระบุ pr_id');

  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) throw new Error('ไม่พบ PR: ' + prId);
  var header = prHeaderRowToCard(hIdx, hData[hRow]);
  if (!prUserCanAccessLine(user, header.line)) throw new Error('ไม่มีสิทธิ์ดู PR ของไลน์นี้');
  // อ่านตรงจาก row แทนที่จะใส่ใน prHeaderRowToCard() ตรงๆ — ฟังก์ชันนั้นถูก listPrCardsForUser()
  // ใช้ทำ Inbox list/badge ที่ polling บ่อย ถ้าใส่ HTML สแนปช็อตติดไปด้วยทุกใบจะทำ response บวมเปล่าๆ
  header.budget_snapshot_html = hIdx.budget_snapshot_html !== undefined ? prStr(hData[hRow][hIdx.budget_snapshot_html]) : '';
  header.attachments = hIdx.attachments_json !== undefined ? parsePrAttachmentsInput(hData[hRow][hIdx.attachments_json]) : [];
  // ชื่อจริง (display_name) ของผู้ขอ/ผู้อนุมัติ ไว้แสดงในช่องลายเซ็นตอนปริ้น — ไม่ตั้งไว้ใช้ username เดิม
  var nameByUsername = {};
  getAllUsers().forEach(function(u) { if (u.displayName) nameByUsername[u.username] = u.displayName; });
  header.created_by_name = nameByUsername[header.created_by] || header.created_by;
  header.approved_by_name = nameByUsername[header.approved_by] || header.approved_by;
  header.created_at = normalizeLogTimestamp(hData[hRow][hIdx.created_at]);
  header.approved_at = normalizeLogTimestamp(hData[hRow][hIdx.approved_at]);

  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var lines = [];
  for (var i = 1; i < lData.length; i += 1) {
    if (String(lData[i][lIdx.pr_id]) !== prId) continue;
    var r = lData[i];
    lines.push({
      line_no: Number(r[lIdx.line_no] || 0),
      part_no: prStr(r[lIdx.part_no]),
      part_name: prStr(r[lIdx.part_name]),
      model: prStr(r[lIdx.model]),
      brand: prStr(r[lIdx.brand]),
      category: prStr(r[lIdx.category]),
      unit: prStr(r[lIdx.unit]),
      qty_requested: Number(r[lIdx.qty_requested] || 0),
      qty_approved: Number(r[lIdx.qty_approved] || 0),
      unit_price: Number(r[lIdx.unit_price] || 0),
      remark: prStr(r[lIdx.remark]),
      image_url: lIdx.image_url !== undefined ? prStr(r[lIdx.image_url]) : ''
    });
  }
  lines.sort(function(a, b) { return a.line_no - b.line_no; });
  return { status: 'success', header: header, lines: lines };
}

// รายชื่อผู้มีสิทธิ์อนุมัติ PR ของไลน์ที่ระบุ — โชว์ใต้ปุ่มส่งอนุมัติในหน้า PR builder
// ให้คนส่งรู้ว่าใบนี้จะเข้า Inbox ของใครบ้าง จะได้ตามถูกคน (ระบบไม่มี notification ช่องทางอื่น)
function getPrApprovers(payload) {
  requirePermission({ authToken: payload.authToken }, 'pr_create');
  var line = String(payload.line || '').trim();
  var approvers = getAllUsers().filter(function(u) {
    return u.isActive && u.permissions && u.permissions.pr_approve && prUserCanAccessLine(u, line);
  }).map(function(u) {
    return {
      username: u.username,
      role: u.role,
      // ไลน์ว่าง หรือมี pr_view_all = เห็นทุกไลน์
      line: (u.permissions.pr_view_all || !u.line) ? '' : u.line
    };
  });
  return { status: 'success', line: line, approvers: approvers };
}

// อนุมัติ PR — เขียน status + qty_approved ทุกบรรทัด + audit เป็น operation เดียว (atomic)
function approvePR(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return approvePRUnlocked(payload); } finally { lock.releaseLock(); }
}
function approvePRUnlocked(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'pr_approve');
  var prId = String(payload.pr_id || '').trim();
  if (!prId) throw new Error('ต้องระบุ pr_id');

  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) throw new Error('ไม่พบ PR: ' + prId);
  var prLine = prStr(hData[hRow][hIdx.line]);
  if (!prUserCanAccessLine(user, prLine)) throw new Error('ไม่มีสิทธิ์อนุมัติ PR ของไลน์นี้');

  // กันกดอนุมัติซ้ำ / กันสถานะไม่ใช่ PENDING
  var curStatus = prStr(hData[hRow][hIdx.status]);
  if (curStatus !== 'PENDING') {
    throw new Error('PR นี้ไม่อยู่สถานะรออนุมัติ (สถานะปัจจุบัน: ' + curStatus + ') — อาจถูกดำเนินการไปแล้ว');
  }

  // map ยอดที่หัวหน้าปรับ: { line_no: qty_approved }
  var edits = {};
  parsePrLinesInput(payload.lines_json || payload.lines).forEach(function(ln) {
    if (ln && ln.line_no !== undefined) edits[String(ln.line_no)] = ln.qty_approved;
  });

  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var tracked = prIsTracked(hIdx, hData[hRow]);
  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var totalAmount = 0;
  var itemCount = 0;
  for (var i = 1; i < lData.length; i += 1) {
    if (String(lData[i][lIdx.pr_id]) !== prId) continue;
    itemCount += 1;
    var lineNo = String(lData[i][lIdx.line_no]);
    var oldApproved = Number(lData[i][lIdx.qty_approved] || 0);
    var newApproved = oldApproved;
    if (edits.hasOwnProperty(lineNo)) {
      newApproved = Number(edits[lineNo]);
      if (!isFinite(newApproved) || newApproved < 0) throw new Error('qty_approved ต้องเป็นตัวเลข >= 0 (บรรทัด ' + lineNo + ')');
    }
    // เขียนเฉพาะ qty_approved — ไม่แตะ qty_requested เด็ดขาด
    linesSheet.getRange(i + 1, lIdx.qty_approved + 1).setValue(newApproved);
    if (newApproved !== oldApproved) {
      appendPrAudit(prId, 'EDIT_QTY', user.username, prLine, oldApproved, newApproved, 'line ' + lineNo);
    }
    var price = Number(lData[i][lIdx.unit_price] || 0) || 0;
    totalAmount += newApproved * price;

    // ใบระบบใหม่: เปิดบรรทัดรอรับของ (ยอดอนุมัติ 0 = ไม่ต้องรอ) และไม่เขียน Purchase History อีกแล้ว
    // — ค่าใช้จ่ายนับจากใบรับของ (GRLog) แทน ส่วน Purchase History เก็บไว้เป็นประวัติเดิม
    if (tracked) {
      linesSheet.getRange(i + 1, lIdx.line_status + 1).setValue(newApproved > 0 ? 'OPEN' : 'CANCELLED');
    }
    // บันทึก Purchase History ด้วยยอด qty_approved (ย้ายจากตอนปริ้นมาที่ตอนอนุมัติ) — เฉพาะใบระบบเก่า
    if (newApproved > 0 && !tracked) {
      try {
        upsertPurchaseHistoryRecord({
          request_id: prId + '-L' + lineNo, history_id: 'PH-' + prId + '-L' + lineNo, source: 'PR Report',
          date: new Date(), line: prLine, part_id: prStr(lData[i][lIdx.part_no]), part_name: prStr(lData[i][lIdx.part_name]),
          brand: prStr(lData[i][lIdx.brand]), model: prStr(lData[i][lIdx.model]), qty_ordered: newApproved,
          unit: prStr(lData[i][lIdx.unit]), unit_price: price, currency: 'THB', status: 'PR Created',
          requested_by: prStr(hData[hRow][hIdx.created_by]), updated_by: user.username, remark: prStr(lData[i][lIdx.remark])
        });
      } catch (historyErr) {
        Logger.log('approvePR PurchaseHistory warning [' + prId + '/L' + lineNo + ']: ' + (historyErr && historyErr.message ? historyErr.message : historyErr));
      }
    }
  }

  headerSheet.getRange(hRow + 1, hIdx.status + 1).setValue('APPROVED');
  headerSheet.getRange(hRow + 1, hIdx.approved_by + 1).setValue(user.username);
  headerSheet.getRange(hRow + 1, hIdx.approved_at + 1).setValue(now);
  headerSheet.getRange(hRow + 1, hIdx.item_count + 1).setValue(itemCount);
  headerSheet.getRange(hRow + 1, hIdx.total_amount + 1).setValue(totalAmount);
  headerSheet.getRange(hRow + 1, hIdx.updated_at + 1).setValue(now);
  appendPrAudit(prId, 'APPROVE', user.username, prLine, '', '', itemCount + ' รายการ');

  return { status: 'success', pr_id: prId, pr_status: 'APPROVED', item_count: itemCount, total_amount: totalAmount };
}

// ตีกลับ PR พร้อมเหตุผล -> REJECTED (คนสั่งไปแก้เอง)
function rejectPR(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return rejectPRUnlocked(payload); } finally { lock.releaseLock(); }
}
function rejectPRUnlocked(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'pr_approve');
  var prId = String(payload.pr_id || '').trim();
  if (!prId) throw new Error('ต้องระบุ pr_id');
  var reason = String(payload.reject_reason || payload.reason || '').trim();
  if (!reason) throw new Error('กรุณากรอกเหตุผลการตีกลับ');

  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) throw new Error('ไม่พบ PR: ' + prId);
  var prLine = prStr(hData[hRow][hIdx.line]);
  if (!prUserCanAccessLine(user, prLine)) throw new Error('ไม่มีสิทธิ์ตีกลับ PR ของไลน์นี้');
  var curStatus = prStr(hData[hRow][hIdx.status]);
  if (curStatus !== 'PENDING') {
    throw new Error('PR นี้ไม่อยู่สถานะรออนุมัติ (สถานะปัจจุบัน: ' + curStatus + ')');
  }

  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  headerSheet.getRange(hRow + 1, hIdx.status + 1).setValue('REJECTED');
  headerSheet.getRange(hRow + 1, hIdx.reject_reason + 1).setValue(reason);
  headerSheet.getRange(hRow + 1, hIdx.updated_at + 1).setValue(now);
  appendPrAudit(prId, 'REJECT', user.username, prLine, '', '', reason);
  return { status: 'success', pr_id: prId, pr_status: 'REJECTED' };
}

// endpoint เบา ให้ปุ่มปริ้นเช็คสถานะสดก่อนเปิดหน้าปริ้น (กันเคสสถานะถูกแก้กลับ)
function getPRStatus(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var prId = String(payload.pr_id || '').trim();
  if (!prId) throw new Error('ต้องระบุ pr_id');
  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) return { status: 'success', found: false, pr_id: prId, pr_status: '' };
  return { status: 'success', found: true, pr_id: prId, pr_status: prStr(hData[hRow][hIdx.status]) };
}

// Inbox rollup — คืน count ต่อ tab + การ์ด PR (filter ตาม role/line)
// tab อื่นเป็น placeholder (count 0) ค่อยเติมทีหลังตามขอบเขตงาน
function getInbox(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'view');
  var canViewPr = !!(user.permissions && (user.permissions.pr_view_all || user.permissions.pr_view_own || user.permissions.pr_approve));
  var prPending = canViewPr ? listPrCardsForUser(user, ['PENDING']) : [];
  var prApproved = canViewPr ? listPrCardsForUser(user, ['APPROVED']) : [];
  // ถูกตีกลับ = งานของคนส่ง (ต้องแก้แล้วส่งใหม่ หรือยกเลิก) จึงโชว์เฉพาะใบที่ตัวเองสร้าง
  var prRejected = canViewPr ? listPrCardsForUser(user, ['REJECTED']).filter(function(c) { return c.created_by === user.username; }) : [];
  var anomalies = [];
  try {
    anomalies = getIssueAnomalies({ authToken: payload.authToken }).anomalies || [];
  } catch (anomalyErr) {
    Logger.log('getInbox anomaly warning: ' + (anomalyErr && anomalyErr.message ? anomalyErr.message : anomalyErr));
  }
  // แจ้งเตือนการ Bypass งบ Spare part — เห็นเฉพาะ role ระดับสูง (ดู PR ได้ทุกไลน์)
  // เป็นข้อมูล informational ให้ผู้บริหารรู้ว่ามี PR ที่เปิดทั้งที่เกินงบ
  var canSeeBypass = !!(user.permissions && (user.permissions.pr_view_all || user.permissions.manage_users));
  var budgetBypasses = [];
  if (canSeeBypass) {
    try { budgetBypasses = listBudgetBypasses(30); } catch (bpErr) {
      Logger.log('getInbox bypass warning: ' + (bpErr && bpErr.message ? bpErr.message : bpErr));
    }
  }
  // สต็อกต่ำกว่า Min — scan ชุดเดียวกับ Auto-PR พร้อมธงว่ารายการอยู่ใน PR ค้างอนุมัติแล้วหรือยัง
  // เรียงตามความหนัก (สัดส่วน stock/min น้อยสุดก่อน — ของหมดขึ้นบนสุด)
  var belowMin = [];
  try {
    var pendingPartKeys = listPendingPrPartKeys();
    belowMin = readAllStockItemsLean().filter(function(it) {
      return it.min > 0 && it.stock < it.min;
    }).map(function(it) {
      return {
        sheet: it.sheet, no: it.no, name: it.name, model: it.model, unit: it.unit,
        stock: it.stock, min: it.min,
        in_pending_pr: !!pendingPartKeys[partKeyOf(it.name, it.model)]
      };
    }).sort(function(a, b) { return (a.stock / a.min) - (b.stock / b.min); }).slice(0, 200);
  } catch (bmErr) {
    Logger.log('getInbox belowMin warning: ' + (bmErr && bmErr.message ? bmErr.message : bmErr));
  }

  // ของเข้ารอตรวจรับ — Purchase History ที่สั่งแล้วแต่ยังรับไม่ครบ (Ordered / Partial Received)
  var qcIncoming = [];
  try {
    if (isPrGrSystemEnabled()) {
      // ระบบ PR → GR เปิดแล้ว: ของรอเข้า = บรรทัด PR ที่ยังค้างรับ (เริ่มนับจากศูนย์ ไม่รวม Purchase History เดิม)
      // map เป็นรูปเดียวกับของเดิม หน้า Inbox จึงแสดงได้ทันทีโดยไม่ต้องแก้การ์ด
      qcIncoming = listOpenPrLines({}).map(function(ln) {
        return {
          history_id: ln.pr_id + '-L' + ln.line_no, request_id: ln.pr_id, line: ln.pr_line,
          part_name: ln.part_name, brand: ln.brand, model: ln.model,
          qty_ordered: ln.qty_approved, received_qty: ln.qty_received, unit: ln.unit,
          status: ln.qty_received > 0 ? 'Partial Received' : 'Ordered',
          ordered_date: ln.ordered_at || ln.approved_at, requested_date: ln.created_at,
          pr_id: ln.pr_id, line_no: ln.line_no, qty_outstanding: ln.qty_outstanding, days_waiting: ln.days_waiting
        };
      }).slice(0, 200);
    } else {
      var phValues = getPurchaseHistorySheet().getDataRange().getValues();
      for (var qi = 1; qi < phValues.length; qi += 1) {
        var ph = purchaseHistoryRowToObject(phValues[qi]);
        if (!ph.history_id || ph.deleted || ph.qty_ordered <= 0) continue;
        if (['Ordered', 'Partial Received'].indexOf(ph.status) === -1) continue;
        qcIncoming.push({
          history_id: ph.history_id, request_id: ph.request_id, line: ph.line,
          part_name: ph.part_name, brand: ph.brand, model: ph.model,
          qty_ordered: ph.qty_ordered, received_qty: ph.received_qty, unit: ph.unit,
          status: ph.status, ordered_date: ph.ordered_date, requested_date: ph.date
        });
      }
      qcIncoming.sort(function(a, b) { return String(b.ordered_date || b.requested_date || '').localeCompare(String(a.ordered_date || a.requested_date || '')); });
      qcIncoming = qcIncoming.slice(0, 200);
    }
  } catch (qcErr) {
    Logger.log('getInbox qcIncoming warning: ' + (qcErr && qcErr.message ? qcErr.message : qcErr));
  }

  var tabs = {
    pr_pending: prPending.length,
    pr_rejected: prRejected.length,
    issue_anomaly: anomalies.length,
    budget_bypass: budgetBypasses.length,
    stock_below_min: belowMin.length,
    qc_incoming: qcIncoming.length
  };
  // badge นับเฉพาะงานที่ต้องจัดการ (PR รอ/เบิกผิดปกติ/Bypass) — สองแท็บหลังเป็นสถานะคงค้าง
  // ถ้านับรวมตัวเลขจะค้างสูงตลอดจนคนเลิกสนใจ badge
  var total = tabs.pr_pending + tabs.pr_rejected + tabs.issue_anomaly + tabs.budget_bypass;
  return {
    status: 'success',
    role: user.role,
    line: String(user.line || ''),
    can_approve: !!(user.permissions && user.permissions.pr_approve),
    total: total,
    tabs: tabs,
    can_see_bypass: canSeeBypass,
    pr_pending: prPending,
    pr_approved: prApproved,
    pr_rejected: prRejected,
    anomalies: anomalies,
    budget_bypasses: budgetBypasses,
    below_min: belowMin,
    qc_incoming: qcIncoming
  };
}

// อ่านรายการ Bypass งบจาก PRAudit (action = BUDGET_BYPASS) ย้อนหลัง N วัน ใหม่สุดก่อน
// แจ้งเตือน Bypass งบในกล่อง Inbox — แสดงเฉพาะ PR ที่ยัง "รออนุมัติ" อยู่
// เดิมแสดงทุกครั้งที่ Bypass ใน 30 วัน แม้ PR ถูกอนุมัติ/ตีกลับ/ยกเลิกไปแล้ว → ค้างใน Inbox ปิดไม่ได้
// (และ timestamp ในชีตเป็น Date — แปลงด้วย replace(' ', 'T') ได้ NaN เลยไม่เคยตัด 30 วันจริง)
function listBudgetBypasses(days) {
  var sheet = getPrAuditSheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var idx = prIndexMap(data[0]);
  var statusByPr = {};
  var hData = getPrHeaderSheet().getDataRange().getValues();
  if (hData.length > 1) {
    var hIdx = prIndexMap(hData[0]);
    for (var h = 1; h < hData.length; h += 1) {
      statusByPr[prStr(hData[h][hIdx.pr_id])] = String(hData[h][hIdx.status] || '').toUpperCase();
    }
  }
  var rows = data.slice(1).map(function(row) {
    var tsVal = row[idx.timestamp];
    var isDate = Object.prototype.toString.call(tsVal) === '[object Date]';
    return {
      action: String(row[idx.action] || ''),
      timestamp: isDate ? Utilities.formatDate(tsVal, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss') : prStr(tsVal),
      ts_ms: isDate ? tsVal.getTime() : NaN,
      pr_id: prStr(row[idx.pr_id]),
      actor: prStr(row[idx.actor]),
      line: prStr(row[idx.line]),
      detail: prStr(row[idx.detail])
    };
  });
  return filterOpenBudgetBypasses(rows, statusByPr, Date.now() - (days || 30) * 86400000);
}

// แยกออกมาให้ทดสอบได้ — เก็บเฉพาะ BUDGET_BYPASS ของ PR ที่ยัง PENDING, ภายในช่วงเวลา, ใบละรายการเดียว (ล่าสุด)
function filterOpenBudgetBypasses(rows, statusByPr, cutoffMs) {
  var byPr = {};
  (rows || []).forEach(function(r) {
    if (r.action !== 'BUDGET_BYPASS') return;
    if (statusByPr[r.pr_id] !== 'PENDING') return;
    var ts = !isNaN(r.ts_ms) ? r.ts_ms : new Date(String(r.timestamp || '').replace(' ', 'T') + '+07:00').getTime();
    if (!isNaN(ts) && ts < cutoffMs) return;
    var prev = byPr[r.pr_id];
    if (!prev || String(r.timestamp) > String(prev.timestamp)) {
      byPr[r.pr_id] = { timestamp: r.timestamp, pr_id: r.pr_id, actor: r.actor, line: r.line, detail: r.detail };
    }
  });
  var out = Object.keys(byPr).map(function(k) { return byPr[k]; });
  out.sort(function(a, b) { return String(b.timestamp).localeCompare(String(a.timestamp)); });
  return out;
}

// ยอด PR ที่ยัง "รออนุมัติ" (PENDING) ต่อไลน์ต่อเดือน (เดือนจาก created_at) —
// ใช้บวกเข้า "ใช้ไปแล้ว" ในการคุมงบ กันเปิด PR เล็กๆ หลายใบที่รวมกันเกินงบ
function getPendingPrUsage(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var sheet = getPrHeaderSheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return { status: 'success', pending: [] };
  var hIdx = prIndexMap(data[0]);
  var out = [];
  for (var i = 1; i < data.length; i += 1) {
    var row = data[i];
    if (String(row[hIdx.status]) !== 'PENDING') continue;
    var createdAt = String(row[hIdx.created_at] || '');
    var month = createdAt.slice(0, 7); // yyyy-MM
    out.push({
      pr_id: prStr(row[hIdx.pr_id]),
      line: prStr(row[hIdx.line]),
      month: month,
      amount: Number(row[hIdx.total_amount] || 0)
    });
  }
  return { status: 'success', pending: out };
}

// =============================
// 📦 ระบบ PR → สั่งซื้อ → รับของ (GR) แบบสากล
// PR ที่อนุมัติแล้วถูกติดตามทีละบรรทัด (qty_approved / qty_received / ค้างรับ)
// ตอนรับเข้าต้องเลือก PR + บรรทัดที่รับ — ไม่เดาจับคู่จากชื่อ/รุ่นแบบ Purchase History เดิมแล้ว
// ทุกครั้งที่รับเข้าบันทึกเป็นแถวใน GRLog (เลข GR) ผูกกับแถว Log สต็อกด้วย log_ref
//
// เปิดใช้ด้วยปุ่ม "เริ่มระบบ PR ใหม่" (startPrGrSystem) ซึ่งเก็บวันเวลาเริ่มไว้ใน Script Properties
// ก่อนกดปุ่ม ระบบทำงานแบบเดิมทุกอย่าง (รับเข้าแล้วไปตัดยอด Purchase History) — deploy ได้ปลอดภัย
// หลังกดปุ่ม: PR ที่สร้างใหม่ถูกติดตาม (gr_tracked = Y) ส่วน PR / Purchase History เดิมยังอยู่ครบ
// ดูย้อนหลังได้เหมือนเดิม แต่ไม่ถูกนับเป็น "รอของเข้า" แล้ว (เริ่มนับจากศูนย์)
// =============================
var PR_GR_CUTOVER_PROP = 'PR_GR_CUTOVER_AT';
// สถานะที่ยังรับของเข้าได้ — อนุมัติแล้วรับได้เลย ไม่บังคับต้องกด "สั่งซื้อแล้ว" ก่อน
var PR_RECEIVABLE_STATUSES = ['APPROVED', 'ORDERED', 'PARTIAL'];

function getGrLogSheet() { return getPrSheetWithHeaders(SPARE_APP_CONFIG.grLogSheetName, GR_LOG_HEADERS); }

function getPrGrCutoverAt() {
  try {
    return String(PropertiesService.getScriptProperties().getProperty(PR_GR_CUTOVER_PROP) || '').trim();
  } catch (err) {
    return '';
  }
}
function isPrGrSystemEnabled() { return !!getPrGrCutoverAt(); }

function prNowText() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'); }

function getPrGrSystemStatus(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var cutoverAt = getPrGrCutoverAt();
  return { status: 'success', enabled: !!cutoverAt, cutover_at: cutoverAt };
}

// เริ่มระบบ PR ใหม่ — Admin กดครั้งเดียว ไม่ลบ/ไม่ย้ายข้อมูลเก่า แค่จดวันเริ่มไว้
function startPrGrSystem(payload) {
  var user = requireAdminUser({ authToken: payload.authToken });
  var existing = getPrGrCutoverAt();
  if (existing) return { status: 'success', enabled: true, cutover_at: existing, already_started: true };
  var now = prNowText();
  PropertiesService.getScriptProperties().setProperty(PR_GR_CUTOVER_PROP, now);
  getGrLogSheet();
  appendPrAudit('', 'SYSTEM_START', user.username, '', '', '', 'เริ่มระบบ PR → GR ใหม่ ' + now);
  return { status: 'success', enabled: true, cutover_at: now, already_started: false };
}

// เลข PR แบบรันต่อเนื่อง: PR-yyMM-001 (นับใหม่ทุกเดือน) — อ่านเลขสูงสุดของเดือนนั้นจากชีทแล้ว +1
// นับเลขที่อยู่ในชีท PRLines ด้วย (lData/lIdx ไม่ส่งมา = อ่านเอง) — ถ้าหัวใบถูกลบไปแต่บรรทัดยังค้าง
// จะได้ไม่ออกเลขซ้ำจนบรรทัดเก่ากับใหม่ปนกัน
function generatePrRunningId(hData, hIdx, date, lData, lIdx) {
  var prefix = 'PR-' + Utilities.formatDate(date || new Date(), 'Asia/Bangkok', 'yyMM') + '-';
  var maxSeq = 0;
  function consider(raw) {
    var id = String(raw || '').trim();
    if (id.indexOf(prefix) !== 0) return;
    var seq = Number(id.substring(prefix.length));
    if (isFinite(seq) && seq > maxSeq) maxSeq = seq;
  }
  for (var i = 1; i < hData.length; i += 1) consider(hData[i][hIdx.pr_id]);
  if (!lData) {
    try {
      lData = getPrLinesSheet().getDataRange().getValues();
      lIdx = prIndexMap(lData[0] || []);
    } catch (err) { lData = null; }
  }
  if (lData && lIdx && lIdx.pr_id !== undefined) {
    for (var j = 1; j < lData.length; j += 1) consider(lData[j][lIdx.pr_id]);
  }
  return prefix + ('00' + (maxSeq + 1)).slice(-3);
}

function prLineIsClosed(lineStatus) {
  var s = String(lineStatus || '').toUpperCase();
  return s === 'CLOSED' || s === 'CANCELLED';
}

// ยอดค้างรับของบรรทัด — บรรทัดที่ปิดยอดแล้ว/ยกเลิกถือว่าไม่ค้าง, รับเกินไม่ติดลบ
function prLineOutstanding(qtyApproved, qtyReceived, lineStatus) {
  if (prLineIsClosed(lineStatus)) return 0;
  return Math.max(Number(qtyApproved || 0) - Number(qtyReceived || 0), 0);
}

function prLineStatusFromQty(qtyApproved, qtyReceived, lineStatus) {
  if (prLineIsClosed(lineStatus)) return String(lineStatus).toUpperCase();
  var approved = Number(qtyApproved || 0), received = Number(qtyReceived || 0);
  if (received <= 0) return approved > 0 ? 'OPEN' : 'RECEIVED';
  return received >= approved ? 'RECEIVED' : 'PARTIAL';
}

// สถานะใบ PR คำนวณจากทุกบรรทัด: lines = [{ qty_approved, qty_received, line_status }]
// สถานะก่อนอนุมัติ / ยกเลิก ไม่ถูกเปลี่ยนจากยอดรับ
// wasOrdered = ใบนี้เคยกด "สั่งซื้อแล้ว" — ใช้ตอนยอดรับถูกคืนจนเป็นศูนย์ ให้ถอยกลับสถานะที่ถูก
function computePrHeaderStatus(curStatus, lines, wasOrdered) {
  var cur = String(curStatus || '').toUpperCase();
  if (['APPROVED', 'ORDERED', 'PARTIAL', 'RECEIVED', 'CLOSED'].indexOf(cur) === -1) return cur;
  var anyActivity = false, allDone = true, anyShortClosed = false;
  (lines || []).forEach(function(ln) {
    var approved = Number(ln.qty_approved || 0), received = Number(ln.qty_received || 0);
    var closed = prLineIsClosed(ln.line_status);
    if (received > 0 || closed) anyActivity = true;
    if (closed && received < approved) anyShortClosed = true;
    if (!closed && received < approved) allDone = false;
  });
  if (!lines || !lines.length) return cur;
  if (allDone && anyActivity) return anyShortClosed ? 'CLOSED' : 'RECEIVED';
  if (anyActivity) return 'PARTIAL';
  if (cur === 'PARTIAL' || cur === 'RECEIVED' || cur === 'CLOSED') return wasOrdered ? 'ORDERED' : 'APPROVED';
  return cur;
}

function prIsTracked(hIdx, row) {
  return hIdx.gr_tracked !== undefined && String(row[hIdx.gr_tracked] || '').toUpperCase() === 'Y';
}

function prLineRowToObject(lIdx, r) {
  var approved = Number(r[lIdx.qty_approved] || 0);
  var received = lIdx.qty_received !== undefined ? Number(r[lIdx.qty_received] || 0) : 0;
  var lineStatus = lIdx.line_status !== undefined ? prStr(r[lIdx.line_status]) : '';
  return {
    pr_id: prStr(r[lIdx.pr_id]),
    line_no: Number(r[lIdx.line_no] || 0),
    part_no: prStr(r[lIdx.part_no]),
    part_name: prStr(r[lIdx.part_name]),
    model: prStr(r[lIdx.model]),
    brand: prStr(r[lIdx.brand]),
    category: prStr(r[lIdx.category]),
    unit: prStr(r[lIdx.unit]),
    qty_requested: Number(r[lIdx.qty_requested] || 0),
    qty_approved: approved,
    qty_received: received,
    qty_outstanding: prLineOutstanding(approved, received, lineStatus),
    line_status: lineStatus || prLineStatusFromQty(approved, received, ''),
    close_reason: lIdx.close_reason !== undefined ? prStr(r[lIdx.close_reason]) : '',
    unit_price: Number(r[lIdx.unit_price] || 0),
    remark: prStr(r[lIdx.remark]),
    image_url: lIdx.image_url !== undefined ? prStr(r[lIdx.image_url]) : ''
  };
}

// อัปเดตสถานะใบจากบรรทัดทั้งหมดในชีท (หลังรับของ/ปิดยอด) — คืนสถานะใหม่
function refreshPrHeaderStatus(headerSheet, hData, hIdx, hRow, lData, lIdx, actor) {
  var prId = prStr(hData[hRow][hIdx.pr_id]);
  var lines = [];
  for (var i = 1; i < lData.length; i += 1) {
    if (String(lData[i][lIdx.pr_id]) === prId) lines.push(prLineRowToObject(lIdx, lData[i]));
  }
  var cur = prStr(hData[hRow][hIdx.status]);
  var wasOrdered = hIdx.ordered_at !== undefined && !!prStr(hData[hRow][hIdx.ordered_at]);
  var next = computePrHeaderStatus(cur, lines, wasOrdered);
  var now = prNowText();
  if (next !== cur) {
    headerSheet.getRange(hRow + 1, hIdx.status + 1).setValue(next);
    hData[hRow][hIdx.status] = next;
    if ((next === 'RECEIVED' || next === 'CLOSED') && hIdx.closed_at !== undefined) {
      headerSheet.getRange(hRow + 1, hIdx.closed_at + 1).setValue(now);
    }
    appendPrAudit(prId, 'STATUS_' + next, actor || '', prStr(hData[hRow][hIdx.line]), '', '', cur + ' → ' + next);
  }
  headerSheet.getRange(hRow + 1, hIdx.updated_at + 1).setValue(now);
  return next;
}

// ชีท PRLines อาจมีแถวซ้ำ pr_id+line_no (เช่น เคยลบหัวใบในชีทด้วยมือแล้วเลข PR ถูกใช้ซ้ำ)
// ต้องเลือกแถวที่ยังไม่ปิดยอดก่อน ให้ตรงกับที่ listOpenPrLines โชว์ในช่อง "รับตาม PR"
// ไม่งั้นเลือกบรรทัดที่ค้างรับอยู่แล้วกดบันทึก จะไปเจอแถวเก่าที่ปิดยอดแล้วจนรับของไม่ได้
function findPrLineRow(lData, lIdx, prId, lineNo) {
  var first = -1;
  for (var i = 1; i < lData.length; i += 1) {
    if (prStr(lData[i][lIdx.pr_id]) !== prStr(prId) || Number(lData[i][lIdx.line_no]) !== Number(lineNo)) continue;
    var status = lIdx.line_status !== undefined ? lData[i][lIdx.line_status] : '';
    if (!prLineIsClosed(status)) return i;
    if (first === -1) first = i;
  }
  return first;
}

// อะไหล่ที่รับเข้าต้องเป็นตัวเดียวกับบรรทัดใน PR — เทียบรุ่น (ถ้ามีทั้งสองฝั่ง) ไม่งั้นเทียบชื่อ
// (รวมรุ่น/ชื่อใหม่ที่ถูกแก้ใน Master หลังเปิด PR — ดู attachPrLineAliases)
function prLineMatchesReceivedPart(lineObj, payload) {
  if (prPartIdentityMatches(lineObj, payload)) return true;
  return (lineObj.aliases || []).some(function(a) { return prPartIdentityMatches(a, payload); });
}

function prPartIdentityMatches(lineObj, payload) {
  var lineModelOk = isMeaningfulPurchaseHistoryModel(lineObj.model);
  var payModelOk = isMeaningfulPurchaseHistoryModel(payload.model);
  if (lineModelOk && payModelOk) {
    return normalizePurchaseHistoryModel(lineObj.model) === normalizePurchaseHistoryModel(payload.model);
  }
  return normalizePurchaseHistoryName(lineObj.part_name) === normalizePurchaseHistoryName(payload.partName);
}

// รายการ "เปลี่ยนชื่อ/รุ่น" ทั้งหมดจากทะเบียน ItemAudit เรียงเก่า → ใหม่
// บรรทัด PR จดรุ่นไว้ ณ วันที่เปิดใบ พอแก้ Part No. ใน Master ทีหลังจะหากันไม่เจอ (ป้ายกำลังสั่งหาย/รับของไม่ได้/Auto-PR สั่งซ้ำ)
function listItemRenames() {
  try {
    var values = getItemAuditSheet().getDataRange().getValues();
    var out = [];
    for (var i = 1; i < values.length; i += 1) {
      var a = itemAuditRowToObject(values[i]);
      if (a.action !== 'UPDATE' && a.action !== 'STOCK_EDIT') continue;
      var o = a.old_values, n = a.new_values;
      if (n.model === undefined && n.name === undefined) continue;
      out.push({
        at: normalizeLogTimestamp(values[i][0]), no: a.no.trim(),
        from: { part_name: prStr(o.name !== undefined ? o.name : a.part_name), model: prStr(o.model !== undefined ? o.model : a.model) },
        to: { part_name: prStr(n.name !== undefined ? n.name : a.part_name), model: prStr(n.model !== undefined ? n.model : a.model) }
      });
    }
    return out;
  } catch (err) {
    Logger.log('listItemRenames warning: ' + (err && err.message ? err.message : err));
    return [];
  }
}

// เติม lineObj.aliases = ชื่อ/รุ่นปัจจุบันของอะไหล่ในบรรทัดนี้ — ไม่แก้ข้อความเดิมในใบ PR (เป็นเอกสารที่อนุมัติแล้ว)
// นับเฉพาะการแก้หลังเปิด PR และต้องเป็น NO เดียวกัน (ถ้ามีเลขทั้งสองฝั่ง) กันไปผูกกับอะไหล่คนละตัว
function attachPrLineAliases(lineObj, prCreatedAt, renames) {
  var aliases = [];
  var lineNo = prStr(lineObj.part_no).trim();
  (renames || []).forEach(function(r) {
    if (prCreatedAt && r.at < prCreatedAt) return;
    if (lineNo && r.no && lineNo !== r.no) return;
    var from = { partName: r.from.part_name, model: r.from.model };
    var kept = aliases.filter(function(a) { return !prPartIdentityMatches(a, from); });
    // แก้หลายรอบ A → B → C: B เป็นแค่ค่าคั่นกลาง เหลือแค่ C
    if (kept.length === aliases.length && !prPartIdentityMatches(lineObj, from)) return;
    aliases = kept;
    if (!prPartIdentityMatches(lineObj, { partName: r.to.part_name, model: r.to.model })) aliases.push(r.to);
  });
  lineObj.aliases = aliases;
  return lineObj;
}

// ตรวจก่อนแตะสต็อก (เรียกจาก processTransactionUnlocked) — ถ้าผิดต้องล้มทั้งรายการตั้งแต่ยังไม่เขียนอะไร
// คืน { mode: 'LEGACY' } = ยังไม่เปิดระบบใหม่, 'PR' = รับตาม PR, 'NO_PR' = Admin รับโดยไม่มี PR
function resolvePrReceiptForTransaction(payload) {
  if (!isPrGrSystemEnabled()) return { mode: 'LEGACY' };
  var prId = String(payload.prId || payload.pr_id || '').trim();
  if (!prId) {
    var reason = String(payload.noPrReason || '').trim();
    if (!reason) throw new Error('กรุณาเลือก PR ที่จะรับของเข้า (รับเข้าโดยไม่มี PR ได้เฉพาะ Admin พร้อมระบุเหตุผล)');
    var actor = payload.authToken ? findUserByUsername(getSessionUser({ authToken: payload.authToken }).user.username) : null;
    if (!actor || normalizeRole(actor.role) !== 'admin') throw new Error('รับเข้าโดยไม่มี PR ได้เฉพาะ Admin เท่านั้น');
    return { mode: 'NO_PR', reason: reason };
  }
  var lineNo = Number(payload.prLineNo || payload.pr_line_no);
  if (!lineNo) throw new Error('กรุณาเลือกรายการใน PR ที่จะรับ');

  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) throw new Error('ไม่พบ PR: ' + prId);
  if (!prIsTracked(hIdx, hData[hRow])) throw new Error('PR ' + prId + ' เป็นใบระบบเก่า ไม่ได้ติดตามการรับของ');
  var status = prStr(hData[hRow][hIdx.status]);
  if (PR_RECEIVABLE_STATUSES.indexOf(status) === -1) {
    throw new Error('PR ' + prId + ' ยังรับของไม่ได้ (สถานะ: ' + status + ')');
  }

  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var lRow = findPrLineRow(lData, lIdx, prId, lineNo);
  if (lRow === -1) throw new Error('ไม่พบรายการที่ ' + lineNo + ' ใน PR ' + prId);
  var lineObj = prLineRowToObject(lIdx, lData[lRow]);
  if (prLineIsClosed(lineObj.line_status)) throw new Error('รายการที่ ' + lineNo + ' ใน PR ' + prId + ' ถูกปิดยอดไปแล้ว');
  if (lineObj.qty_outstanding <= 0) throw new Error('รายการที่ ' + lineNo + ' ใน PR ' + prId + ' รับครบแล้ว');
  if (!prLineMatchesReceivedPart(lineObj, payload)) {
    attachPrLineAliases(lineObj, normalizeLogTimestamp(hData[hRow][hIdx.created_at]), listItemRenames());
  }
  if (!prLineMatchesReceivedPart(lineObj, payload)) {
    throw new Error('อะไหล่ที่รับเข้าไม่ตรงกับรายการใน PR (' + lineObj.part_name + (lineObj.model ? ' / ' + lineObj.model : '') + ')');
  }
  return { mode: 'PR', pr_id: prId, line_no: lineNo, line: lineObj, pr_line: prStr(hData[hRow][hIdx.line]) };
}

function buildGrId(grData, grIdx, timestamp) {
  var prefix = 'GR-' + String(timestamp || prNowText()).replace(/[^0-9]/g, '').substring(2, 6) + '-';
  var maxSeq = 0;
  for (var i = 1; i < grData.length; i += 1) {
    var id = String(grData[i][grIdx.gr_id] || '');
    if (id.indexOf(prefix) !== 0) continue;
    var seq = Number(id.substring(prefix.length));
    if (isFinite(seq) && seq > maxSeq) maxSeq = seq;
  }
  return prefix + ('000' + (maxSeq + 1)).slice(-4);
}

function grLogRef(timestamp, partName) { return String(timestamp || '') + '|' + String(partName || '').trim(); }

// บันทึกใบรับของ (หลังเขียนสต็อก+Log แล้ว) — อัปเดตยอดรับในบรรทัด PR + สถานะใบ + audit
function postPrGoodsReceipt(receipt, payload, qty, txnTimestamp, sheetName) {
  var grSheet = getGrLogSheet();
  var grData = grSheet.getDataRange().getValues();
  var grIdx = prIndexMap(grData[0]);
  var grId = buildGrId(grData, grIdx, txnTimestamp);
  var receivedBy = String(payload.by || '');
  var row = new Array(grData[0].length).fill('');
  row[grIdx.gr_id] = grId;
  row[grIdx.received_at] = txnTimestamp;
  row[grIdx.part_no] = prStr(payload.partNo);
  row[grIdx.part_name] = prStr(payload.partName);
  row[grIdx.model] = prStr(payload.model);
  row[grIdx.brand] = prStr(payload.brand);
  row[grIdx.line] = prStr(payload.process);
  row[grIdx.sheet_name] = prStr(sheetName);
  row[grIdx.qty] = qty;
  row[grIdx.unit] = prStr(payload.unit || 'PCS');
  row[grIdx.received_by] = receivedBy;
  row[grIdx.log_ref] = grLogRef(txnTimestamp, payload.partName);
  row[grIdx.status] = 'POSTED';
  row[grIdx.remark] = prStr(payload.reasonRemark);

  if (receipt.mode === 'NO_PR') {
    // รับโดยไม่มี PR (ของแถม/ของยืม/ของคืนจากซัพ) — เก็บไว้ตรวจสอบ แต่ไม่คิดเป็นค่าใช้จ่าย
    row[grIdx.unit_price] = 0;
    row[grIdx.amount] = 0;
    row[grIdx.no_pr_reason] = receipt.reason;
    grSheet.appendRow(row);
    return { gr_id: grId, mode: 'NO_PR' };
  }

  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, receipt.pr_id);
  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var lRow = findPrLineRow(lData, lIdx, receipt.pr_id, receipt.line_no);
  if (hRow === -1 || lRow === -1) throw new Error('ไม่พบ PR ' + receipt.pr_id + ' ตอนบันทึกรับของ');

  var before = prLineRowToObject(lIdx, lData[lRow]);
  var receivedTotal = before.qty_received + qty;
  // รับเกินที่สั่งได้ — เก็บส่วนเกินไว้ใน over_qty ให้เห็นตอนตรวจย้อนหลัง
  var overQty = Math.max(receivedTotal - before.qty_approved, 0) - Math.max(before.qty_received - before.qty_approved, 0);
  var lineStatus = prLineStatusFromQty(before.qty_approved, receivedTotal, '');
  linesSheet.getRange(lRow + 1, lIdx.qty_received + 1).setValue(receivedTotal);
  linesSheet.getRange(lRow + 1, lIdx.line_status + 1).setValue(lineStatus);
  lData[lRow][lIdx.qty_received] = receivedTotal;
  lData[lRow][lIdx.line_status] = lineStatus;

  row[grIdx.pr_id] = receipt.pr_id;
  row[grIdx.line_no] = receipt.line_no;
  row[grIdx.unit_price] = before.unit_price;
  row[grIdx.amount] = qty * before.unit_price;
  row[grIdx.over_qty] = overQty > 0 ? overQty : 0;
  grSheet.appendRow(row);

  var prLine = prStr(hData[hRow][hIdx.line]);
  appendPrAudit(receipt.pr_id, 'RECEIVE', receivedBy, prLine, before.qty_received, receivedTotal,
    grId + ' · line ' + receipt.line_no + ' · รับ ' + qty + (overQty > 0 ? ' (เกิน ' + overQty + ')' : ''));
  var prStatus = refreshPrHeaderStatus(headerSheet, hData, hIdx, hRow, lData, lIdx, receivedBy);
  return {
    gr_id: grId, mode: 'PR', pr_id: receipt.pr_id, line_no: receipt.line_no,
    qty_received: receivedTotal, qty_approved: before.qty_approved,
    qty_outstanding: prLineOutstanding(before.qty_approved, receivedTotal, ''),
    over_qty: overQty > 0 ? overQty : 0, line_status: lineStatus, pr_status: prStatus
  };
}

// คืนรายการ Log ที่เป็นการรับเข้า → ยกเลิก GR ที่ผูกอยู่ แล้วหักยอดรับในบรรทัด PR กลับ
function reversePrGoodsReceiptForLog(originalTs, partName, actor) {
  if (!isPrGrSystemEnabled()) return null;
  var grSheet = getGrLogSheet();
  var grData = grSheet.getDataRange().getValues();
  var grIdx = prIndexMap(grData[0]);
  var ref = grLogRef(originalTs, partName);
  for (var i = 1; i < grData.length; i += 1) {
    if (String(grData[i][grIdx.log_ref]) !== ref || String(grData[i][grIdx.status]) !== 'POSTED') continue;
    grSheet.getRange(i + 1, grIdx.status + 1).setValue('REVERSED');
    var grId = prStr(grData[i][grIdx.gr_id]);
    var prId = prStr(grData[i][grIdx.pr_id]);
    if (!prId) return { gr_id: grId, pr_id: '' };
    var qty = Number(grData[i][grIdx.qty] || 0);
    var headerSheet = getPrHeaderSheet();
    var hData = headerSheet.getDataRange().getValues();
    var hIdx = prIndexMap(hData[0]);
    var hRow = findPrHeaderRow(hData, hIdx, prId);
    var linesSheet = getPrLinesSheet();
    var lData = linesSheet.getDataRange().getValues();
    var lIdx = prIndexMap(lData[0]);
    var lRow = findPrLineRow(lData, lIdx, prId, grData[i][grIdx.line_no]);
    if (hRow === -1 || lRow === -1) return { gr_id: grId, pr_id: prId };
    var before = prLineRowToObject(lIdx, lData[lRow]);
    var receivedTotal = Math.max(before.qty_received - qty, 0);
    var keepClosed = prLineIsClosed(before.line_status) ? before.line_status : '';
    var lineStatus = prLineStatusFromQty(before.qty_approved, receivedTotal, keepClosed);
    linesSheet.getRange(lRow + 1, lIdx.qty_received + 1).setValue(receivedTotal);
    linesSheet.getRange(lRow + 1, lIdx.line_status + 1).setValue(lineStatus);
    lData[lRow][lIdx.qty_received] = receivedTotal;
    lData[lRow][lIdx.line_status] = lineStatus;
    appendPrAudit(prId, 'RECEIVE_REVERSED', actor || '', prStr(hData[hRow][hIdx.line]), before.qty_received, receivedTotal, grId + ' ถูกคืนรายการ');
    refreshPrHeaderStatus(headerSheet, hData, hIdx, hRow, lData, lIdx, actor);
    return { gr_id: grId, pr_id: prId, qty_received: receivedTotal };
  }
  return null;
}

// ฝ่ายจัดซื้อ/Admin กด "สั่งซื้อแล้ว" — ใส่เลข PO / ผู้ขาย (ไม่บังคับ) เพื่อเริ่มนับวันรอของ
function markPROrdered(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return markPROrderedUnlocked(payload); } finally { lock.releaseLock(); }
}
function markPROrderedUnlocked(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'pr_view_all');
  var prId = String(payload.pr_id || '').trim();
  if (!prId) throw new Error('ต้องระบุ pr_id');
  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) throw new Error('ไม่พบ PR: ' + prId);
  if (!prIsTracked(hIdx, hData[hRow])) throw new Error('PR ' + prId + ' เป็นใบระบบเก่า');
  var cur = prStr(hData[hRow][hIdx.status]);
  if (cur !== 'APPROVED') throw new Error('กดสั่งซื้อได้เฉพาะ PR ที่อนุมัติแล้ว (สถานะปัจจุบัน: ' + cur + ')');
  var now = prNowText();
  var poNo = String(payload.po_no || '').trim();
  var vendor = String(payload.vendor || '').trim();
  headerSheet.getRange(hRow + 1, hIdx.status + 1).setValue('ORDERED');
  headerSheet.getRange(hRow + 1, hIdx.ordered_by + 1).setValue(user.username);
  headerSheet.getRange(hRow + 1, hIdx.ordered_at + 1).setValue(now);
  headerSheet.getRange(hRow + 1, hIdx.po_no + 1).setValue(poNo);
  headerSheet.getRange(hRow + 1, hIdx.vendor + 1).setValue(vendor);
  headerSheet.getRange(hRow + 1, hIdx.updated_at + 1).setValue(now);
  appendPrAudit(prId, 'ORDER', user.username, prStr(hData[hRow][hIdx.line]), '', '', (poNo ? 'PO ' + poNo : 'ไม่ระบุ PO') + (vendor ? ' · ' + vendor : ''));
  return { status: 'success', pr_id: prId, pr_status: 'ORDERED', ordered_at: now };
}

// ยกเลิกทั้งใบ — ได้เฉพาะใบที่ยังไม่มีของเข้าเลย (มีของเข้าแล้วให้ "ปิดยอดค้าง" ทีละรายการแทน)
// ถอย PR ที่อนุมัติแล้ว (ยังไม่มีของเข้า) กลับไป "รออนุมัติ" — ให้ผู้อนุมัติแก้ยอดแล้วกดอนุมัติใหม่
// ยอด qty_approved เดิมคงไว้เป็นค่าตั้งต้นตอนตรวจใหม่, ผู้อนุมัติที่มอบหมายไว้ (assigned_to) คงเดิม
var PR_REVERTIBLE_STATUSES = ['APPROVED', 'ORDERED'];
function revertPRToPending(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return revertPRToPendingUnlocked(payload); } finally { lock.releaseLock(); }
}
function revertPRToPendingUnlocked(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'pr_approve');
  var prId = String(payload.pr_id || '').trim();
  if (!prId) throw new Error('ต้องระบุ pr_id');
  var reason = String(payload.reason || '').trim();
  if (!reason) throw new Error('กรุณาระบุเหตุผลที่ถอยกลับไปรออนุมัติ');
  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) throw new Error('ไม่พบ PR: ' + prId);
  var prLine = prStr(hData[hRow][hIdx.line]);
  if (!prUserCanAccessLine(user, prLine)) throw new Error('ไม่มีสิทธิ์จัดการ PR ของไลน์นี้');
  var cur = prStr(hData[hRow][hIdx.status]);
  if (PR_REVERTIBLE_STATUSES.indexOf(cur) === -1) {
    throw new Error('PR สถานะ ' + cur + ' ถอยกลับไปรออนุมัติไม่ได้ (ได้เฉพาะอนุมัติแล้ว/สั่งซื้อแล้ว ที่ยังไม่มีของเข้า)');
  }
  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var rows = [];
  for (var i = 1; i < lData.length; i += 1) {
    if (String(lData[i][lIdx.pr_id]) !== prId) continue;
    if (lIdx.qty_received !== undefined && Number(lData[i][lIdx.qty_received] || 0) > 0) {
      throw new Error('PR นี้มีของเข้าแล้ว ถอยกลับไปรออนุมัติไม่ได้ — ให้ปิดยอดค้างทีละรายการแทน');
    }
    rows.push(i);
  }
  // บรรทัดกลับเป็นสถานะก่อนอนุมัติ (ว่าง) — หายจากรายการค้างรับจนกว่าจะอนุมัติใหม่
  if (lIdx.line_status !== undefined) {
    rows.forEach(function(r) { linesSheet.getRange(r + 1, lIdx.line_status + 1).setValue(''); });
  }
  var now = prNowText();
  headerSheet.getRange(hRow + 1, hIdx.status + 1).setValue('PENDING');
  ['approved_by', 'approved_at', 'ordered_by', 'ordered_at'].forEach(function(col) {
    if (hIdx[col] !== undefined) headerSheet.getRange(hRow + 1, hIdx[col] + 1).setValue('');
  });
  headerSheet.getRange(hRow + 1, hIdx.updated_at + 1).setValue(now);
  appendPrAudit(prId, 'REVERT_PENDING', user.username, prLine, cur, 'PENDING', reason);
  return { status: 'success', pr_id: prId, pr_status: 'PENDING' };
}

function cancelPR(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return cancelPRUnlocked(payload); } finally { lock.releaseLock(); }
}
function cancelPRUnlocked(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'pr_create');
  var prId = String(payload.pr_id || '').trim();
  if (!prId) throw new Error('ต้องระบุ pr_id');
  var reason = String(payload.reason || '').trim();
  if (!reason) throw new Error('กรุณาระบุเหตุผลที่ยกเลิก');
  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) throw new Error('ไม่พบ PR: ' + prId);
  var isOwner = prStr(hData[hRow][hIdx.created_by]) === user.username;
  if (!isOwner && !(user.permissions && user.permissions.pr_view_all)) throw new Error('ยกเลิกได้เฉพาะคนสร้าง PR หรือ Admin');
  var cur = prStr(hData[hRow][hIdx.status]);
  if (['PENDING', 'APPROVED', 'ORDERED', 'REJECTED', 'DRAFT'].indexOf(cur) === -1) {
    throw new Error('PR สถานะ ' + cur + ' ยกเลิกทั้งใบไม่ได้ — ถ้ามีของเข้าบางส่วนแล้ว ให้ปิดยอดค้างทีละรายการ');
  }
  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  for (var i = 1; i < lData.length; i += 1) {
    if (String(lData[i][lIdx.pr_id]) !== prId) continue;
    if (lIdx.qty_received !== undefined && Number(lData[i][lIdx.qty_received] || 0) > 0) {
      throw new Error('PR นี้มีของเข้าแล้ว ยกเลิกทั้งใบไม่ได้ — ให้ปิดยอดค้างทีละรายการ');
    }
  }
  for (var j = 1; j < lData.length; j += 1) {
    if (String(lData[j][lIdx.pr_id]) === prId && lIdx.line_status !== undefined) {
      linesSheet.getRange(j + 1, lIdx.line_status + 1).setValue('CANCELLED');
    }
  }
  var now = prNowText();
  headerSheet.getRange(hRow + 1, hIdx.status + 1).setValue('CANCELLED');
  headerSheet.getRange(hRow + 1, hIdx.close_reason + 1).setValue(reason);
  headerSheet.getRange(hRow + 1, hIdx.closed_at + 1).setValue(now);
  headerSheet.getRange(hRow + 1, hIdx.updated_at + 1).setValue(now);
  appendPrAudit(prId, 'CANCEL', user.username, prStr(hData[hRow][hIdx.line]), '', '', reason);
  return { status: 'success', pr_id: prId, pr_status: 'CANCELLED' };
}

// ปิดยอดค้างรับของบรรทัดเดียว (ของไม่มาแล้ว/ซัพยกเลิก) — ยอดที่รับแล้วยังนับตามจริง
// รับของที่ "ขอซื้อแต่ไม่ได้อยู่ในสต็อก" (ของใช้ครั้งเดียว/อุปกรณ์) — ออกใบรับของ (GR) ตัดยอดค้างใน PR
// โดยไม่สร้างรายการอะไหล่ และไม่แตะยอดสต็อก/Log สต็อก (sheet_name = NON-STOCK ไว้แยกตอนตรวจย้อนหลัง)
var GR_NON_STOCK_SHEET = 'NON-STOCK';
function receivePrLineNonStock(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return receivePrLineNonStockUnlocked(payload); } finally { lock.releaseLock(); }
}
function receivePrLineNonStockUnlocked(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'transact');
  if (!isPrGrSystemEnabled()) throw new Error('ยังไม่ได้เปิดระบบ PR → รับของ');
  var qty = Number(payload.qty);
  if (!isFinite(qty) || qty <= 0) throw new Error('จำนวนที่รับต้องมากกว่า 0');
  var prId = String(payload.pr_id || '').trim();
  var lineNo = Number(payload.line_no);
  if (!prId || !lineNo) throw new Error('ต้องระบุ pr_id และ line_no');
  // ดึงชื่อ/รุ่นจากบรรทัด PR เอง แล้วผ่านตัวตรวจเดียวกับการรับเข้าปกติ (สถานะใบ/ปิดยอด/ค้างรับ)
  var lData = getPrLinesSheet().getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var lRow = findPrLineRow(lData, lIdx, prId, lineNo);
  if (lRow === -1) throw new Error('ไม่พบรายการที่ ' + lineNo + ' ใน PR ' + prId);
  var lineObj = prLineRowToObject(lIdx, lData[lRow]);
  var receipt = resolvePrReceiptForTransaction({ prId: prId, prLineNo: lineNo, partName: lineObj.part_name, model: lineObj.model });
  var ts = prNowText();
  var grPayload = {
    partNo: '', partName: lineObj.part_name, model: lineObj.model, brand: lineObj.brand,
    process: receipt.pr_line, unit: lineObj.unit || 'PCS', by: user.username,
    reasonRemark: String(payload.remark || '').trim() || 'รับของไม่เข้าสต็อก'
  };
  var gr = postPrGoodsReceipt(receipt, grPayload, qty, ts, GR_NON_STOCK_SHEET);
  // ไม่มีแถว Log สต็อกให้ผูก — ใส่ log_ref แยกไว้ กันไปชนตอนคืนรายการจาก Log
  var grSheet = getGrLogSheet();
  var grData = grSheet.getDataRange().getValues();
  var grIdx = prIndexMap(grData[0]);
  for (var i = grData.length - 1; i >= 1; i -= 1) {
    if (String(grData[i][grIdx.gr_id]) === gr.gr_id) {
      grSheet.getRange(i + 1, grIdx.log_ref + 1).setValue('NONSTOCK|' + gr.gr_id);
      break;
    }
  }
  return { status: 'success', goodsReceipt: gr };
}

function closePrLine(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return closePrLineUnlocked(payload); } finally { lock.releaseLock(); }
}
function closePrLineUnlocked(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'pr_view_all');
  var prId = String(payload.pr_id || '').trim();
  var lineNo = Number(payload.line_no);
  if (!prId || !lineNo) throw new Error('ต้องระบุ pr_id และ line_no');
  var reason = String(payload.reason || '').trim();
  if (!reason) throw new Error('กรุณาระบุเหตุผลที่ปิดยอดค้าง');
  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var hRow = findPrHeaderRow(hData, hIdx, prId);
  if (hRow === -1) throw new Error('ไม่พบ PR: ' + prId);
  if (!prIsTracked(hIdx, hData[hRow])) throw new Error('PR ' + prId + ' เป็นใบระบบเก่า');
  var cur = prStr(hData[hRow][hIdx.status]);
  if (PR_RECEIVABLE_STATUSES.indexOf(cur) === -1) throw new Error('PR สถานะ ' + cur + ' ปิดยอดค้างไม่ได้');
  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var lRow = findPrLineRow(lData, lIdx, prId, lineNo);
  if (lRow === -1) throw new Error('ไม่พบรายการที่ ' + lineNo + ' ใน PR ' + prId);
  var before = prLineRowToObject(lIdx, lData[lRow]);
  if (before.qty_outstanding <= 0) throw new Error('รายการนี้ไม่มียอดค้างรับแล้ว');
  linesSheet.getRange(lRow + 1, lIdx.line_status + 1).setValue('CLOSED');
  linesSheet.getRange(lRow + 1, lIdx.close_reason + 1).setValue(reason);
  lData[lRow][lIdx.line_status] = 'CLOSED';
  appendPrAudit(prId, 'CLOSE_LINE', user.username, prStr(hData[hRow][hIdx.line]), before.qty_outstanding, 0, 'line ' + lineNo + ' · ' + reason);
  var prStatus = refreshPrHeaderStatus(headerSheet, hData, hIdx, hRow, lData, lIdx, user.username);
  return { status: 'success', pr_id: prId, line_no: lineNo, pr_status: prStatus };
}

// ยอดสุทธิต่อใบจากทุกบรรทัด: บรรทัดที่ปิดยอดค้าง/ยกเลิก = นับเฉพาะที่รับเข้าแล้ว,
// บรรทัดที่ยังเปิด = ยอดอนุมัติ (ถ้ารับเกินนับตามที่รับจริง) — ตรงกับที่งบนับ (GR + ค้างรับ)
function prNetAmountById() {
  var lData = getPrLinesSheet().getDataRange().getValues();
  var out = {};
  if (lData.length <= 1) return out;
  var lIdx = prIndexMap(lData[0]);
  for (var i = 1; i < lData.length; i += 1) {
    var ln = prLineRowToObject(lIdx, lData[i]);
    if (!ln.pr_id) continue;
    var qty = prLineIsClosed(ln.line_status) ? ln.qty_received : Math.max(ln.qty_approved, ln.qty_received);
    out[ln.pr_id] = (out[ln.pr_id] || 0) + qty * (Number(ln.unit_price) || 0);
  }
  return out;
}

// รายการ PR ทั้งหมด (ทั้งใบใหม่ที่ติดตาม และใบเก่า) กรองตามสถานะ/ไลน์/เดือนที่สร้าง ตามสิทธิ์ผู้ใช้
function listPRs(payload) {
  var user = requirePermission({ authToken: payload.authToken }, 'view');
  var wantStatus = String(payload.pr_status || '').trim();
  var wantLine = String(payload.line || '').trim();
  var wantMonth = String(payload.month || '').trim();
  var sheet = getPrHeaderSheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return { status: 'success', cutover_at: getPrGrCutoverAt(), prs: [] };
  var hIdx = prIndexMap(data[0]);
  var netById = prNetAmountById();
  var out = [];
  for (var i = 1; i < data.length; i += 1) {
    var row = data[i];
    if (!prStr(row[hIdx.pr_id])) continue;
    var card = prHeaderRowToCard(hIdx, row);
    // ยอดสุทธิ (ใบระบบใหม่): หักส่วนที่ปิดยอดค้าง/ยกเลิกออก — total_amount ยังเป็นยอดตอนอนุมัติไว้เทียบ
    card.net_amount = card.status === 'CANCELLED' ? 0
      : (card.gr_tracked && netById.hasOwnProperty(card.pr_id) ? netById[card.pr_id] : card.total_amount);
    if (wantStatus && card.status !== wantStatus) continue;
    if (wantLine && card.line !== wantLine) continue;
    // ค่าวันที่ในชีทอาจถูก Google Sheets แปลงเป็น Date — normalize ก่อนเทียบ/เรียง
    card.created_at = normalizeLogTimestamp(row[hIdx.created_at]);
    if (wantMonth && card.created_at.slice(0, 7) !== wantMonth) continue;
    if (!prUserCanAccessLine(user, card.line) && card.created_by !== user.username) continue;
    out.push(card);
  }
  out.sort(function(a, b) { return String(b.created_at || '').localeCompare(String(a.created_at || '')); });
  return { status: 'success', cutover_at: getPrGrCutoverAt(), prs: out };
}

// รายละเอียดใบเดียว + ไทม์ไลน์ (audit) + ใบรับของ (GR) ทั้งหมดของใบนี้
function getPRDetail(payload) {
  var base = getPRForApproval(payload);
  var prId = base.header.pr_id;
  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var lines = [];
  for (var i = 1; i < lData.length; i += 1) {
    if (String(lData[i][lIdx.pr_id]) === prId) lines.push(prLineRowToObject(lIdx, lData[i]));
  }
  lines.sort(function(a, b) { return a.line_no - b.line_no; });

  var timeline = [];
  var aData = getPrAuditSheet().getDataRange().getValues();
  var aIdx = prIndexMap(aData[0]);
  for (var a = 1; a < aData.length; a += 1) {
    if (String(aData[a][aIdx.pr_id]) !== prId) continue;
    timeline.push({
      timestamp: normalizeLogTimestamp(aData[a][aIdx.timestamp]), action: prStr(aData[a][aIdx.action]),
      actor: prStr(aData[a][aIdx.actor]), old_qty: aData[a][aIdx.old_qty], new_qty: aData[a][aIdx.new_qty],
      detail: prStr(aData[a][aIdx.detail])
    });
  }
  timeline.sort(function(x, y) { return String(x.timestamp).localeCompare(String(y.timestamp)); });

  var receipts = listGrRows({ pr_id: prId });
  return { status: 'success', header: base.header, lines: lines, timeline: timeline, receipts: receipts };
}

function grRowToObject(grIdx, r) {
  return {
    gr_id: prStr(r[grIdx.gr_id]), received_at: normalizeLogTimestamp(r[grIdx.received_at]),
    pr_id: prStr(r[grIdx.pr_id]), line_no: Number(r[grIdx.line_no] || 0),
    part_no: prStr(r[grIdx.part_no]), part_name: prStr(r[grIdx.part_name]), model: prStr(r[grIdx.model]),
    brand: prStr(r[grIdx.brand]), line: prStr(r[grIdx.line]), sheet_name: prStr(r[grIdx.sheet_name]),
    qty: Number(r[grIdx.qty] || 0), unit: prStr(r[grIdx.unit]), unit_price: Number(r[grIdx.unit_price] || 0),
    amount: Number(r[grIdx.amount] || 0), over_qty: Number(r[grIdx.over_qty] || 0),
    received_by: prStr(r[grIdx.received_by]), no_pr_reason: prStr(r[grIdx.no_pr_reason]),
    status: prStr(r[grIdx.status]), remark: prStr(r[grIdx.remark])
  };
}

// filter = { pr_id, from: 'yyyy-MM-dd', to: 'yyyy-MM-dd', include_reversed }
function listGrRows(filter) {
  filter = filter || {};
  var data = getGrLogSheet().getDataRange().getValues();
  if (data.length <= 1) return [];
  var grIdx = prIndexMap(data[0]);
  var out = [];
  for (var i = 1; i < data.length; i += 1) {
    if (!prStr(data[i][grIdx.gr_id])) continue;
    var gr = grRowToObject(grIdx, data[i]);
    if (filter.pr_id && gr.pr_id !== filter.pr_id) continue;
    if (!filter.include_reversed && gr.status === 'REVERSED') continue;
    var day = gr.received_at.slice(0, 10);
    if (filter.from && day < filter.from) continue;
    if (filter.to && day > filter.to) continue;
    out.push(gr);
  }
  out.sort(function(a, b) { return String(b.received_at).localeCompare(String(a.received_at)); });
  return out;
}

// ประวัติใบรับของ — ใช้ทั้งหน้า "ประวัติรับของ" และกราฟค่าใช้จ่าย (ยอดรับจริงต่อเดือน)
function getGrLog(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  return {
    status: 'success',
    cutover_at: getPrGrCutoverAt(),
    receipts: listGrRows({ from: payload.from, to: payload.to, pr_id: String(payload.pr_id || '').trim(), include_reversed: toBoolean(payload.include_reversed, false) })
  };
}

// บรรทัด PR ที่ยังค้างรับทั้งหมด (เฉพาะใบระบบใหม่) — ใช้ทั้งหน้าติดตาม, Inbox และ dropdown "รับตาม PR"
// ส่ง part_name/model มาเพื่อกรองเฉพาะอะไหล่ตัวที่กำลังรับเข้าได้
function listOpenPrLines(filter) {
  filter = filter || {};
  if (!isPrGrSystemEnabled()) return [];
  var hData = getPrHeaderSheet().getDataRange().getValues();
  if (hData.length <= 1) return [];
  var hIdx = prIndexMap(hData[0]);
  var headers = {};
  for (var i = 1; i < hData.length; i += 1) {
    if (!prIsTracked(hIdx, hData[i])) continue;
    var status = prStr(hData[i][hIdx.status]);
    if (PR_RECEIVABLE_STATUSES.indexOf(status) === -1) continue;
    headers[prStr(hData[i][hIdx.pr_id])] = {
      status: status, line: prStr(hData[i][hIdx.line]), created_by: prStr(hData[i][hIdx.created_by]),
      created_at: normalizeLogTimestamp(hData[i][hIdx.created_at]), approved_at: normalizeLogTimestamp(hData[i][hIdx.approved_at]),
      ordered_at: normalizeLogTimestamp(hData[i][hIdx.ordered_at]), po_no: prStr(hData[i][hIdx.po_no]), vendor: prStr(hData[i][hIdx.vendor])
    };
  }
  var lData = getPrLinesSheet().getDataRange().getValues();
  var lIdx = prIndexMap(lData[0]);
  var nowMs = new Date().getTime();
  var renames = Object.keys(headers).length ? listItemRenames() : [];
  var out = [];
  for (var j = 1; j < lData.length; j += 1) {
    var h = headers[prStr(lData[j][lIdx.pr_id])];
    if (!h) continue;
    var ln = prLineRowToObject(lIdx, lData[j]);
    if (ln.qty_outstanding <= 0) continue;
    attachPrLineAliases(ln, h.created_at, renames);
    if ((filter.part_name || filter.model) && !prLineMatchesReceivedPart(ln, { partName: filter.part_name, model: filter.model })) continue;
    var since = h.ordered_at || h.approved_at || h.created_at;
    var sinceMs = since ? new Date(String(since).replace(' ', 'T') + '+07:00').getTime() : NaN;
    ln.pr_status = h.status;
    ln.pr_line = h.line;
    ln.created_by = h.created_by;
    ln.created_at = h.created_at;
    ln.approved_at = h.approved_at;
    ln.ordered_at = h.ordered_at;
    ln.po_no = h.po_no;
    ln.vendor = h.vendor;
    ln.days_waiting = isNaN(sinceMs) ? null : Math.max(Math.floor((nowMs - sinceMs) / 86400000), 0);
    out.push(ln);
  }
  out.sort(function(a, b) { return String(a.approved_at || a.created_at).localeCompare(String(b.approved_at || b.created_at)); });
  return out;
}

function getOpenPrLines(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  return {
    status: 'success',
    enabled: isPrGrSystemEnabled(),
    cutover_at: getPrGrCutoverAt(),
    lines: listOpenPrLines({ part_name: payload.part_name, model: payload.model })
  };
}

function normalizeRole(role) {
  var val = String(role || 'user').toLowerCase().trim();
  if (val === 'admin' || val === 'leader' || val === 'user') return val;
  return 'user';
}

function getRoleDefaultPermissions(role) {
  var normalized = normalizeRole(role);
  if (normalized === 'admin') return {
    view: true, transact: true, manage_items: true, delete_items: true,
    manage_users: true, add_user: true, delete_user: true, manage_auth: true,
    request_order_create: true, request_order_view_own: true, request_order_view_all: true,
    request_order_approve: true, request_order_reject: true, request_order_convert_pr: true, request_order_close: true,
    request_order_edit: true, delete_logs: true,
    pr_create: true, pr_view_own: true, pr_view_all: true, pr_approve: true,
    view_logs: true, view_dashboard: true, export_data: true
  };
  if (normalized === 'leader') return {
    view: true, transact: true, manage_items: true, delete_items: true,
    manage_users: false, add_user: false, delete_user: false, manage_auth: false,
    request_order_create: true, request_order_view_own: true, request_order_view_all: false,
    request_order_approve: false, request_order_reject: false, request_order_convert_pr: false, request_order_close: false,
    request_order_edit: false, delete_logs: false,
    pr_create: true, pr_view_own: true, pr_view_all: false, pr_approve: true,
    view_logs: true, view_dashboard: true, export_data: true
  };
  return {
    view: true, transact: true, manage_items: false, delete_items: false,
    manage_users: false, add_user: false, delete_user: false, manage_auth: false,
    request_order_create: true, request_order_view_own: true, request_order_view_all: false,
    request_order_approve: false, request_order_reject: false, request_order_convert_pr: false, request_order_close: false,
    request_order_edit: false, delete_logs: false,
    pr_create: true, pr_view_own: false, pr_view_all: false, pr_approve: false
  };
}

function parsePermissions(raw) {
  if (!raw) return { allow: [], deny: [] };
  try {
    var parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
    return {
      allow: Array.isArray(parsed.allow) ? parsed.allow : [],
      deny: Array.isArray(parsed.deny) ? parsed.deny : []
    };
  } catch (err) {
    return { allow: [], deny: [] };
  }
}

function mergePermissions(base, custom) {
  var out = {};
  for (var key in base) out[key] = !!base[key];
  (custom.allow || []).forEach(function(p) { out[p] = true; });
  (custom.deny || []).forEach(function(p) { out[p] = false; });
  return out;
}

function toBoolean(val, defaultValue) {
  if (val === undefined || val === null || val === '') return !!defaultValue;
  var s = String(val).toLowerCase().trim();
  return !(s === 'false' || s === '0' || s === 'no');
}

function hashPassword(password) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(password || ''),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function(b) {
    return ('0' + (b & 0xFF).toString(16)).slice(-2);
  }).join('');
}

function isPasswordHashed(stored) {
  return /^[0-9a-f]{64}$/.test(String(stored || ''));
}

function ensureDefaultAdminUser() {
  var usersSheet = getUsersSheet();
  if (usersSheet.getLastRow() > 1) return;
  usersSheet.appendRow([
    'admin',
    hashPassword('admin123'),
    'admin',
    'true',
    JSON.stringify({ allow: [], deny: [] }),
    '',
    ''
  ]);
}

function getAllUsers() {
  ensureDefaultAdminUser();
  var usersSheet = getUsersSheet();
  var data = usersSheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var lineCol = (data[0] || []).indexOf('line');
  var displayNameCol = (data[0] || []).indexOf('display_name');
  return data.slice(1).map(function(row, idx) {
    var role = normalizeRole(row[2]);
    var custom = parsePermissions(row[4]);
    return {
      rowIndex: idx + 2,
      username: String(row[0] || ''),
      password: String(row[1] || ''),
      role: role,
      isActive: toBoolean(row[3], true),
      permissionsJson: JSON.stringify(custom),
      token: String(row[5] || ''),
      tokenExpiry: String(row[6] || ''),
      line: lineCol !== -1 ? String(row[lineCol] || '').trim() : '',
      displayName: displayNameCol !== -1 ? String(row[displayNameCol] || '').trim() : '',
      permissions: mergePermissions(getRoleDefaultPermissions(role), custom)
    };
  }).filter(function(u) { return !!u.username; });
}

function findUserByUsername(username) {
  var target = String(username || '').trim();
  if (!target) return null;
  var users = getAllUsers();
  for (var i = 0; i < users.length; i += 1) {
    if (users[i].username === target) return users[i];
  }
  return null;
}

function getSessionPropertyKey(token) {
  return SESSION_PROPERTY_PREFIX + String(token || '').trim();
}

function readSessionRecord(token) {
  var target = String(token || '').trim();
  if (!target) return null;
  var raw = PropertiesService.getScriptProperties().getProperty(getSessionPropertyKey(target));
  if (!raw) return null;
  try {
    var record = JSON.parse(raw);
    if (!record || !record.username || !Number(record.expiry)) return null;
    return record;
  } catch (err) {
    return null;
  }
}

function writeSessionRecord(token, username, expiry) {
  PropertiesService.getScriptProperties().setProperty(getSessionPropertyKey(token), JSON.stringify({
    username: String(username || '').trim(),
    expiry: Number(expiry || 0)
  }));
}

function deleteSessionRecord(token) {
  var target = String(token || '').trim();
  if (!target) return;
  PropertiesService.getScriptProperties().deleteProperty(getSessionPropertyKey(target));
}

function revokeUserSessions(username) {
  var target = String(username || '').trim();
  if (!target) return;
  var props = PropertiesService.getScriptProperties();
  var allProperties = props.getProperties();
  Object.keys(allProperties).forEach(function(key) {
    if (key.indexOf(SESSION_PROPERTY_PREFIX) !== 0) return;
    try {
      var record = JSON.parse(allProperties[key]);
      if (record && record.username === target) props.deleteProperty(key);
    } catch (err) {
      props.deleteProperty(key);
    }
  });
}

function cleanupExpiredSessionRecords() {
  var props = PropertiesService.getScriptProperties();
  var allProperties = props.getProperties();
  var now = Date.now();
  Object.keys(allProperties).forEach(function(key) {
    if (key.indexOf(SESSION_PROPERTY_PREFIX) !== 0) return;
    try {
      var record = JSON.parse(allProperties[key]);
      if (!record || Number(record.expiry || 0) <= now) props.deleteProperty(key);
    } catch (err) {
      props.deleteProperty(key);
    }
  });
}

function findUserByToken(token) {
  var target = String(token || '').trim();
  if (!target) return null;
  var now = Date.now();
  var record = readSessionRecord(target);
  if (record) {
    if (Number(record.expiry) <= now) {
      deleteSessionRecord(target);
      return null;
    }
    var sessionUser = findUserByUsername(record.username);
    if (!sessionUser || !sessionUser.isActive) {
      deleteSessionRecord(target);
      return null;
    }
    if (Number(record.expiry) - now <= Number(SPARE_APP_CONFIG.sessionRefreshThresholdMs)) {
      writeSessionRecord(target, sessionUser.username, now + Number(SPARE_APP_CONFIG.sessionDurationMs));
    }
    return sessionUser;
  }

  // Migrate a still-valid session created by an older deployment. Keeping this
  // fallback avoids forcing every signed-in user to log in during deployment.
  var users = getAllUsers();
  for (var i = 0; i < users.length; i += 1) {
    var user = users[i];
    var legacyExpiry = Number(user.tokenExpiry || 0);
    if (user.token === target && legacyExpiry > now && user.isActive) {
      writeSessionRecord(target, user.username, now + Number(SPARE_APP_CONFIG.sessionDurationMs));
      return user;
    }
  }
  return null;
}

function sanitizeUserForClient(user) {
  return {
    username: user.username,
    role: user.role,
    isActive: user.isActive,
    line: String(user.line || ''),
    displayName: String(user.displayName || ''),
    permissions: user.permissions,
    permissionsJson: user.permissionsJson
  };
}

function loginUser(payload) {
  var username = String(payload.username || '').trim();
  var password = String(payload.password || '').trim();
  if (!username || !password) throw new Error('กรุณาระบุ username และ password');
  var user = findUserByUsername(username);
  if (!user || !user.isActive) throw new Error('ไม่พบผู้ใช้หรือผู้ใช้ถูกปิดใช้งาน');
  var storedPw = String(user.password || '');
  var alreadyHashed = isPasswordHashed(storedPw);
  var passwordMatch = alreadyHashed
    ? (storedPw === hashPassword(password))
    : (storedPw === password);
  if (!passwordMatch) throw new Error('รหัสผ่านไม่ถูกต้อง');
  if (!alreadyHashed) {
    // auto-migrate plain-text password to hash
    getUsersSheet().getRange(user.rowIndex, 2).setValue(hashPassword(password));
  }

  cleanupExpiredSessionRecords();
  var token = Utilities.getUuid() + '-' + Date.now();
  var expiry = Date.now() + Number(SPARE_APP_CONFIG.sessionDurationMs);
  var usersSheet = getUsersSheet();
  usersSheet.getRange(user.rowIndex, 6).setValue(token);
  usersSheet.getRange(user.rowIndex, 7).setValue(String(expiry));
  writeSessionRecord(token, user.username, expiry);

  user.token = token;
  user.tokenExpiry = String(expiry);
  return {
    status: 'success',
    token: token,
    expiry: expiry,
    user: sanitizeUserForClient(user)
  };
}

function logoutUser(payload) {
  var token = String(payload.authToken || payload.token || '').trim();
  if (!token) return { status: 'success' };
  deleteSessionRecord(token);

  // Clear the legacy sheet columns only when they contain this exact token.
  var users = getAllUsers();
  for (var i = 0; i < users.length; i += 1) {
    if (users[i].token !== token) continue;
    var usersSheet = getUsersSheet();
    usersSheet.getRange(users[i].rowIndex, 6).setValue('');
    usersSheet.getRange(users[i].rowIndex, 7).setValue('');
    break;
  }
  return { status: 'success' };
}

function createAuthSessionError(message) {
  var err = new Error(message);
  err.code = 'AUTH_SESSION_INVALID';
  return err;
}

function getSessionUser(payload) {
  var token = String(payload.authToken || payload.token || '').trim();
  if (!token) throw createAuthSessionError('กรุณาเข้าสู่ระบบ');
  var user = findUserByToken(token);
  if (!user) throw createAuthSessionError('session หมดอายุหรือไม่ถูกต้อง');
  return { status: 'success', user: sanitizeUserForClient(user) };
}

function requirePermission(payload, permissionName) {
  var session = getSessionUser(payload);
  var user = findUserByUsername(session.user.username);
  if (!user) throw new Error('ไม่พบผู้ใช้');
  if (!user.permissions[permissionName]) {
    throw new Error('ไม่มีสิทธิ์ใช้งานฟังก์ชันนี้ (' + permissionName + ')');
  }
  return user;
}

// แยก "ดู Log/Dashboard ได้" ออกจาก "เขียนข้อมูลคลังได้"
// เดิมหลายฟังก์ชันที่บันทึกข้อมูลใช้ view_logs เป็นด่านเดียว ซึ่งกว้างเกินไป: บัญชีที่ตั้งใจให้
// ดูอย่างเดียว (preset ผู้บริหาร) ต้องมี view_logs เพื่อเปิดหน้า Log/Dashboard แล้วก็จะ
// บันทึกผลนับสต็อก / เพิ่ม Purchase History / อัปโหลดบิล ได้ไปด้วยทั้งที่ไม่ควรได้
//
// ด่านนี้ต้องการสิทธิ์ "ทำงานคลังจริง" อย่างน้อยหนึ่งอย่าง (เบิก/รับเข้า/จัดการรายการ) หรือเป็น Admin
// ผู้ใช้เดิมทุกคนที่ใช้ฟังก์ชันเหล่านี้อยู่ผ่านด่านนี้หมด (Engineer/หัวหน้าช่าง/Admin มี
// receive_part หรือ manage_items อยู่แล้ว) — ที่ถูกกันคือบัญชีดูอย่างเดียวเท่านั้น
function requireWarehouseWriter(payload, permissionName) {
  var user = requirePermission(payload, permissionName || 'view_logs');
  if (normalizeRole(user.role) === 'admin') return user;
  var writerKeys = ['receive_part', 'issue_part', 'transact', 'manage_items'];
  for (var i = 0; i < writerKeys.length; i += 1) {
    if (hasPermissionForUser(user, writerKeys[i])) return user;
  }
  throw new Error('บัญชีนี้เป็นสิทธิ์ดูอย่างเดียว จึงบันทึกข้อมูลส่วนนี้ไม่ได้');
}

function hasPermissionForUser(user, permissionName) {
  return !!(user && user.permissions && user.permissions[permissionName]);
}

function requireAdminUser(payload) {
  var user = requirePermission(payload, 'manage_users');
  if (normalizeRole(user.role) !== 'admin') {
    throw new Error('เฉพาะ Admin เท่านั้นที่เข้าถึงหน้านี้ได้');
  }
  return user;
}

function listUsers(payload) {
  requireAdminUser(payload);
  return {
    status: 'success',
    users: getAllUsers().map(function(u) { return sanitizeUserForClient(u); })
  };
}

function upsertUser(payload) {
  var actor = requireAdminUser(payload);
  var username = String(payload.username || '').trim();
  if (!username) throw new Error('ต้องระบุ username');
  var role = normalizeRole(payload.role || 'user');
  var isActive = toBoolean(payload.isActive, true);
  var password = String(payload.password || '').trim();
  var permissionsObj = parsePermissions(payload.permissionsJson || payload.permissions || '');
  var permissionsJson = JSON.stringify(permissionsObj);
  var line = String(payload.line || '').trim();
  var lineProvided = payload.line !== undefined && payload.line !== null;
  var displayName = String(payload.displayName || '').trim();
  var displayNameProvided = payload.displayName !== undefined && payload.displayName !== null;

  var usersSheet = getUsersSheet();
  var lineCol = ensureUsersLineColumn(usersSheet); // 0-based
  var displayNameCol = ensureUsersDisplayNameColumn(usersSheet); // 0-based
  var existing = findUserByUsername(username);
  if (existing) {
    if (String(payload.password || '') !== '') {
      if (password.length < 4) throw new Error('password ต้องมีอย่างน้อย 4 ตัวอักษร');
      usersSheet.getRange(existing.rowIndex, 2).setValue(hashPassword(password));
    }
    usersSheet.getRange(existing.rowIndex, 3).setValue(role);
    usersSheet.getRange(existing.rowIndex, 4).setValue(String(isActive));
    usersSheet.getRange(existing.rowIndex, 5).setValue(permissionsJson);
    if (lineProvided && lineCol !== -1) usersSheet.getRange(existing.rowIndex, lineCol + 1).setValue(line);
    if (displayNameProvided && displayNameCol !== -1) usersSheet.getRange(existing.rowIndex, displayNameCol + 1).setValue(displayName);
    if (String(payload.password || '') !== '' || !isActive) revokeUserSessions(username);
    return { status: 'success', mode: 'update', username: username };
  }

  if (!actor.permissions.add_user) throw new Error('ไม่มีสิทธิ์เพิ่มผู้ใช้');
  if (!password) throw new Error('ต้องระบุ password สำหรับผู้ใช้ใหม่');
  if (password.length < 4) throw new Error('password ต้องมีอย่างน้อย 4 ตัวอักษร');
  usersSheet.appendRow([username, hashPassword(password), role, String(isActive), permissionsJson, '', '']);
  if (lineCol !== -1) usersSheet.getRange(usersSheet.getLastRow(), lineCol + 1).setValue(line);
  if (displayNameCol !== -1 && displayName) usersSheet.getRange(usersSheet.getLastRow(), displayNameCol + 1).setValue(displayName);
  return { status: 'success', mode: 'create', username: username };
}

function deleteUser(payload) {
  var actor = requireAdminUser(payload);
  var username = String(payload.username || '').trim();
  if (!username) throw new Error('ต้องระบุ username');
  if (username === actor.username) throw new Error('ไม่สามารถลบ user ตัวเองได้');
  var existing = findUserByUsername(username);
  if (!existing) throw new Error('ไม่พบผู้ใช้');
  revokeUserSessions(username);
  var usersSheet = getUsersSheet();
  usersSheet.deleteRow(existing.rowIndex);
  return { status: 'success', username: username };
}

function getSheetByFlexibleName(spreadsheet, requestedName) {
  var exact = spreadsheet.getSheetByName(requestedName);
  if (exact) return exact;

  var target = normalizeHeaderName(requestedName);
  if (!target) return null;

  var sheets = spreadsheet.getSheets();
  for (var i = 0; i < sheets.length; i += 1) {
    var normalized = normalizeHeaderName(sheets[i].getName());
    if (normalized === target) return sheets[i];
  }

  for (var x = 0; x < sheets.length; x += 1) {
    var n = normalizeHeaderName(sheets[x].getName());
    if (n.indexOf(target) > -1 || target.indexOf(n) > -1) return sheets[x];
  }
  return null;
}

function ensureLogSheetHeaders(historySheet) {
  var lastRow = historySheet.getLastRow();
  if (lastRow === 0) {
    historySheet.appendRow(LOG_HEADERS);
    return;
  }

  var oldHeaders = ['Timestamp', 'Type', 'Process', 'Category', 'Part Name', 'Model', 'Brand', 'Qty', 'Unit', 'By', 'Part No', 'Stock Before', 'Stock After'];
  var currentWidth = Math.max(historySheet.getLastColumn(), LOG_HEADERS.length);
  var firstRow = historySheet.getRange(1, 1, 1, currentWidth).getValues()[0];
  var oldMatch = true;
  for (var oh = 0; oh < oldHeaders.length; oh += 1) {
    if (String(firstRow[oh] || '') !== oldHeaders[oh]) { oldMatch = false; break; }
  }
  if (oldMatch) {
    historySheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
    return;
  }
  var isSame = true;
  for (var i = 0; i < LOG_HEADERS.length; i += 1) {
    if (String(firstRow[i] || '') !== LOG_HEADERS[i]) {
      isSame = false;
      break;
    }
  }

  if (!isSame) {
    historySheet.insertRowBefore(1);
    historySheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
  }
}

function parseTransactionPayloadFromGet(e) {
  return {
    partNo: e.parameter.partNo,
    type: e.parameter.type,
    process: e.parameter.process,
    category: e.parameter.category,
    partName: e.parameter.partName,
    model: e.parameter.model,
    brand: e.parameter.brand,
    qty: e.parameter.qty,
    unit: e.parameter.unit,
    by: e.parameter.by,
    reason: e.parameter.reason,
    reasonRemark: e.parameter.reasonRemark,
    machine: e.parameter.machine,
    // เลขประจำชิ้นที่ช่างอ่านจากตัวของที่หยิบมา (คั่นด้วย ,) — ของในคลังมีเลขติดอยู่แล้ว
    // ระบบจึงต้องรับเลขจริงมาบันทึก ไม่ใช่ออกเลขใหม่เอง
    tagNos: e.parameter.tagNos,
    // วันเวลาที่เบิกจริง (ย้อนหลังได้) — รูปแบบ "yyyy-MM-dd HH:mm:ss" ตามเวลาไทย ถ้าไม่ส่งมาจะใช้เวลาปัจจุบัน
    txnDate: e.parameter.txnDate,
    // ระบบ PR → GR: รับเข้าตาม PR ใบไหน บรรทัดไหน / เหตุผลที่ Admin รับโดยไม่มี PR
    prId: e.parameter.prId,
    prLineNo: e.parameter.prLineNo,
    noPrReason: e.parameter.noPrReason,
    // กันบันทึกเบิ้ล — id เดียวกัน = รายการเดียวกัน (ดู processTransaction)
    clientTxnId: e.parameter.clientTxnId,
    sheetName: e.parameter.sheet,
    authToken: e.parameter.authToken || e.parameter.token || ''
  };
}

// options (ไม่ส่งก็ได้) = { from, to, line, type } — Export Center ต้องดึง Log เป็นช่วงเดือน
// เพราะชีตนี้โตเรื่อยๆ ดึงทั้งก้อนทีเดียวจะชน timeout 30 วินาทีของ Apps Script
// ผู้เรียกเดิมทั้ง 4 จุด (reconcile / autoPR / anomaly / digest) เรียกแบบไม่ส่ง options = ได้ทั้งชีตเหมือนเดิม
function getLogRows(options) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var historySheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.writeSheetName);
  ensureLogSheetHeaders(historySheet);

  var data = historySheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var headerMap = buildHeaderIndexMap(data[0] || []);

  function pick(row, keys, fallback) {
    for (var i = 0; i < keys.length; i += 1) {
      var idx = headerMap[keys[i]];
      if (idx !== undefined) return row[idx];
    }
    return fallback;
  }

  var opts = options || {};
  var rangeFrom = normalizeExportDateInput(opts.from);
  var rangeTo = normalizeExportDateInput(opts.to);
  var lineFilter = String(opts.line || '').trim().toLowerCase();
  var typeFilter = String(opts.type || '').trim().toLowerCase();

  return data.slice(1).map(function (row, idx) {
    return {
      no: idx + 1,
      timestamp: pick(row, ['timestamp'], ''),
      type: pick(row, ['type'], ''),
      process: pick(row, ['process'], ''),
      category: pick(row, ['category'], ''),
      partName: pick(row, ['partname'], ''),
      model: pick(row, ['model'], ''),
      brand: pick(row, ['brand'], ''),
      qty: pick(row, ['qty'], 0),
      unit: pick(row, ['unit'], ''),
      by: pick(row, ['by'], ''),
      reason: pick(row, ['reason'], ''),
      reasonRemark: pick(row, ['reasonremark'], ''),
      machine: pick(row, ['machine'], ''),
      partNo: pick(row, ['partno'], ''),
      stockBefore: pick(row, ['stockbefore'], 0),
      stockAfter: pick(row, ['stockafter'], 0)
    };
  }).filter(function (entry) {
    if (!exportInDateRange(entry.timestamp, rangeFrom, rangeTo)) return false;
    // Process ในชีต Log คือชื่อไลน์ (ดู partTagLineFromProcess) — กรองไลน์ที่นี่
    if (lineFilter && String(entry.process || '').trim().toLowerCase().indexOf(lineFilter) === -1) return false;
    if (typeFilter && String(entry.type || '').toLowerCase().indexOf(typeFilter) === -1) return false;
    return true;
  }).reverse();
}

// ลบรายการ Log (ประวัติเบิก/รับเข้า) — ใช้สำหรับล้างรายการที่บันทึกผิด/ซ้ำ
// เป็นการลบ "ประวัติ" เท่านั้น ไม่กระทบ Stock ปัจจุบัน (Stock ถูกตัด/เติมไปแล้วตอน
// ทำรายการจริง การลบ log ย้อนหลังจึงไม่ควรไปแก้ stock ซ้ำ)
function deleteLogEntry(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return deleteLogEntryUnlocked(payload);
  } finally {
    lock.releaseLock();
  }
}

function deleteLogEntryUnlocked(payload) {
  requirePermission({ authToken: payload.authToken }, 'delete_logs');
  var no = Number(payload.no);
  if (!no || no <= 0) throw new Error('ไม่พบรายการที่จะลบ');
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var historySheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.writeSheetName);
  ensureLogSheetHeaders(historySheet);
  var rowIndex = no + 1; // แถว 1 คือ header, ข้อมูลแถวแรก (no=1) จึงอยู่แถวชีตที่ 2
  if (rowIndex > historySheet.getLastRow()) throw new Error('ไม่พบรายการที่จะลบ (แถวอาจถูกลบไปแล้ว)');
  var data = historySheet.getDataRange().getValues();
  var headerMap = buildHeaderIndexMap(data[0] || []);
  var row = data[rowIndex - 1] || [];
  // เช็คซ้ำว่า timestamp/partName ที่ frontend ส่งมาตรงกับแถวจริงก่อนลบ กัน race
  // condition กรณีมีรายการอื่นถูกเพิ่ม/ลบสลับแถวไปแล้วตั้งแต่ตอนโหลดหน้าเว็บ
  var tsIdx = headerMap['timestamp'];
  var nameIdx = headerMap['partname'];
  var expectedName = String(payload.partName || payload.partname || '').trim();
  // ต้อง normalize ก่อนเทียบ — ค่าในเซลล์เป็น Date จริง ไม่ใช่สตริงที่เขียนลงไป (ดู normalizeLogTimestamp)
  if (tsIdx !== undefined && !logTimestampsMatch(payload.timestamp, row[tsIdx])) {
    throw new Error('ข้อมูล Log มีการเปลี่ยนแปลงตั้งแต่โหลดหน้านี้ (เวลาไม่ตรงกับแถวนี้) กรุณารีเฟรชแล้วลองใหม่');
  }
  if (expectedName && nameIdx !== undefined && String(row[nameIdx] || '').trim() !== expectedName) {
    throw new Error('ข้อมูล Log มีการเปลี่ยนแปลงตั้งแต่โหลดหน้านี้ (ชื่ออะไหล่ไม่ตรงกับแถวนี้) กรุณารีเฟรชแล้วลองใหม่');
  }
  historySheet.deleteRow(rowIndex);
  return { status: 'success', deleted_no: no };
}

// ════════════════════════════════════════════════════════════════════════
// ↩️ คืนรายการ Log (Return) — Admin เท่านั้น
// ต่างจาก deleteLogEntry ที่ลบแค่ประวัติ (stock ยังผิดอยู่): ตัวนี้ทำรายการตรงข้าม
// เพื่อ "คืนสต็อกกลับ" ให้ถูกต้อง แล้วบันทึกเป็นแถวใหม่ไว้เป็นหลักฐาน (ไม่ลบของเดิม)
// ใช้กรณีทดลองเบิก/บันทึกผิด แล้วอยากให้ตัวเลขกลับมาถูกโดยไม่ต้องไปแก้ชีทมือ
// ════════════════════════════════════════════════════════════════════════
var LOG_RETURN_MARKER = 'RETURN_OF:';

// Timestamp ในชีท Log มักไม่ใช่สตริง — appendRow เขียนสตริง 'yyyy-MM-dd HH:mm:ss' ลงไป
// แต่ Google Sheets แปลงเป็น Date จริงให้เอง พออ่านกลับด้วย getValues() จะได้ Date object
// ส่งออกเป็น JSON กลายเป็น ISO ('2026-07-30T11:13:17.000Z') ฝั่งหน้าเว็บส่งค่านั้นกลับมา
// แล้วถูกเทียบกับ Date.toString() ของ Apps Script ซึ่งคนละรูปแบบ → guard ตีว่าข้อมูลเปลี่ยน
// ทั้งที่เป็นแถวเดียวกัน จึงต้อง normalize ทั้งสองฝั่งให้เป็นรูปแบบเดียวก่อนเทียบเสมอ
function normalizeLogTimestamp(value) {
  if (value === undefined || value === null || value === '') return '';
  var date = (value instanceof Date) ? value : new Date(value);
  if (date instanceof Date && !isNaN(date.getTime())) {
    return Utilities.formatDate(date, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  }
  return String(value).trim();
}

function logTimestampsMatch(expected, actual) {
  var a = normalizeLogTimestamp(expected);
  var b = normalizeLogTimestamp(actual);
  if (!a || !b) return true; // ไม่มีค่าให้เทียบ = ข้ามการตรวจ (ยังมี partName กันอีกชั้น)
  return a === b;
}

// ชีท Log ไม่ได้เก็บชื่อชีทสต็อกต้นทางไว้ จึงต้องสแกนหาว่าอะไหล่ตัวนี้อยู่ชีทไหน
// ห้ามใช้ ensureSheetWithTemplate เพราะมันสร้างชีทใหม่ถ้าไม่มี — จะเกิดชีทขยะ
function logItemMatchesStockRow(row, map, item) {
  var rowNo = pickRowValue(row, map, ['no'], '');
  var rowName = pickRowValue(row, map, ['namedescriptions', 'name', 'description', 'partname', 'jrpartname', 'jrpartnameolderp'], '');
  var rowModel = pickRowValue(row, map, ['model', 'codeno', 'jrcodeno'], '');
  var nameMatch = String(rowName) === String(item.partName);
  // "-" คือ placeholder ที่ใส่แทนรุ่นว่าง (ดู processTransactionUnlocked) ไม่ใช่รุ่นจริง
  // ถ้าฝั่งใดฝั่งหนึ่งไม่มีรุ่นที่มีความหมาย (ว่าง/"-") ให้ข้ามการเทียบรุ่น ไม่งั้นอะไหล่ไม่มีรุ่นจะหาไม่เจอตลอด
  var itemModelStr = String(item.model || '').trim();
  var rowModelStr = String(rowModel || '').trim();
  var itemModelMeaningful = !!itemModelStr && itemModelStr !== '-';
  var rowModelMeaningful = !!rowModelStr && rowModelStr !== '-';
  var modelMatch = (!itemModelMeaningful || !rowModelMeaningful) ? true : (rowModelStr === itemModelStr);
  var hasNo = item.partNo !== undefined && String(item.partNo) !== '';
  var noMatch = hasNo && String(rowNo) === String(item.partNo);
  return (noMatch && modelMatch && (!item.partName || nameMatch)) || (nameMatch && modelMatch);
}

function findStockSheetNameForLogItem(item) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  for (var c = 0; c < STOCK_LOCATION_SHEETS.length; c += 1) {
    var name = STOCK_LOCATION_SHEETS[c];
    var sheet = spreadsheet.getSheetByName(name);
    if (!sheet) continue;
    var data = sheet.getDataRange().getValues();
    if (!data.length || data.length <= 1) continue;
    var headerRowIndex = findHeaderRowIndex(data);
    var map = buildHeaderIndexMap(data[headerRowIndex]);
    var rows = data.slice(headerRowIndex + 1);
    for (var i = 0; i < rows.length; i += 1) {
      if (logItemMatchesStockRow(rows[i], map, item)) return name;
    }
  }
  return '';
}

// แยก marker 'RETURN_OF:<เวลา>|<ชื่อ>[|q=<จำนวน>]' → { key: 'เวลา|ชื่อ', q } (marker รุ่นเก่าไม่มี q → q = null)
function parseLogReturnMarker(remark) {
  var text = String(remark || '');
  var at = text.indexOf(LOG_RETURN_MARKER);
  if (at === -1) return null;
  var body = text.slice(at + LOG_RETURN_MARKER.length).split(' | ')[0].trim();
  if (!body) return null;
  var m = body.match(/^(.*)\|q=(\d+(?:\.\d+)?)$/);
  return m ? { key: m[1], q: Number(m[2]) } : { key: body, q: null };
}
// จำนวนแถวต้นทาง (ไม่ใช่แถว Return) ที่เวลา+ชื่อ+จำนวนเหมือนกัน
function countLogOriginalsLike(data, headerMap, ts, name, absQty) {
  var tsIdx = headerMap['timestamp'], nameIdx = headerMap['partname'], qtyIdx = headerMap['qty'], reasonIdx = headerMap['reason'];
  var n = 0;
  for (var r = 1; r < data.length; r += 1) {
    if (reasonIdx !== undefined && String(data[r][reasonIdx] || '').trim() === 'Return') continue;
    if (normalizeLogTimestamp(data[r][tsIdx]) !== ts) continue;
    if (String(data[r][nameIdx] || '').trim() !== name) continue;
    if (Math.abs(Number(data[r][qtyIdx]) || 0) !== absQty) continue;
    n += 1;
  }
  return n;
}
// จำนวนแถวที่ถูกคืนไปแล้วในกลุ่มนี้ — marker รุ่นเก่า (ไม่มีจำนวน) นับเป็นคืนไปแล้ว 1 แถวของกลุ่ม
function countLogRowsReturnedFor(data, headerMap, ts, name, absQty) {
  var remarkIdx = headerMap['reasonremark'];
  var key = ts + '|' + name;
  var n = 0;
  for (var r = 1; r < data.length; r += 1) {
    var mk = parseLogReturnMarker(data[r][remarkIdx]);
    if (!mk || mk.key !== key) continue;
    if (mk.q === null || mk.q === absQty) n += 1;
  }
  return n;
}

function returnLogEntry(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return returnLogEntryUnlocked(payload);
  } finally {
    lock.releaseLock();
  }
}

// หาแถว Log จาก timestamp+partName แทนเลขลำดับ "no" — ใช้ตอนเรียกคืนจากหน้าอื่นที่
// ไม่มีเลข "no" ของ Log ให้ใช้ (เช่น ทะเบียนชิ้น ที่รู้แค่ timestamp ตอนออกเลขกับชื่ออะไหล่)
function findLogRowIndexByTimestampAndName(data, timestamp, partName) {
  var headerMap = buildHeaderIndexMap(data[0] || []);
  var tsIdx = headerMap['timestamp'];
  var nameIdx = headerMap['partname'];
  if (tsIdx === undefined) return 0;
  var wantName = String(partName || '').trim();
  for (var i = 1; i < data.length; i += 1) {
    if (!logTimestampsMatch(timestamp, data[i][tsIdx])) continue;
    if (wantName && nameIdx !== undefined && String(data[i][nameIdx] || '').trim() !== wantName) continue;
    return i + 1; // สอดคล้องกับความหมายของ "no": แถวข้อมูลแรก (data[1]) คือ no=1 → rowIndex=2
  }
  return 0;
}

function returnLogEntryUnlocked(payload) {
  var user = requireAdminUser({ authToken: payload.authToken });
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var historySheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.writeSheetName);
  ensureLogSheetHeaders(historySheet);
  var data = historySheet.getDataRange().getValues();

  var no = Number(payload.no);
  var rowIndex;
  if (no && no > 0) {
    rowIndex = no + 1; // แถว 1 คือ header
    if (rowIndex > historySheet.getLastRow()) throw new Error('ไม่พบรายการที่จะคืน (แถวอาจถูกลบไปแล้ว)');
  } else {
    // ไม่มี "no" มาด้วย (เรียกจากทะเบียนชิ้น) — หาแถวจาก timestamp+partName แทน
    rowIndex = findLogRowIndexByTimestampAndName(data, payload.timestamp, payload.partName);
    if (!rowIndex) throw new Error('ไม่พบรายการเบิกต้นทางในประวัติ Log กรุณาคืนจากหน้า Log แทน');
    no = rowIndex - 1;
  }

  var headerMap = buildHeaderIndexMap(data[0] || []);
  var row = data[rowIndex - 1] || [];
  function cell(keys, fallback) {
    for (var i = 0; i < keys.length; i += 1) {
      var idx = headerMap[keys[i]];
      if (idx !== undefined) return row[idx];
    }
    return fallback;
  }

  var originalTs = normalizeLogTimestamp(cell(['timestamp'], ''));
  var originalName = String(cell(['partname'], '')).trim();
  // race guard เหมือน deleteLogEntry — กันกรณีมีแถวถูกเพิ่ม/ลบสลับตำแหน่งไปแล้ว
  var expectedName = String(payload.partName || '').trim();
  if (!logTimestampsMatch(payload.timestamp, cell(['timestamp'], ''))) {
    throw new Error('ข้อมูล Log มีการเปลี่ยนแปลงตั้งแต่โหลดหน้านี้ (เวลาไม่ตรงกับแถวนี้) กรุณารีเฟรชแล้วลองใหม่');
  }
  if (expectedName && expectedName !== originalName) {
    throw new Error('ข้อมูล Log มีการเปลี่ยนแปลงตั้งแต่โหลดหน้านี้ (ชื่ออะไหล่ไม่ตรงกับแถวนี้) กรุณารีเฟรชแล้วลองใหม่');
  }

  var signedQty = Number(cell(['qty'], 0));
  if (!signedQty) throw new Error('รายการนี้ไม่มีจำนวน จึงคืนไม่ได้');

  // marker ระบุจำนวนด้วย (|q=) — แถวที่เวลา+ชื่อเหมือนกันเป๊ะ (เช่น รับเข้าเบิ้ล 3 แถวนาทีเดียวกัน)
  // ต้องคืนได้ทีละแถว เดิม marker มีแค่ เวลา|ชื่อ คืน 1 แถวแล้วทุกแถวที่หน้าตาเหมือนกันขึ้น "คืนแล้ว" หมด
  var absQty = Math.abs(signedQty);
  var marker = LOG_RETURN_MARKER + originalTs + '|' + originalName + '|q=' + absQty;
  var remarkIdx = headerMap['reasonremark'];
  if (String(cell(['reason'], '')).trim() === 'Return') {
    throw new Error('แถวนี้เป็นรายการคืนอยู่แล้ว จึงคืนซ้ำไม่ได้');
  }
  if (remarkIdx !== undefined && countLogRowsReturnedFor(data, headerMap, originalTs, originalName, absQty) >=
      countLogOriginalsLike(data, headerMap, originalTs, originalName, absQty)) {
    throw new Error('รายการนี้ถูกคืนไปแล้ว (ดูแถว Return ในประวัติ)');
  }

  var item = {
    partNo: cell(['partno'], ''),
    partName: originalName,
    model: cell(['model'], '')
  };
  var sheetName = findStockSheetNameForLogItem(item);
  if (!sheetName) {
    throw new Error('ไม่พบอะไหล่ "' + originalName + '" ในชีทสต็อกแล้ว จึงคืนสต็อกอัตโนมัติไม่ได้ กรุณาแก้ยอดในชีทเอง');
  }

  // qty ใน Log เป็นค่าที่มีเครื่องหมาย (Output = ติดลบ) — คืนคือทำรายการตรงข้าม
  var reverseType = signedQty < 0 ? 'Input' : 'Output';
  var reversePayload = {
    partNo: item.partNo,
    type: reverseType,
    process: cell(['process'], '') || '-',
    category: cell(['category'], '') || 'General',
    partName: originalName,
    model: item.model || '-',
    brand: cell(['brand'], '') || '-',
    qty: Math.abs(signedQty),
    unit: cell(['unit'], '') || 'PCS',
    by: user.username,
    reason: 'Return',
    reasonRemark: marker + ' | คืนรายการโดย ' + user.username,
    machine: cell(['machine'], ''),
    sheetName: sheetName,
    // การคืนไม่ใช่การซื้อเข้า และไม่ใช่การเบิกใหม่ — ต้องไม่ไปแตะ 2 ระบบนี้
    skipPurchaseHistory: true,
    skipPartTags: true
  };

  var result;
  try {
    result = processTransactionUnlocked(reversePayload);
  } catch (err) {
    var message = err && err.message ? err.message : String(err || '');
    if (message.indexOf('สต็อกไม่พอ') > -1) {
      throw new Error('คืนรายการนี้ไม่ได้: ต้องหักสต็อกออก ' + Math.abs(signedQty) +
        ' แต่ของคงเหลือไม่พอ (อาจมีคนเบิกไปหลังจากรายการนี้แล้ว) กรุณาตรวจยอดก่อน');
    }
    throw err;
  }

  // คืนแล้วต้องลบเลขประจำชิ้นที่ออกจากรายการนี้ทิ้งด้วย ไม่งั้นจะเหลือเลขค้างชี้ไปยัง
  // การเบิกที่ถูกยกเลิกไปแล้ว และเลขนั้นจะถูกกินไปเปล่าๆ — ลบแล้วเบิกใหม่จะได้เลขเดิมคืน
  var removedTags = deletePartTagsForLogEntry(originalTs, originalName);
  // คืนรายการรับเข้า → ยกเลิกใบรับของที่ผูกอยู่ และหักยอดรับใน PR กลับ ให้ยอดค้างรับถูกต้อง
  var reversedReceipt = signedQty > 0 ? reversePrGoodsReceiptForLog(originalTs, originalName, user.username) : null;

  return {
    status: 'success',
    returned_no: no,
    reverse_type: reverseType,
    qty: Math.abs(signedQty),
    sheet: sheetName,
    stockBefore: result.stockBefore,
    stockAfter: result.stockAfter,
    removed_tags: removedTags,
    reversed_receipt: reversedReceipt
  };
}

// =============================
// ของใหม่เข้า (New Arrival) — เก็บเวลารับเข้าล่าสุดต่อรายการ
// =============================
// หน้า Stock ใช้ค่านี้ทำไฮไลต์ "ของใหม่" ให้ช่างเห็นตอนเลื่อนหา แล้วหายเองเมื่อครบ 7 วัน
// เก็บเป็นคอลัมน์ในชีทอะไหล่ (ไม่ใช่คำนวณจาก Log ตอนอ่าน) เพราะหน้า Stock โหลดถี่
// และ Log มีเป็นพันแถว — ดึงมาคำนวณทุกครั้งจะช้าเกินรับได้
var NEW_ARRIVAL_HEADER = 'Last Received At';
var NEW_ARRIVAL_ALIASES = ['lastreceivedat', 'lastreceived', 'receivedat', 'newarrivalat'];
// กรอบ "ของใหม่" 7 วัน — ต้องตรงกับ NEW_ARRIVAL_WINDOW_DAYS ฝั่ง index.html
// (ฝั่งหน้าเว็บเป็นคนตัดสินว่าจะขึ้นป้ายไหม ตัวนี้ไว้กันคนแก้แล้วลืมแก้อีกฝั่ง)
var NEW_ARRIVAL_WINDOW_DAYS = 7;

// คืน index คอลัมน์ Last Received At ของชีทอะไหล่ (สร้างให้ถ้ายังไม่มี)
// รับ headers/map/headerRowIndex ของ processTransaction มาตรงๆ เพราะที่นั่นอ่านชีทไว้แล้ว
function ensureLastReceivedColumn(sheet, headers, map, headerRowIndex) {
  for (var i = 0; i < NEW_ARRIVAL_ALIASES.length; i += 1) {
    if (map[NEW_ARRIVAL_ALIASES[i]] !== undefined) return map[NEW_ARRIVAL_ALIASES[i]];
  }
  var newColIndex = headers.length;
  sheet.getRange(headerRowIndex + 1, newColIndex + 1).setValue(NEW_ARRIVAL_HEADER);
  headers.push(NEW_ARRIVAL_HEADER);
  map[normalizeHeaderName(NEW_ARRIVAL_HEADER)] = newColIndex;
  return newColIndex;
}

// ประทับเวลารับเข้าล่าสุดลงแถวอะไหล่
function stampLastReceivedAt(sheet, headers, map, headerRowIndex, sheetRowNumber, timestamp) {
  try {
    var col = ensureLastReceivedColumn(sheet, headers, map, headerRowIndex);
    sheet.getRange(sheetRowNumber, col + 1).setValue(timestamp);
    return true;
  } catch (err) {
    // ประทับเวลาไม่สำเร็จต้องไม่ทำให้การรับเข้าล้มทั้งรายการ — สต็อกสำคัญกว่าไฮไลต์
    Logger.log('stampLastReceivedAt warning: ' + (err && err.message ? err.message : err));
    return false;
  }
}

function processTransaction(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // กันรับเข้า/เบิกเบิ้ล: หน้าเว็บแนบ clientTxnId มากับทุกการกดบันทึก และส่ง id เดิมซ้ำเมื่อเป็นรายการเดิม
    // (เน็ตสะดุด → ขึ้น "ไม่สำเร็จ" ทั้งที่ server บันทึกไปแล้ว → ผู้ใช้กดซ้ำ / ระบบสลับช่องทางส่งซ้ำเอง)
    // เจอ id ที่เคยบันทึกสำเร็จแล้ว = ตอบผลเดิมกลับไป ไม่แตะสต็อก/Log อีก — ตรวจภายใต้ lock จึงกันคำขอที่มาพร้อมกันได้ด้วย
    var clientTxnId = normalizeClientTxnId(payload && payload.clientTxnId);
    var txnFingerprint = clientTxnId ? transactionDedupeFingerprint(payload) : '';
    if (clientTxnId) {
      var prior = readTransactionDedupe(clientTxnId, txnFingerprint);
      if (prior) {
        Logger.log('processTransaction duplicate suppressed: ' + clientTxnId);
        prior.duplicate = true;
        return prior;
      }
    }
    var result = processTransactionUnlocked(payload);
    if (clientTxnId && result && result.status === 'success') rememberTransactionDedupe(clientTxnId, txnFingerprint, result);
    return result;
  } finally {
    lock.releaseLock();
  }
}

// id จากหน้าเว็บ — รับเฉพาะตัวอักษรปลอดภัย ยาวไม่เกิน 80 ตัว (ใช้เป็นคีย์ cache)
function normalizeClientTxnId(raw) {
  var id = String(raw || '').trim();
  if (!id || id.length > 80 || !/^[A-Za-z0-9_-]+$/.test(id)) return '';
  return id;
}
// ผูก id กับเนื้อรายการ — id เดิมแต่คนละอะไหล่/คนละจำนวน (ไม่ควรเกิด) ให้ถือเป็นรายการใหม่ ไม่ตอบผลเก่าผิดตัว
function transactionDedupeFingerprint(payload) {
  var p = payload || {};
  var isOut = String(p.type || '').indexOf('Output') > -1;
  return [isOut ? 'OUT' : 'IN', String(p.sheetName || p.sheet || '').trim(), String(p.partNo || '').trim(),
    String(p.partName || '').trim(), String(p.model || '').trim(), Math.abs(Number(p.qty) || 0)].join('|');
}
var TRANSACTION_DEDUPE_TTL_SECONDS = 21600; // 6 ชม. (สูงสุดของ CacheService) — ครอบคลุมการกดซ้ำ/ส่งซ้ำทุกกรณีจริง
function readTransactionDedupe(clientTxnId, fingerprint) {
  try {
    var raw = CacheService.getScriptCache().get('txn_done::' + clientTxnId);
    if (!raw) return null;
    var saved = JSON.parse(raw);
    if (!saved || saved.fp !== fingerprint || !saved.result) return null;
    return saved.result;
  } catch (err) {
    Logger.log('readTransactionDedupe warning: ' + (err && err.message ? err.message : err));
    return null;
  }
}
function rememberTransactionDedupe(clientTxnId, fingerprint, result) {
  try {
    CacheService.getScriptCache().put('txn_done::' + clientTxnId, JSON.stringify({ fp: fingerprint, result: result }), TRANSACTION_DEDUPE_TTL_SECONDS);
  } catch (err) {
    Logger.log('rememberTransactionDedupe warning: ' + (err && err.message ? err.message : err));
  }
}

// ตรวจสอบวันเวลาที่ผู้ใช้ระบุมาสำหรับ "ลงรายการย้อนหลัง" — ต้องเป็นรูปแบบ "yyyy-MM-dd HH:mm:ss"
// และไม่เกินเวลาปัจจุบัน (กันพิมพ์ผิดเป็นอนาคต) ไม่งั้นถือว่าไม่ได้ระบุ ใช้เวลาปัจจุบันแทน
function resolveTxnTimestamp(rawTxnDate) {
  var now = new Date();
  var nowFormatted = Utilities.formatDate(now, "Asia/Bangkok", "yyyy-MM-dd HH:mm:ss");
  var raw = String(rawTxnDate || '').trim();
  if (!raw) return nowFormatted;
  var match = raw.match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})$/);
  if (!match) return nowFormatted;
  var year = Number(match[1]), month = Number(match[2]), day = Number(match[3]);
  var hour = Number(match[4]), minute = Number(match[5]), second = Number(match[6]);
  if (month < 1 || month > 12 || day < 1 || day > 31 || hour > 23 || minute > 59 || second > 59) return nowFormatted;
  // เทียบแบบ string ตรงๆ ได้เพราะ format เดียวกันเรียงลำดับได้ (yyyy-MM-dd HH:mm:ss)
  if (raw > nowFormatted) return nowFormatted;
  return raw;
}

function processTransactionUnlocked(payload) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var historySheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.writeSheetName);
  var resolvedSheetName = resolveReadSheetName({ sheet: payload.sheetName });
  var mainSheet = ensureSheetWithTemplate(spreadsheet, resolvedSheetName);

  ensureLogSheetHeaders(historySheet);
  if (!payload.partName || !payload.qty) throw new Error('ต้องมี partName และ qty');

  var qty = Number(payload.qty);
  if (!qty || qty <= 0) throw new Error('qty ต้องมากกว่า 0');

  var signedQty = qty;
  if (payload.type && String(payload.type).indexOf('Output') > -1) signedQty = -Math.abs(qty);
  else signedQty = Math.abs(qty);

  var mainData = mainSheet.getDataRange().getValues();
  if (!mainData.length || mainData.length <= 1) throw new Error('ยังไม่มีข้อมูลอะไหล่ในชีท ' + resolvedSheetName);

  var headerRowIndex = findHeaderRowIndex(mainData);
  var headers = mainData[headerRowIndex];
  var map = buildHeaderIndexMap(headers);
  var rows = mainData.slice(headerRowIndex + 1);

  var stockCol = map.stockqty !== undefined ? map.stockqty : (map.qtystock !== undefined ? map.qtystock : (map.qoh !== undefined ? map.qoh : map.stock));
  var minCol = map.min;
  var needPoCol = map.needtopo !== undefined ? map.needtopo : map.needpo;

  if (stockCol === undefined) throw new Error('ไม่พบคอลัมน์ stock/stock qty');

  var targetIndex = -1;
  for (var i = 0; i < rows.length; i += 1) {
    var row = rows[i];
    var rowNo = pickRowValue(row, map, ['no'], '');
    var rowName = pickRowValue(row, map, ['namedescriptions', 'name', 'description', 'partname', 'jrpartname', 'jrpartnameolderp'], '');
    var rowModel = pickRowValue(row, map, ['model', 'codeno', 'jrcodeno'], '');
    var noMatch = payload.partNo !== undefined && String(rowNo) === String(payload.partNo);
    var nameMatch = String(rowName) === String(payload.partName);
    // "-" คือค่า placeholder ที่ฝั่ง client ใส่ให้เวลาไม่มีรุ่น (item.model || '-') ไม่ใช่รุ่นจริง
    // ถ้าฝั่งใดฝั่งหนึ่งไม่มีรุ่นที่มีความหมาย (ว่าง/"-") ให้ข้ามการเทียบรุ่นไปเลย ไม่งั้นอะไหล่ที่ไม่มีรุ่น
    // จะ match ไม่ได้ตลอด (rowModel ว่างจริงในชีท แต่ payload.model ถูกเติมเป็น "-" มา)
    var payloadModelStr = String(payload.model || '').trim();
    var rowModelStr = String(rowModel || '').trim();
    var payloadModelMeaningful = !!payloadModelStr && payloadModelStr !== '-';
    var rowModelMeaningful = !!rowModelStr && rowModelStr !== '-';
    var modelMatch = (!payloadModelMeaningful || !rowModelMeaningful) ? true : (rowModelStr === payloadModelStr);
    var strictNoMatch = noMatch && modelMatch && (!payload.partName || nameMatch);
    if (strictNoMatch || (nameMatch && modelMatch)) {
      targetIndex = i;
      break;
    }
  }

  if (targetIndex === -1) throw new Error('ไม่พบอะไหล่ที่ต้องการเบิก/คืนในชีทหลัก');

  var targetRow = rows[targetIndex];
  var isReceiveTransaction = !(payload.type && String(payload.type).indexOf('Output') > -1);
  if (isReceiveTransaction) {
    if (payload.authToken) payload.by = getSessionUser({ authToken: payload.authToken }).user.username;
    var masterLine = pickRowValue(targetRow, map, ['line', 'linearea', 'area', 'process', 'mainline'], '');
    if (String(masterLine || '').trim()) payload.process = String(masterLine).trim();
    payload.type = 'Input';
  }
  var stockBefore = Number(targetRow[stockCol]) || 0;
  var stockAfter = stockBefore + signedQty;
  if (stockAfter < 0) throw new Error('สต็อกไม่พอสำหรับการเบิกออก');

  // ตรวจเลขประจำชิ้นก่อนแตะ stock — ถ้าเลขผิดต้องล้มทั้งรายการตั้งแต่ยังไม่เขียนอะไรลงชีท
  // (ถ้าไปตรวจตอนสร้างแท็กท้ายฟังก์ชัน stock จะถูกตัดไปแล้วแต่แท็กไม่ออก ข้อมูลเพี้ยน)
  if (signedQty < 0 && !payload.skipPartTags) {
    validatePartTagNosForIssue(payload, Math.abs(signedQty));
  }
  // รับเข้าของจริง (ไม่ใช่คืนรายการ/ปรับยอดนับสต็อก) — ตรวจ PR ที่เลือกก่อนแตะสต็อกเช่นกัน
  var prReceipt = (signedQty > 0 && !payload.skipPurchaseHistory) ? resolvePrReceiptForTransaction(payload) : null;

  var sheetRowNumber = headerRowIndex + 2 + targetIndex;
  mainSheet.getRange(sheetRowNumber, stockCol + 1).setValue(stockAfter);

  if (needPoCol !== undefined) {
    var minValue = minCol !== undefined ? Number(targetRow[minCol]) || 0 : 0;
    var needPoValue = Math.max(minValue - stockAfter, 0);
    mainSheet.getRange(sheetRowNumber, needPoCol + 1).setValue(needPoValue);
  }

  // คำนวณเวลาครั้งเดียวแล้วใช้ร่วมกับเลขประจำชิ้น เพื่อให้ผูกแถว Log กับ PartTags หากันได้
  // (ถ้าต่างคนต่างเรียก new Date() อาจคลาดกัน 1 วินาที แล้วตอนคืนรายการจะหาเลขไม่เจอ)
  // รองรับลงรายการเบิกย้อนหลัง: ถ้า payload.txnDate ถูกส่งมาและอยู่ในรูปแบบ/ช่วงเวลาที่ถูกต้อง (ไม่เกินเวลาปัจจุบัน)
  // จะใช้ค่านั้นแทนเวลาปัจจุบัน เพื่อให้การ์ดค่าซ่อมสรุปยอดตรงกับเดือนที่เบิกจริง
  var txnTimestamp = resolveTxnTimestamp(payload.txnDate);
  historySheet.appendRow([
    txnTimestamp,
    payload.type || 'Input',
    payload.process || '-',
    payload.category || 'General',
    payload.partName,
    payload.model || '-',
    payload.brand || '-',
    signedQty,
    payload.unit || 'PCS',
    payload.by || 'Unknown',
    payload.partNo || '',
    stockBefore,
    stockAfter,
    payload.reason || '',
    payload.reasonRemark || '',
    payload.machine || ''
  ]);

  // รับเข้าของจริง (ไม่ใช่การคืนของที่เบิกไป) → ประทับเวลาไว้ให้หน้า Stock ขึ้นป้าย "ของใหม่"
  if (signedQty > 0 && !payload.skipPurchaseHistory) {
    stampLastReceivedAt(mainSheet, headers, map, headerRowIndex, sheetRowNumber, txnTimestamp);
  }

  var purchaseHistorySync = null;
  var goodsReceipt = null;
  // ระบบ PR → GR: บันทึกใบรับของผูกกับ PR ที่เลือก (ไม่ไปเดาตัดยอด Purchase History แล้ว)
  // ตรวจ PR ผ่านไปแล้วก่อนแตะสต็อก — ถ้ามาพังตอนเขียนใบรับของ ห้าม throw เพราะสต็อก+Log ถูกเขียนไปแล้ว
  // ผู้ใช้จะกดซ้ำแล้วรับเข้าเบิ้ล ให้ส่งคำเตือนกลับไปแทน (Admin ตามแก้ยอดใน PR ได้)
  var goodsReceiptError = '';
  if (prReceipt && prReceipt.mode !== 'LEGACY') {
    try {
      goodsReceipt = postPrGoodsReceipt(prReceipt, payload, signedQty, txnTimestamp, resolvedSheetName);
    } catch (grErr) {
      goodsReceiptError = grErr && grErr.message ? grErr.message : String(grErr);
      Logger.log('processTransaction GoodsReceipt warning: ' + goodsReceiptError);
    }
  }
  // skipPurchaseHistory: ใช้ตอน "คืนรายการ" (returnLogEntry) — การคืนของที่เบิกไปจะกลายเป็น
  // Input ซึ่งปกติจะไปสร้าง Purchase History ให้ ทั้งที่ไม่ได้ซื้อของเข้ามาจริง
  if (prReceipt && prReceipt.mode === 'LEGACY') {
    try {
      var transactionUser = payload.authToken ? getSessionUser({ authToken: payload.authToken }).user.username : (payload.by || '');
      purchaseHistorySync = syncPurchaseHistoryOnReceive(payload, transactionUser);
    } catch (historyErr) {
      Logger.log('processTransaction PurchaseHistory warning: ' + (historyErr && historyErr.message ? historyErr.message : historyErr));
    }
  }

  // 🏷️ เบิกออก + อยู่ในกลุ่มแท็กที่ active → ออกเลขประจำชิ้นให้ 1 เลขต่อ 1 ชิ้น
  // skipPartTags: ใช้ตอน "คืนรายการ" ของที่รับเข้า — จะกลายเป็น Output ซึ่งไม่ควรออกเลขใหม่
  var partTagResult = { tags: [], required: false, skipped_reason: '' };
  if (signedQty < 0 && !payload.skipPartTags) {
    var issuedBy = payload.by || '';
    try {
      if (payload.authToken) issuedBy = getSessionUser({ authToken: payload.authToken }).user.username;
    } catch (userErr) {
      Logger.log('processTransaction partTag user warning: ' + (userErr && userErr.message ? userErr.message : userErr));
    }
    partTagResult = createPartTagsForIssue(payload, issuedBy, Math.abs(signedQty), txnTimestamp);
  }

  invalidateSparePartsLiteCache(resolvedSheetName);

  return {
    status: 'success',
    stockBefore: stockBefore,
    stockAfter: stockAfter,
    qty: signedQty,
    purchaseHistorySync: purchaseHistorySync,
    goodsReceipt: goodsReceipt,
    goodsReceiptError: goodsReceiptError,
    part_tags: partTagResult.tags,
    part_tag_required: partTagResult.required,
    part_tag_warning: partTagResult.skipped_reason
  };
}


function resolveReadSheetName(source) {
  var candidate = source && source.sheet ? String(source.sheet).trim() : '';
  return candidate || SPARE_APP_CONFIG.readSheetName;
}

function getMainSheetContext(sheetName) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureSheetWithTemplate(spreadsheet, sheetName);

  var data = sheet.getDataRange().getValues();
  if (!data.length) {
    var headers = getTemplateHeaders(spreadsheet);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    data = sheet.getDataRange().getValues();
  }

  var headerRowIndex = findHeaderRowIndex(data);
  var headers = data[headerRowIndex];
  var rows = data.slice(headerRowIndex + 1);
  var map = buildHeaderIndexMap(headers);

  return {
    sheet: sheet,
    data: data,
    headerRowIndex: headerRowIndex,
    headers: headers,
    rows: rows,
    map: map
  };
}

function ensureColumnInContext(ctx, headerLabel, aliases) {
  var aliasList = aliases || [normalizeHeaderName(headerLabel)];
  for (var i = 0; i < aliasList.length; i += 1) {
    if (ctx.map[aliasList[i]] !== undefined) return ctx.map[aliasList[i]];
  }

  var newColIndex = ctx.headers.length;
  ctx.sheet.getRange(ctx.headerRowIndex + 1, newColIndex + 1).setValue(headerLabel);
  ctx.headers.push(headerLabel);
  ctx.map = buildHeaderIndexMap(ctx.headers);
  ctx.rows = ctx.rows.map(function(row) {
    row.push('');
    return row;
  });
  return newColIndex;
}

function getOrCreateChildFolder(parent, name) {
  var folders = parent.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : parent.createFolder(name);
}

// โครงสร้างโฟลเดอร์ใน Drive: ไลน์ > "ชื่อรายการ (Model)" > ชื่อไฟล์รูป
// ตั้งชื่อโฟลเดอร์จากชื่อรายการเป็นหลักเพื่อให้ค้นหาใน Drive ได้ตรงๆ (ห้ามใช้ item-1/2/3
// ที่ไล่หาไม่ได้ว่าเป็นของชิ้นไหน) — ถ้าไม่มีชื่อ fallback เป็น Model แล้วค่อยเป็น item-{itemId}
function getUploadTargetFolder(line, itemId, imageType, model, itemName) {
  var root = DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID);
  var safeLine = String(line || '').trim() || 'UnknownLine';
  var safeItemId = String(itemId || '').trim() || 'UNKNOWN';
  var name = String(itemName || '').trim();
  var modelTxt = String(model || '').trim();
  var segmentRaw = name ? (modelTxt ? name + ' (' + modelTxt + ')' : name) : modelTxt;
  var safeSegment = sanitizeDrivePathSegment(segmentRaw, 'item-' + safeItemId);

  var lineFolder = getOrCreateChildFolder(root, safeLine);
  var itemFolder = getOrCreateChildFolder(lineFolder, safeSegment);

  return {
    folder: itemFolder,
    drivePath: safeLine + '/' + safeSegment + '/'
  };
}

function getDataUrlMimeType(dataUrl) {
  var m = String(dataUrl || '').match(/^data:([^;]+);base64,/i);
  return m ? m[1].toLowerCase() : '';
}

function uploadImageToDrive(payload) {
  payload = payload || {};
  if (!payload.itemId && !payload.no && !payload.dataUrl && !payload.fileBase64) {
    throw new Error('uploadImageToDrive ต้องรับ payload เช่น { itemId, line, imageType/kind, dataUrl }');
  }

  var itemId = String(payload.itemId || payload.no || '').trim();
  var line = String(payload.line || payload.mainLine || '').trim();
  var model = String(payload.model || payload.partNo || payload.part_no || '').trim();
  var itemName = String(payload.itemName || payload.name || '').trim();
  var kind = String(payload.kind || payload.imageType || 'main').toLowerCase();
  var dataUrl = String(payload.dataUrl || payload.fileBase64 || '');
  if (!itemId) throw new Error('ต้องมี itemId');
  if (!dataUrl) throw new Error('ไม่พบข้อมูลไฟล์');
  if (kind !== 'main' && kind !== 'install') throw new Error('kind ต้องเป็น main หรือ install');

  var mimeType = getDataUrlMimeType(dataUrl);
  if (!mimeType) throw new Error('รูปแบบไฟล์ไม่ถูกต้อง');
  var allowed = { 'image/jpeg': true, 'image/png': true, 'image/webp': true };
  if (!allowed[mimeType]) throw new Error('รองรับเฉพาะ jpg, png, webp');

  var base64Content = dataUrl.split(',')[1] || '';
  var bytes = Utilities.base64Decode(base64Content);
  var ext = mimeType === 'image/png' ? 'png' : (mimeType === 'image/webp' ? 'webp' : 'jpg');
  // ใส่ itemId ไว้ในชื่อไฟล์เสมอ เพราะตอนนี้หลายรายการที่ Model เดียวกันจะแชร์โฟลเดอร์เดียวกัน
  // (โครงสร้างใหม่ ไลน์ > Model > ไฟล์ ไม่มีโฟลเดอร์แยกราย item แล้ว) ต้องกันชื่อไฟล์ชนกัน/
  // archive ผิดรายการ
  var namePrefix = kind + '-' + sanitizeDrivePathSegment(itemId, 'UNKNOWN') + '-';
  var fileName = namePrefix + Date.now() + '.' + ext;
  var blob = Utilities.newBlob(bytes, mimeType, fileName);

  var target = getUploadTargetFolder(line, itemId, kind, model, itemName);
  var folder = target.folder;

  // ย้ายรูปเก่าไป _archive แทนที่จะ Trash (ป้องกันรูปหายถาวร) — กรองด้วย namePrefix เท่านั้น
  // เพราะโฟลเดอร์นี้อาจมีรูปของรายการอื่น (Model เดียวกัน) หรือรูปอีก kind ปนอยู่ด้วย
  var archiveFolderName = '_archive';
  var existing = folder.getFiles();
  var hasOldFiles = false;
  var oldFiles = [];
  while (existing.hasNext()) {
    var f = existing.next();
    if (!f.isTrashed() && f.getName().indexOf(namePrefix) === 0) { oldFiles.push(f); hasOldFiles = true; }
  }
  if (hasOldFiles) {
    try {
      var archiveFolder = getOrCreateChildFolder(folder, archiveFolderName);
      for (var oi = 0; oi < oldFiles.length; oi++) {
        oldFiles[oi].moveTo(archiveFolder);
      }
    } catch (archiveErr) {
      Logger.log('archive warning: ' + (archiveErr && archiveErr.message ? archiveErr.message : archiveErr));
      // ถ้า archive ไม่ได้ ไม่ลบ ปล่อยทับไปก็ได้
    }
  }

  var file = null;
  var createErr = null;
  var maxCreateAttempts = 3;
  for (var attempt = 0; attempt < maxCreateAttempts; attempt += 1) {
    try {
      file = folder.createFile(blob);
      createErr = null;
      break;
    } catch (err) {
      createErr = err;
      if (attempt < maxCreateAttempts - 1) Utilities.sleep(250 * (attempt + 1));
    }
  }
  if (!file) {
    throw new Error('DRIVE_SERVICE_ERROR: ไม่สามารถสร้างไฟล์ใน Google Drive ได้ (' + (createErr && createErr.message ? createErr.message : 'unknown') + ')');
  }
  var sharingWarning = '';
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {
    sharingWarning = shareErr && shareErr.message ? String(shareErr.message) : String(shareErr);
    Logger.log('setSharing warning: ' + sharingWarning);
  }

  return {
    ok: true,
    status: 'success',
    itemId: itemId,
    kind: kind,
    fileId: file.getId(),
    // thumbnail endpoint เป็น URL หลัก — uc?export=view จะ redirect ไป lh3.googleusercontent
    // ที่ต้องล็อกอิน Google ทำให้รูปไม่ขึ้นบนเว็บสาธารณะ/ค้าง pending
    imageUrl: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200',
    viewUrl: 'https://drive.google.com/file/d/' + file.getId() + '/view',
    directUrl: 'https://drive.google.com/uc?export=view&id=' + file.getId(),
    drivePath: target.drivePath,
    warning: sharingWarning
  };
}


function sanitizeDrivePathSegment(value, fallbackValue) {
  var fallback = fallbackValue === undefined ? 'Unknown' : String(fallbackValue || '');
  var text = String(value || '').trim();
  if (!text) text = fallback;
  text = text
    .replace(/&/g, '_')
    .replace(/[\\/:*?"<>|#%{}~]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
  return text || fallback;
}

function normalizeAttachmentLineFolder(line) {
  var raw = String(line || '').trim();
  var normalized = raw.toLowerCase().replace(/&/g, 'and').replace(/[^a-z0-9]+/g, '');
  if (normalized === 'h9') return 'H9';
  if (normalized === 'arcchute' || normalized === 'arcchut') return 'Arc_Chute';
  if (normalized === 'coilwinding') return 'Coil_Winding';
  if (normalized === 'lugscrew' || normalized === 'lugandscrew') return 'Lug_Screw';
  return sanitizeDrivePathSegment(raw, 'Unknown_Line');
}

function getAttachmentKindFolderName(kind) {
  var normalized = String(kind || '').toLowerCase();
  var folderNameMap = {
    photo: 'Photos',
    photos: 'Photos',
    drawing: 'Drawings',
    drawings: 'Drawings',
    datasheet: 'Datasheets',
    datasheets: 'Datasheets',
    quotation: 'Quotations',
    quotations: 'Quotations'
  };
  var folderName = folderNameMap[normalized];
  if (!folderName) throw new Error('ชนิดไฟล์แนบไม่ถูกต้อง');
  return folderName;
}

function buildAttachmentPartFolderName(payload, itemId, itemName) {
  var modelOrPartNo = String(payload.model || payload.partNo || payload.part_no || itemId || '').trim();
  if (!modelOrPartNo) throw new Error('ต้องมี Part ID หรือ Model/Part No. สำหรับจัดเก็บ Drawing');
  var base = sanitizeDrivePathSegment(modelOrPartNo, 'UNKNOWN_PART');
  var suffix = sanitizeDrivePathSegment(itemName, '');
  return suffix ? (base + '_' + suffix) : base;
}

function buildAttachmentStoredFileName(kind, payload, itemId, originalName) {
  var ext = getFileExtensionFromName(originalName);
  var modelOrPartNo = String(payload.model || payload.partNo || payload.part_no || itemId || '').trim();
  var base = sanitizeDrivePathSegment(modelOrPartNo, 'UNKNOWN_PART');
  var revision = sanitizeDrivePathSegment(payload.revision || payload.drawingRevision || payload.drawing_revision || payload.rev || '', '');
  var labelMap = { drawing: 'Drawing', drawings: 'Drawing', datasheet: 'Datasheet', datasheets: 'Datasheet', quotation: 'Quotation', quotations: 'Quotation', photo: 'Photo', photos: 'Photo' };
  var label = labelMap[String(kind || '').toLowerCase()] || 'Attachment';
  var fileName = base + '_' + label + (revision ? '_Rev' + revision.replace(/^rev_?/i, '') : '');
  if (ext) fileName += '.' + ext;
  return fileName;
}

function getSparePartsAttachmentFolder(kind, payload) {
  payload = payload || {};
  var folderName = getAttachmentKindFolderName(kind);
  var root = DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID);
  var spareRoot = getOrCreateChildFolder(root, 'SpareParts');
  var kindRoot = getOrCreateChildFolder(spareRoot, folderName);
  var targetFolder = kindRoot;
  var drivePath = 'SpareParts/' + folderName + '/';

  if (folderName === 'Drawings') {
    var lineFolderName = normalizeAttachmentLineFolder(payload.line || payload.mainLine || payload.sourceLine || payload.sheet || payload.sourceSheet || '');
    var partFolderName = buildAttachmentPartFolderName(payload, String(payload.itemId || payload.no || '').trim(), String(payload.itemName || payload.name || '').trim());
    targetFolder = getOrCreateChildFolder(getOrCreateChildFolder(kindRoot, lineFolderName), partFolderName);
    drivePath += lineFolderName + '/' + partFolderName + '/';
  }

  return {
    folder: targetFolder,
    folderName: folderName,
    drivePath: drivePath
  };
}

function getFileExtensionFromName(fileName) {
  var match = String(fileName || '').toLowerCase().match(/\.([a-z0-9]+)$/);
  return match ? match[1] : '';
}

function validateDrawingAttachmentFile(fileName, mimeType) {
  var ext = getFileExtensionFromName(fileName);
  var allowedExt = { pdf: true, dwg: true, dxf: true, jpg: true, jpeg: true, png: true, step: true, stp: true };
  var allowedMime = {
    'application/pdf': true,
    'image/jpeg': true,
    'image/png': true,
    'application/acad': true,
    'application/autocad_dwg': true,
    'application/dwg': true,
    'application/dxf': true,
    'application/octet-stream': true,
    'application/step': true,
    'model/step': true,
    'model/stp': true,
    'text/plain': true,
    'image/vnd.dwg': true,
    'image/vnd.dxf': true
  };
  if (!allowedExt[ext]) throw new Error('รองรับเฉพาะ PDF, DWG, DXF, JPG, PNG, STEP, STP');
  if (mimeType && !allowedMime[String(mimeType || '').toLowerCase()]) {
    Logger.log('validateDrawingAttachmentFile warning unknown mime: ' + mimeType + ' for ' + fileName);
  }
}

function uploadPartAttachmentToDrive(payload) {
  payload = payload || {};
  var kind = String(payload.kind || payload.attachmentType || 'drawing').toLowerCase();
  var itemId = String(payload.itemId || payload.no || '').trim();
  var itemName = String(payload.itemName || payload.name || '').trim();
  var dataUrl = String(payload.dataUrl || payload.fileBase64 || '');
  var originalName = String(payload.fileName || '').trim() || (kind + '-' + Date.now());
  if (!itemId) throw new Error('ต้องมี itemId');
  if (!dataUrl) throw new Error('ไม่พบข้อมูลไฟล์');
  var mimeType = getDataUrlMimeType(dataUrl) || String(payload.mimeType || '').toLowerCase() || 'application/octet-stream';
  if (kind === 'drawing') validateDrawingAttachmentFile(originalName, mimeType);
  var base64Content = dataUrl.split(',')[1] || '';
  var bytes = Utilities.base64Decode(base64Content);
  var safeOriginalName = sanitizeDrivePathSegment(originalName, kind + '-' + Date.now());
  var fileName = buildAttachmentStoredFileName(kind, payload, itemId, originalName);
  var blob = Utilities.newBlob(bytes, mimeType, fileName);
  var target = getSparePartsAttachmentFolder(kind, payload);
  var file = target.folder.createFile(blob);
  var sharingWarning = '';
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {
    sharingWarning = shareErr && shareErr.message ? String(shareErr.message) : String(shareErr);
    Logger.log('uploadPartAttachmentToDrive setSharing warning: ' + sharingWarning);
  }
  return {
    ok: true,
    status: 'success',
    itemId: itemId,
    kind: kind,
    fileId: file.getId(),
    fileName: safeOriginalName,
    storedFileName: fileName,
    url: 'https://drive.google.com/file/d/' + file.getId() + '/view',
    viewUrl: 'https://drive.google.com/file/d/' + file.getId() + '/view',
    directUrl: 'https://drive.google.com/uc?export=view&id=' + file.getId(),
    drivePath: target.drivePath,
    warning: sharingWarning
  };
}

function extractNumericNo(value) {
  var raw = String(value || '').trim();
  if (!raw) return NaN;
  if (/^\d+$/.test(raw)) return Number(raw);
  var match = raw.match(/(\d+)(?!.*\d)/);
  return match ? Number(match[1]) : NaN;
}

function getNextNoBySheet(sheetName) {
  var targetSheet = resolveReadSheetName({ sheet: sheetName });
  var ctx = getMainSheetContext(targetSheet);
  var noCol = ctx.map.no;
  var maxNo = 0;

  if (noCol === undefined) {
    return {
      status: 'success',
      sheet: targetSheet,
      nextNo: '1',
      maxNo: 0,
      scannedRows: 0
    };
  }

  for (var i = 0; i < ctx.rows.length; i += 1) {
    var candidate = extractNumericNo(ctx.rows[i][noCol]);
    if (Number.isFinite(candidate) && candidate > maxNo) maxNo = candidate;
  }

  return {
    status: 'success',
    sheet: targetSheet,
    nextNo: String(maxNo + 1),
    maxNo: maxNo,
    scannedRows: ctx.rows.length
  };
}

// =============================
// ITEM AUDIT — ทะเบียนการแก้ไขข้อมูลอะไหล่
// =============================

function getItemAuditSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(spreadsheet, SPARE_APP_CONFIG.itemAuditSheetName);
  if (sheet.getLastRow() === 0) sheet.appendRow(ITEM_AUDIT_HEADERS);
  return sheet;
}

// changes = { field: { old: ..., new: ... } } — เก็บเฉพาะฟิลด์ที่เปลี่ยนจริง
// ห้าม throw ออกไป: การบันทึกประวัติพังต้องไม่ทำให้การแก้ข้อมูลที่สำเร็จแล้วกลายเป็น error
function appendItemAudit(entry) {
  try {
    var changes = entry.changes || {};
    var fields = Object.keys(changes);
    if (!fields.length && entry.action === 'UPDATE') return;
    var oldValues = {}, newValues = {};
    fields.forEach(function(f) { oldValues[f] = changes[f].old; newValues[f] = changes[f].new; });
    getItemAuditSheet().appendRow([
      Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'),
      entry.user || '', entry.role || '', entry.sheetName || '', entry.no || '',
      entry.name || '', entry.model || '', entry.action || '',
      fields.map(function(f) { return ITEM_AUDIT_FIELD_LABELS[f] || f; }).join(', '),
      JSON.stringify(oldValues), JSON.stringify(newValues)
    ]);
  } catch (err) {
    Logger.log('appendItemAudit warning: ' + (err && err.message ? err.message : err));
  }
}

function itemAuditRowToObject(row) {
  function parse(raw) {
    try { return JSON.parse(String(raw || '{}')); } catch (err) { return {}; }
  }
  return {
    timestamp: String(row[0] || ''), user: String(row[1] || ''), role: String(row[2] || ''),
    sheet_name: String(row[3] || ''), no: String(row[4] || ''), part_name: String(row[5] || ''),
    model: String(row[6] || ''), action: String(row[7] || ''), changed_fields: String(row[8] || ''),
    old_values: parse(row[9]), new_values: parse(row[10])
  };
}

function getItemAudit(payload) {
  requirePermission({ authToken: payload.authToken }, 'view_logs');
  var sheet = getItemAuditSheet();
  var values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  var limit = Number(payload.limit || 300);
  if (!isFinite(limit) || limit <= 0) limit = 300;
  // อ่านจากล่างขึ้นบน (ใหม่สุดก่อน) แล้วตัดตาม limit — ชีตนี้โตเรื่อยๆ ไม่ควรส่งทั้งก้อนกลับไป
  var rows = [];
  for (var i = values.length - 1; i >= 1 && rows.length < limit; i -= 1) {
    if (!String(values[i][0] || '').trim()) continue;
    rows.push(itemAuditRowToObject(values[i]));
  }
  return rows;
}

// เทียบค่าแบบ "ความหมายเท่ากันถือว่าไม่เปลี่ยน" — ตัวเลขจากชีตเป็น number แต่จากฟอร์มเป็น string
// ('10' กับ 10 คือค่าเดียวกัน) ถ้าเทียบ String ตรงๆ จะได้ log ปลอมทุกครั้งที่กดบันทึก
function itemAuditValueEquals(a, b) {
  var sa = String(a === undefined || a === null ? '' : a).trim();
  var sb = String(b === undefined || b === null ? '' : b).trim();
  if (sa === sb) return true;
  var na = Number(sa), nb = Number(sb);
  if (sa !== '' && sb !== '' && isFinite(na) && isFinite(nb)) return na === nb;
  return false;
}

// อ่านค่าที่ต้องเก็บเข้า audit จากแถวดิบของชีต (ใช้ตอนลบ ซึ่งไม่มี fieldCols ให้ใช้)
function itemAuditSnapshotFromRow(ctx, row) {
  var aliasMap = {
    name: ['namedescriptions', 'name', 'description', 'partname', 'jrpartname', 'jrpartnameolderp'],
    model: ['model', 'codeno', 'jrcodeno'],
    line: ['mainline', 'line', 'process'],
    location: ['location', 'jrlocation'],
    category: ['category'], brand: ['brand'], unit: ['unit'],
    min: ['min', 'qtymin'], max: ['max', 'qtymax'],
    stock: ['stockqty', 'qtystock', 'qoh', 'stock', 'initialstock'],
    unit_price: ['unitprice', 'unit_price'], supplier: ['supplier']
  };
  var out = {};
  Object.keys(aliasMap).forEach(function(key) {
    var aliases = aliasMap[key];
    for (var i = 0; i < aliases.length; i += 1) {
      var col = ctx.map[aliases[i]];
      if (col !== undefined) { out[key] = row[col]; return; }
    }
  });
  return out;
}

function upsertMainItem(payload) {
  var sheetName = resolveReadSheetName({ sheet: payload.sheetName });
  var ctx = getMainSheetContext(sheetName);
  var map = ctx.map;
  var noValue = String(payload.no || '').trim();
  if (!noValue) throw new Error('ต้องมีรหัส NO');

  function findCol(aliases) {
    for (var i = 0; i < aliases.length; i += 1) {
      if (map[aliases[i]] !== undefined) return map[aliases[i]];
    }
    return undefined;
  }

  var fieldCols = {
    no: findCol(['no']),
    name: findCol(['namedescriptions', 'name', 'description', 'partname', 'jrpartname', 'jrpartnameolderp']),
    model: findCol(['model', 'codeno', 'jrcodeno']),
    line: findCol(['mainline', 'line', 'process', 'ไลน์']),
    location: findCol(['location', 'jrlocation']),
    category: findCol(['category']),
    brand: findCol(['brand']),
    photo: findCol(['sparepartsphotos', 'photo', 'photo_url', 'image', 'imageurl', 'picture', 'pic']),
    drawing_url: findCol(['drawingurl', 'drawing_url']),
    drawing_file_name: findCol(['drawingfilename', 'drawing_file_name']),
    drawing_revision: findCol(['drawingrevision', 'drawingrev', 'drawing_revision', 'drawing_rev']),
    drawing_status: findCol(['drawingstatus', 'drawing_status']),
    datasheet_url: findCol(['datasheeturl', 'datasheet_url']),
    quotation_url: findCol(['quotationurl', 'quotation_url']),
    image_main_url: findCol(['image_main_url', 'imagemainurl', 'image_main', 'imagemain']),
    image_main_file_id: findCol(['image_main_file_id', 'imagemainfileid']),
    image_install_url: findCol(['image_install_url', 'imageinstallurl', 'image_install', 'imageinstall']),
    image_install_file_id: findCol(['image_install_file_id', 'imageinstallfileid']),
    image_main: findCol(['image_main', 'imagemain', 'mainimage', 'main_image']),
    image_install: findCol(['image_install', 'imageinstall', 'installimage', 'install_image']),
    max: findCol(['max', 'qtymax']),
    min: findCol(['min', 'qtymin']),
    unit: findCol(['unit']),
    stock: findCol(['stockqty', 'qtystock', 'qoh', 'stock', 'initialstock']),
    unit_price: findCol(['unitprice', 'unit_price']),
    currency: findCol(['currency']),
    supplier: findCol(['supplier']),
    price_updated_at: findCol(['priceupdatedat', 'price_updated_at']),
    price_remark: findCol(['priceremark', 'price_remark']),
    coil_size: findCol(['coilsize', 'machine_model', 'machinemodel', 'machinemodelcoilsize', 'model_size']),
    machines: findCol(['machines', 'machinelist', 'machine_list', 'machinenames'])
  };

  if (fieldCols.brand === undefined) {
    fieldCols.brand = ensureColumnInContext(ctx, 'Brand', ['brand']);
  }
  if (fieldCols.line === undefined) {
    fieldCols.line = ensureColumnInContext(ctx, 'Line', ['line', 'mainline', 'process', 'ไลน์']);
  }
  if (fieldCols.location === undefined) {
    fieldCols.location = ensureColumnInContext(ctx, 'Location', ['location', 'jrlocation']);
  }
  if (fieldCols.category === undefined) {
    fieldCols.category = ensureColumnInContext(ctx, 'Category', ['category']);
  }
  // Reuse the existing image_main/image_main_url columns for photos.
  // Do not create a separate Photo URL column; it duplicates existing image data.
  if (fieldCols.drawing_url === undefined) {
    fieldCols.drawing_url = ensureColumnInContext(ctx, 'Drawing URL', ['drawingurl', 'drawing_url']);
  }
  if (fieldCols.drawing_file_name === undefined) {
    fieldCols.drawing_file_name = ensureColumnInContext(ctx, 'Drawing File Name', ['drawingfilename', 'drawing_file_name']);
  }
  if (fieldCols.drawing_revision === undefined) {
    fieldCols.drawing_revision = ensureColumnInContext(ctx, 'Drawing Revision', ['drawingrevision', 'drawingrev', 'drawing_revision', 'drawing_rev']);
  }
  if (fieldCols.drawing_status === undefined) {
    fieldCols.drawing_status = ensureColumnInContext(ctx, 'Drawing Status', ['drawingstatus', 'drawing_status']);
  }
  if (fieldCols.datasheet_url === undefined) {
    fieldCols.datasheet_url = ensureColumnInContext(ctx, 'Datasheet URL', ['datasheeturl', 'datasheet_url']);
  }
  if (fieldCols.quotation_url === undefined) {
    fieldCols.quotation_url = ensureColumnInContext(ctx, 'Quotation URL', ['quotationurl', 'quotation_url']);
  }
  if (fieldCols.image_main === undefined) {
    fieldCols.image_main = ensureColumnInContext(ctx, 'image_main', ['image_main', 'imagemain']);
  }
  if (fieldCols.image_install === undefined) {
    fieldCols.image_install = ensureColumnInContext(ctx, 'image_install', ['image_install', 'imageinstall']);
  }
  if (fieldCols.image_main_url === undefined) {
    fieldCols.image_main_url = ensureColumnInContext(ctx, 'image_main_url', ['image_main_url', 'imagemainurl']);
  }
  if (fieldCols.image_main_file_id === undefined) {
    fieldCols.image_main_file_id = ensureColumnInContext(ctx, 'image_main_file_id', ['image_main_file_id', 'imagemainfileid']);
  }
  if (fieldCols.image_install_url === undefined) {
    fieldCols.image_install_url = ensureColumnInContext(ctx, 'image_install_url', ['image_install_url', 'imageinstallurl']);
  }
  if (fieldCols.unit_price === undefined) {
    fieldCols.unit_price = ensureColumnInContext(ctx, 'Unit Price', ['unitprice', 'unit_price']);
  }
  if (fieldCols.currency === undefined) {
    fieldCols.currency = ensureColumnInContext(ctx, 'Currency', ['currency']);
  }
  if (fieldCols.supplier === undefined) {
    fieldCols.supplier = ensureColumnInContext(ctx, 'Supplier', ['supplier']);
  }
  if (fieldCols.price_updated_at === undefined) {
    fieldCols.price_updated_at = ensureColumnInContext(ctx, 'Price Updated At', ['priceupdatedat', 'price_updated_at']);
  }
  if (fieldCols.price_remark === undefined) {
    fieldCols.price_remark = ensureColumnInContext(ctx, 'Price Remark', ['priceremark', 'price_remark']);
  }
  if (fieldCols.coil_size === undefined) {
    fieldCols.coil_size = ensureColumnInContext(ctx, 'Coil Size', ['coilsize', 'machine_model', 'machinemodel', 'machinemodelcoilsize', 'model_size']);
  }
  if (fieldCols.machines === undefined) {
    fieldCols.machines = ensureColumnInContext(ctx, 'Machines', ['machines', 'machinelist', 'machine_list', 'machinenames']);
  }

  if (fieldCols.image_install_file_id === undefined) {
    fieldCols.image_install_file_id = ensureColumnInContext(ctx, 'image_install_file_id', ['image_install_file_id', 'imageinstallfileid']);
  }

  if (fieldCols.no === undefined) throw new Error('ไม่พบคอลัมน์ NO');

  var targetIndex = -1;
  for (var i = 0; i < ctx.rows.length; i += 1) {
    if (String(ctx.rows[i][fieldCols.no]) === noValue) {
      targetIndex = i;
      break;
    }
  }

  var values = {
    no: noValue,
    name: payload.name || '',
    model: payload.model || '',
    line: payload.line || '',
    location: normalizeLocationText(payload.location),
    category: payload.category || '',
    brand: payload.brand || '',
    photo: payload.photo || '',
    drawing_url: payload.drawing_url || '',
    drawing_file_name: payload.drawing_file_name || '',
    drawing_revision: payload.drawing_revision || '',
    drawing_status: normalizeDrawingStatusValue(payload.drawing_status),
    datasheet_url: payload.datasheet_url || '',
    quotation_url: payload.quotation_url || '',
    image_main: payload.image_main || payload.image_main_url || payload.photo || '',
    image_install: payload.image_install || payload.image_install_url || '',
    image_main_url: payload.image_main_url || payload.image_main || payload.photo || '',
    image_main_file_id: payload.image_main_file_id || '',
    image_install_url: payload.image_install_url || payload.image_install || '',
    image_install_file_id: payload.image_install_file_id || '',
    max: payload.max || '',
    min: payload.min || '',
    unit: payload.unit || '',
    stock: payload.stock || '',
    unit_price: payload.unit_price === undefined ? '' : payload.unit_price,
    currency: payload.currency || 'THB',
    supplier: payload.supplier || '',
    price_updated_at: payload.price_updated_at || '',
    price_remark: payload.price_remark || '',
    coil_size: payload.coil_size !== undefined ? payload.coil_size : (payload.machine_model !== undefined ? payload.machine_model : ''),
    machines: payload.machines !== undefined ? payload.machines : ''
  };
  Logger.log('[upsertMainItem] sheet=%s no=%s location=%s', sheetName, noValue, values.location);

  if (targetIndex > -1) {
    var sheetRow = ctx.headerRowIndex + 2 + targetIndex;
    var oldRow = ctx.rows[targetIndex] || [];
    var imageValueKeys = {
      photo: true,
      image_main: true,
      image_install: true,
      image_main_url: true,
      image_main_file_id: true,
      image_install_url: true,
      image_install_file_id: true
    };
    // ฟิลด์ราคา/เอกสารที่โหมด lite ตัดทิ้ง — ฟอร์มแก้ไขที่เปิดจากรายการ lite จะส่งค่าว่างกลับมา
    // ถ้าเขียนทับตามนั้นราคา/Supplier/Drawing ที่ลงไว้จะถูกลบเงียบๆ ทุกครั้งที่มีคนกดแก้ไข
    // จึงถือว่า "ค่าว่าง = ไม่เปลี่ยนแปลง" เหมือนรูปภาพ (จะล้างค่าจริงให้แก้ในชีทโดยตรง)
    var detailValueKeys = {
      unit_price: true,
      supplier: true,
      price_updated_at: true,
      price_remark: true,
      drawing_url: true,
      drawing_file_name: true,
      drawing_revision: true,
      datasheet_url: true,
      quotation_url: true
    };
    // ── ประตูหลังของยอดคงเหลือ ──
    // ฟอร์มแก้ไขอะไหล่ส่ง stock มาด้วยเสมอ ถ้าเขียนทับตรงๆ = ปรับยอดได้โดยไม่ลง Log
    // ไม่ต้องนับสต็อก ไม่ต้องมีเหตุผล ซึ่งขัดกับกติกา "ปรับยอดได้เฉพาะ Admin ผ่านการนับ"
    // กติกาที่ใช้: ค่าเท่าเดิม/ว่าง = ไม่เขียน · ไม่ใช่ Admin = ไม่เขียนแต่เตือนกลับไป
    //             Admin = เขียนได้แต่ลงทะเบียนเป็น STOCK_EDIT ให้เห็นชัด
    var actorRole = normalizeRole(payload.actorRole);
    var stockLocked = false;
    var stockWarning = '';
    if (fieldCols.stock !== undefined) {
      var oldStockValue = oldRow[fieldCols.stock];
      var nextStockText = String(values.stock === undefined || values.stock === null ? '' : values.stock).trim();
      if (nextStockText === '' || itemAuditValueEquals(oldStockValue, nextStockText)) {
        stockLocked = true;
      } else if (actorRole !== 'admin') {
        stockLocked = true;
        stockWarning = 'ยอดคงเหลือยังเป็น ' + String(oldStockValue === undefined || oldStockValue === null ? 0 : oldStockValue) +
          ' ตามเดิม — ปรับยอดต้องผ่าน รับเข้า/เบิกออก หรือการตรวจนับสต็อก (Admin เท่านั้น)';
      }
    }
    var auditChanges = {};
    for (var key in fieldCols) {
      if (fieldCols[key] !== undefined) {
        var nextValue = values[key];
        if (key === 'stock' && stockLocked) continue;
        if (key === 'coil_size' && String(nextValue || '').trim() === '') continue;
        if (imageValueKeys[key] && String(nextValue || '').trim() === '') continue;
        if (detailValueKeys[key] && String(nextValue || '').trim() === '') continue;
        // Location ว่าง = ไม่เปลี่ยน (ฟอร์ม/ทางเข้าที่ไม่ได้ส่ง Location มาต้องไม่ลบของเดิม) — ล้างจริงให้ใส่ "-"
        if (key === 'location' && String(nextValue || '').trim() === '') continue;
        if (ITEM_AUDIT_FIELDS.indexOf(key) > -1 && !itemAuditValueEquals(oldRow[fieldCols[key]], nextValue)) {
          auditChanges[key] = { old: oldRow[fieldCols[key]], new: nextValue };
        }
        ctx.sheet.getRange(sheetRow, fieldCols[key] + 1).setValue(nextValue);
      }
    }
    appendItemAudit({
      user: payload.actor, role: actorRole, sheetName: sheetName, no: noValue,
      name: values.name || (fieldCols.name !== undefined ? oldRow[fieldCols.name] : ''),
      model: values.model || (fieldCols.model !== undefined ? oldRow[fieldCols.model] : ''),
      action: auditChanges.stock ? 'STOCK_EDIT' : 'UPDATE',
      changes: auditChanges
    });
    // เขียนลงชีตแล้ว — ลบ override รุ่นเก่าทิ้ง ให้เหลือที่เก็บเดียวคือชีต
    if (String(values.location || '').trim()) setLocationOverride(sheetName, noValue, '');
    invalidateSparePartsLiteCache(sheetName);
    return { status: 'success', mode: 'update', no: noValue, sheet: sheetName, location: values.location, warning: stockWarning, changed: Object.keys(auditChanges).length };
  }

  var newRow = new Array(ctx.headers.length);
  for (var x = 0; x < newRow.length; x += 1) newRow[x] = '';
  for (var k in fieldCols) {
    if (fieldCols[k] !== undefined) newRow[fieldCols[k]] = values[k];
  }
  ctx.sheet.appendRow(newRow);
  var createChanges = {};
  ITEM_AUDIT_FIELDS.forEach(function(f) {
    if (fieldCols[f] === undefined) return;
    if (String(values[f] === undefined || values[f] === null ? '' : values[f]).trim() === '') return;
    createChanges[f] = { old: '', new: values[f] };
  });
  appendItemAudit({ user: payload.actor, role: normalizeRole(payload.actorRole), sheetName: sheetName, no: noValue,
    name: values.name, model: values.model, action: 'CREATE', changes: createChanges });
  invalidateSparePartsLiteCache(sheetName);
  return { status: 'success', mode: 'create', no: noValue, sheet: sheetName, location: values.location };
}

function deleteMainItem(payload) {
  var sheetName = resolveReadSheetName({ sheet: payload.sheetName });
  var ctx = getMainSheetContext(sheetName);
  var noCol = ctx.map.no;
  var noValue = String(payload.no || '').trim();
  if (!noValue) throw new Error('ต้องระบุ NO เพื่อการลบ');
  if (noCol === undefined) throw new Error('ไม่พบคอลัมน์ NO');

  for (var i = 0; i < ctx.rows.length; i += 1) {
    if (String(ctx.rows[i][noCol]) === noValue) {
      var rowNumber = ctx.headerRowIndex + 2 + i;
      var snapshot = itemAuditSnapshotFromRow(ctx, ctx.rows[i]);
      var deleteChanges = {};
      Object.keys(snapshot).forEach(function(f) {
        if (String(snapshot[f] === undefined || snapshot[f] === null ? '' : snapshot[f]).trim() === '') return;
        deleteChanges[f] = { old: snapshot[f], new: '' };
      });
      appendItemAudit({ user: payload.actor, role: normalizeRole(payload.actorRole), sheetName: sheetName, no: noValue,
        name: snapshot.name, model: snapshot.model, action: 'DELETE', changes: deleteChanges });
      ctx.sheet.deleteRow(rowNumber);
      setLocationOverride(sheetName, noValue, '');
      invalidateSparePartsLiteCache(sheetName);
      return { status: 'success', mode: 'delete', no: noValue };
    }
  }

  throw new Error('ไม่พบรายการ NO: ' + noValue);
}

// =============================
// GET (stock + logs + JSONP transaction)
// =============================


function authorizeGoogleDriveAccess() {
  // รันฟังก์ชันนี้จาก Apps Script Editor 1 ครั้งเพื่อให้ Google แสดงหน้าขอสิทธิ์
  var root = DriveApp.getRootFolder();
  return {
    ok: true,
    status: 'success',
    authorized: true,
    message: 'อนุญาตสิทธิ์ Google Drive สำเร็จ',
    rootFolderName: root.getName()
  };
}

function getDriveAuthStatus() {
  try {
    var root = DriveApp.getRootFolder();
    return {
      ok: true,
      status: 'success',
      authorized: true,
      rootFolderName: root.getName()
    };
  } catch (err) {
    return {
      ok: false,
      status: 'error',
      authorized: false,
      message: err && err.message ? err.message : String(err)
    };
  }
}

function extractDriveFileIdBackend(input) {
  var value = String(input || '').trim();
  if (!value) return '';
  var directMatch = value.match(/[?&]id=([A-Za-z0-9_-]+)/i);
  if (directMatch && directMatch[1]) return directMatch[1];
  var viewMatch = value.match(/\/file\/d\/([A-Za-z0-9_-]+)/i);
  if (viewMatch && viewMatch[1]) return viewMatch[1];
  if (/^[A-Za-z0-9_-]{20,}$/.test(value)) return value;
  return '';
}

// ตรวจสุขภาพรูปทุกรายการในทุกชีตสต็อก — ตอบว่ารายการไหน "ไม่มีรูปในชีต" (NO_URL),
// "มี URL แต่ไฟล์หายจาก Drive" (FILE_MISSING) หรือ "ไฟล์อยู่ในถังขยะ" (FILE_TRASHED)
// ใช้ไล่เก็บกวาดเคสรูปหาย/อัปโหลดไม่ติดให้ครบทุกรายการ — รันจากเว็บ (admin) หรือจาก
// Apps Script editor โดยตรงก็ได้ (เรียก auditItemImagesFromEditor)
function auditItemImages(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  var user = findUserByUsername(session.user.username);
  var role = normalizeRole(user && user.role);
  if (role !== 'admin') throw new Error('เฉพาะ Admin เท่านั้นที่รันตรวจสอบรูปภาพได้');
  return runItemImageAudit();
}

function auditItemImagesFromEditor() {
  var result = runItemImageAudit();
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function runItemImageAudit() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetNames = Array.from(new Set([SPARE_APP_CONFIG.readSheetName].concat(STOCK_LOCATION_SHEETS)));
  var summary = { totalItems: 0, ok: 0, noUrl: 0, fileMissing: 0, fileTrashed: 0 };
  var problems = [];
  var fileStateCache = {}; // fileId -> 'ok' | 'missing' | 'trashed' (รายการซ้ำใช้ไฟล์เดียวกันไม่ต้องเช็คซ้ำ)

  function checkFileState(fileId) {
    if (fileStateCache[fileId]) return fileStateCache[fileId];
    var state;
    try {
      state = DriveApp.getFileById(fileId).isTrashed() ? 'trashed' : 'ok';
    } catch (err) {
      state = 'missing';
    }
    fileStateCache[fileId] = state;
    return state;
  }

  sheetNames.forEach(function(sheetName) {
    var sheet = getSheetByFlexibleName(spreadsheet, sheetName);
    if (!sheet) return;
    var lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;
    var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    var headerRowIndex = findHeaderRowIndex(data);
    var map = buildHeaderIndexMap(data[headerRowIndex]);
    var noCol = getFirstColumnIndexByAliases(map, ['no', 'itemno', 'item_no', 'id']);
    var nameCol = getFirstColumnIndexByAliases(map, ['name', 'itemname', 'item_name', 'partname']);
    var modelCol = getFirstColumnIndexByAliases(map, ['model', 'partno', 'part_no']);
    var urlCol = getFirstColumnIndexByAliases(map, ['image_main_url', 'imagemainurl', 'image_main', 'imagemain', 'mainimage', 'main_image']);
    var fileIdCol = getFirstColumnIndexByAliases(map, ['image_main_file_id', 'imagemainfileid']);
    if (nameCol === undefined && urlCol === undefined) return; // ไม่ใช่ชีตสต็อก

    data.slice(headerRowIndex + 1).forEach(function(row, i) {
      var name = nameCol !== undefined ? String(row[nameCol] || '').trim() : '';
      if (!name) return; // แถวว่าง
      summary.totalItems += 1;
      var entry = {
        sheet: sheetName,
        rowNumber: headerRowIndex + 2 + i,
        no: noCol !== undefined ? String(row[noCol] || '').trim() : '',
        name: name,
        model: modelCol !== undefined ? String(row[modelCol] || '').trim() : ''
      };
      var fileId = '';
      if (fileIdCol !== undefined) fileId = String(row[fileIdCol] || '').trim();
      if (!fileId && urlCol !== undefined) fileId = extractDriveFileIdBackend(row[urlCol]);
      if (!fileId) {
        summary.noUrl += 1;
        entry.problem = 'NO_URL';
        problems.push(entry);
        return;
      }
      var state = checkFileState(fileId);
      if (state === 'ok') { summary.ok += 1; return; }
      entry.fileId = fileId;
      if (state === 'trashed') {
        summary.fileTrashed += 1;
        entry.problem = 'FILE_TRASHED'; // กู้ได้จากถังขยะ Drive ภายใน 30 วัน
      } else {
        summary.fileMissing += 1;
        entry.problem = 'FILE_MISSING'; // ไฟล์ถูกลบถาวรแล้ว ต้องอัปโหลดใหม่
      }
      problems.push(entry);
    });
  });

  return { status: 'success', summary: summary, problems: problems };
}

function doGet(e) {
  try {
    var action = e && e.parameter ? e.parameter.action : '';
    var authToken = e && e.parameter ? (e.parameter.authToken || e.parameter.token || '') : '';
    var authPayload = { authToken: authToken };
    if (action === 'login') return respond(loginUser({ username: e.parameter.username, password: e.parameter.password }), e);
    if (action === 'logout') return respond(logoutUser(authPayload), e);
    if (action === 'session') return respond(getSessionUser(authPayload), e);
    if (action === 'listUsers') return respond(listUsers(authPayload), e);
    if (action === 'auditItemImages') return respond(auditItemImages(e.parameter), e);
    if (action === 'runAutoPrNow') return respond(runAutoPrNow(e.parameter), e);
    if (action === 'getIssueAnomalies') return respond(getIssueAnomalies(e.parameter), e);
    if (action === 'acknowledgeIssueAnomaly') return respond(acknowledgeIssueAnomaly(e.parameter), e);
    if (action === 'machineSpareReport') return respond(machineSpareReport(e.parameter), e);
    if (action === 'checkCrossLineStock') return respond(checkCrossLineStock(e.parameter), e);
    if (action === 'getPendingPrUsage') return respond(getPendingPrUsage(e.parameter), e);
    if (action === 'getPartTagGroups') return respond(getPartTagGroups(e.parameter), e);
    if (action === 'getPartTagAssignments') return respond(getPartTagAssignments(e.parameter), e);
    if (action === 'createPartTagGroup') return respond(createPartTagGroup(e.parameter), e);
    if (action === 'updatePartTagGroup') return respond(updatePartTagGroup(e.parameter), e);
    if (action === 'deletePartTagGroup') return respond(deletePartTagGroup(e.parameter), e);
    if (action === 'getPartTagGroupItems') return respond(getPartTagGroupItems(e.parameter), e);
    if (action === 'addPartTagGroupItem') return respond(addPartTagGroupItem(e.parameter), e);
    if (action === 'removePartTagGroupItem') return respond(removePartTagGroupItem(e.parameter), e);
    if (action === 'getPartTags') return respond(getPartTags(e.parameter), e);
    if (action === 'updatePartTagStatus') return respond(updatePartTagStatus(e.parameter), e);
    if (action === 'getMachines') return respond(getMachines(e.parameter), e);
    if (action === 'getMachineStatusBoard') return respond(getMachineStatusBoard(e.parameter), e);
    if (action === 'updateMachineStatus') return respond(updateMachineStatus(e.parameter), e);
    if (action === 'getMachineStatusHistory') return respond(getMachineStatusHistory(e.parameter), e);
    if (action === 'getItemAudit') return respond(getItemAudit(e.parameter), e);
    if (action === 'getBackupStatus') return respond(getBackupStatus(e.parameter), e);
    if (action === 'runBackupNow') return respond(runBackupNow(e.parameter), e);
    if (action === 'addMachine') return respond(addMachine(e.parameter), e);
    if (action === 'updateMachine') return respond(updateMachine(e.parameter), e);
    if (action === 'deleteMachine') return respond(deleteMachine(e.parameter), e);
    if (action === 'upsertUser') return respond(upsertUser({
      authToken: authToken,
      username: e.parameter.username,
      password: e.parameter.password,
      role: e.parameter.role,
      isActive: e.parameter.isActive,
      line: e.parameter.line,
      permissionsJson: e.parameter.permissionsJson
    }), e);
    if (action === 'deleteUser') return respond(deleteUser({ authToken: authToken, username: e.parameter.username }), e);
    if (action === 'createOrderRequest') return respond(createOrderRequest(e.parameter), e);
    if (action === 'uploadRequestAttachment') return respond(uploadRequestAttachment(e.parameter), e);
    if (action === 'getOrderRequests') return respond(getOrderRequests(e.parameter), e);
    if (action === 'getPurchaseHistory') return respond(getPurchaseHistory(e.parameter), e);
    if (action === 'editPurchaseHistory') return respond(editPurchaseHistory(e.parameter), e);
    if (action === 'deletePurchaseHistory') return respond(deletePurchaseHistory(e.parameter), e);
    if (action === 'getProductionVolume') return respond(getProductionVolume(e.parameter), e);
    if (action === 'upsertProductionVolume') return respond(upsertProductionVolume(e.parameter), e);
    if (action === 'getProductionCostConfig') return respond(getProductionCostConfig(e.parameter), e);
    if (action === 'upsertProductionCostConfig') return respond(upsertProductionCostConfig(e.parameter), e);
    if (action === 'checkPurchaseHistoryImportDuplicates') return respond(checkPurchaseHistoryImportDuplicates(e.parameter), e);
    if (action === 'addManualPurchaseHistory') return respond(addManualPurchaseHistory(e.parameter), e);
    if (action === 'getMiscExpenses') return respond(getMiscExpenses(e.parameter), e);
    if (action === 'addMiscExpense') return respond(addMiscExpense(e.parameter), e);
    if (action === 'addMiscExpenseBatch') return respond(addMiscExpenseBatch(e.parameter), e);
    if (action === 'updateMiscExpense') return respond(updateMiscExpense(e.parameter), e);
    if (action === 'deleteMiscExpense') return respond(deleteMiscExpense(e.parameter), e);
    if (action === 'getConsumables') return respond(getConsumables(e.parameter), e);
    if (action === 'withdrawConsumables') return respond(withdrawConsumables(e.parameter), e);
    if (action === 'restockConsumables') return respond(restockConsumables(e.parameter), e);
    if (action === 'adjustConsumableStock') return respond(adjustConsumableStock(e.parameter), e);
    if (action === 'upsertConsumable') return respond(upsertConsumable(e.parameter), e);
    if (action === 'seedConsumables') return respond(seedConsumables(e.parameter), e);
    if (action === 'importConsumables') return respond(importConsumables(e.parameter), e);
    if (action === 'uploadConsumableImage') return respond(uploadConsumableImage(e.parameter), e);
    if (action === 'bulkUpdateOrderRequestStatus') return respond(bulkUpdateOrderRequestStatus(e.parameter), e);
    if (action === 'ensureOrderRequestsSheet') return respond(ensureOrderRequestsSheetReady(e.parameter), e);
    if (action === 'approveOrderRequest') return respond(approveOrderRequest(e.parameter), e);
    if (action === 'rejectOrderRequest') return respond(rejectOrderRequest(e.parameter), e);
    if (action === 'holdOrderRequest') return respond(holdOrderRequest(e.parameter), e);
    if (action === 'closeOrderRequest') return respond(closeOrderRequest(e.parameter), e);
    if (action === 'markOrderRequestPurchased') return respond(markOrderRequestPurchased(e.parameter), e);
    if (action === 'markOrderRequestReceived') return respond(markOrderRequestReceived(e.parameter), e);
    if (action === 'editOrderRequest') return respond(editOrderRequest(e.parameter), e);
    if (action === 'updateOrderRequestStatus') return respond(updateOrderRequestStatus(e.parameter, e.parameter.status), e);
    if (action === 'getInbox') return respond(getInbox(e.parameter), e);
    if (action === 'createPR') return respond(createPR(e.parameter), e);
    if (action === 'convertOrderRequestsToPR') return respond(convertOrderRequestsToPR(e.parameter), e);
    if (action === 'getPRForApproval') return respond(getPRForApproval(e.parameter), e);
    if (action === 'approvePR') return respond(approvePR(e.parameter), e);
    if (action === 'rejectPR') return respond(rejectPR(e.parameter), e);
    if (action === 'getPRStatus') return respond(getPRStatus(e.parameter), e);
    if (action === 'getPrGrSystemStatus') return respond(getPrGrSystemStatus(e.parameter), e);
    if (action === 'startPrGrSystem') return respond(startPrGrSystem(e.parameter), e);
    if (action === 'markPROrdered') return respond(markPROrdered(e.parameter), e);
    if (action === 'cancelPR') return respond(cancelPR(e.parameter), e);
    if (action === 'revertPRToPending') return respond(revertPRToPending(e.parameter), e);
    if (action === 'closePrLine') return respond(closePrLine(e.parameter), e);
    if (action === 'receivePrLineNonStock') return respond(receivePrLineNonStock(e.parameter), e);
    if (action === 'listPRs') return respond(listPRs(e.parameter), e);
    if (action === 'getPRDetail') return respond(getPRDetail(e.parameter), e);
    if (action === 'getGrLog') return respond(getGrLog(e.parameter), e);
    if (action === 'getOpenPrLines') return respond(getOpenPrLines(e.parameter), e);
    if (action === 'getPrApprovers') return respond(getPrApprovers(e.parameter), e);
    if (action === 'saveStockCountResult') return respond(saveStockCountResult(e.parameter), e);
    if (action === 'getStockCountHistory') return respond(getStockCountHistory(e.parameter), e);
    if (action === 'adjustStockFromCount') return respond(adjustStockFromCount(e.parameter), e);
    if (action === 'approveStockCount') return respond(approveStockCount(e.parameter), e);
    if (action === 'getStockCountGroupState') return respond(getStockCountGroupState(e.parameter), e);
    if (action === 'getStockCountComparison') return respond(getStockCountComparison(e.parameter), e);
    if (action === 'approveStockCountGroup') return respond(approveStockCountGroup(e.parameter), e);
    if (action === 'importLegacyStockCount') return respond(importLegacyStockCount(e.parameter), e);
    // ── Export Center ────────────────────────────────────────────
    if (action === 'exportManifest') return respond(exportManifest(e.parameter), e);
    if (action === 'exportPrBundle') return respond(exportPrBundle(e.parameter), e);
    if (action === 'exportAuditTrails') return respond(exportAuditTrails(e.parameter), e);
    if (action === 'exportUserRoster') return respond(exportUserRoster(e.parameter), e);
    if (action === 'exportRawSheets') return respond(exportRawSheets(e.parameter), e);
    if (action === 'exportPartImages') return respond(exportPartImages(e.parameter), e);
    if (action === 'logExportEvent') return respond(logExportEvent(e.parameter), e);
    requirePermission(authPayload, 'view');
    if (action === 'transact') {
      requirePermission(authPayload, 'transact');
      var txnPayload = parseTransactionPayloadFromGet(e);
      var txnType = String(txnPayload.type || '');
      if (txnType.indexOf('Input') > -1) requirePermission(authPayload, 'receive_part');
      if (txnType.indexOf('Output') > -1) requirePermission(authPayload, 'issue_part');
      return respond(processTransaction(txnPayload), e);
    }
    if (action === 'logs') return respond(getLogRows({ from: e.parameter.from, to: e.parameter.to, line: e.parameter.line, type: e.parameter.logType }), e);
    if (action === 'deleteLogEntry') return respond(deleteLogEntry(e.parameter), e);
    if (action === 'returnLogEntry') return respond(returnLogEntry(e.parameter), e);
    if (action === 'nextNo') {
      requirePermission(authPayload, 'manage_items');
      return respond(getNextNoBySheet(e.parameter.sheet), e);
    }
    if (action === 'authStatus') return respond(getDriveAuthStatus(), e);
    if (action === 'uploadDrawing' || action === 'uploadAttachment') {
      requirePermission(authPayload, 'manage_items');
      e.parameter.kind = e.parameter.kind || 'drawing';
      return respond(uploadPartAttachmentToDrive(e.parameter), e);
    }
    if (action === 'authorizeDrive') return respond(authorizeGoogleDriveAccess(), e);
    if (action === 'upsertItem') {
      var itemActor = requirePermission(authPayload, 'manage_items');
      return respond(upsertMainItem({
        actor: itemActor.username,
        actorRole: normalizeRole(itemActor.role),
      sheetName: e.parameter.sheet,
      no: e.parameter.no,
      name: e.parameter.name,
      model: e.parameter.model,
      line: e.parameter.line,
      location: e.parameter.location,
      category: e.parameter.category,
      brand: e.parameter.brand,
      photo: e.parameter.photo,
      image_main: e.parameter.image_main,
      image_install: e.parameter.image_install,
      image_main_url: e.parameter.image_main_url,
      image_main_file_id: e.parameter.image_main_file_id,
      image_install_url: e.parameter.image_install_url,
      image_install_file_id: e.parameter.image_install_file_id,
      max: e.parameter.max,
      min: e.parameter.min,
      unit: e.parameter.unit,
      stock: e.parameter.stock,
      unit_price: e.parameter.unit_price,
      currency: e.parameter.currency,
      supplier: e.parameter.supplier,
      price_updated_at: e.parameter.price_updated_at,
      price_remark: e.parameter.price_remark,
      drawing_url: e.parameter.drawing_url,
      drawing_file_name: e.parameter.drawing_file_name,
      drawing_revision: e.parameter.drawing_revision,
      drawing_status: e.parameter.drawing_status,
      datasheet_url: e.parameter.datasheet_url,
      quotation_url: e.parameter.quotation_url,
      coil_size: e.parameter.coil_size,
      machines: e.parameter.machines
    }), e);
    }
    if (action === 'deleteItem') {
      var delActor = requirePermission(authPayload, 'delete_items');
      return respond(deleteMainItem({ sheetName: e.parameter.sheet, no: e.parameter.no, actor: delActor.username, actorRole: normalizeRole(delActor.role) }), e);
    }
    if (action === 'getSparePartsLite') e.parameter.lite = '1';
    if (action === 'getSparePartDetail') e.parameter.lite = '';

    var sheetName = resolveReadSheetName({ sheet: e.parameter.sheet });
    var isDetailRead = action === 'getSparePartDetail';
    var detailLookup = String(e.parameter.partId || e.parameter.no || e.parameter.id || e.parameter.model || '').trim();
    var isLiteRead = String(e.parameter.lite || e.parameter.mode || '').toLowerCase() === '1' || String(e.parameter.lite || e.parameter.mode || '').toLowerCase() === 'lite';
    var liteCache = null;
    var liteCacheKey = '';
    if (isLiteRead && String(e.parameter.refresh || '') !== '1') {
      try {
        liteCache = CacheService.getScriptCache();
        liteCacheKey = 'spare_parts_lite::' + sheetName;
        var cachedLite = liteCache.get(liteCacheKey);
        if (cachedLite) return respond(JSON.parse(cachedLite), e);
      } catch (cacheReadErr) {
        Logger.log('lite cache read warning [' + sheetName + ']: ' + (cacheReadErr && cacheReadErr.message ? cacheReadErr.message : cacheReadErr));
      }
    }
    var ctx = getMainSheetContext(sheetName);
    var map = ctx.map;
    var rows = ctx.rows;
    if (!rows.length) return respond([], e);

    // อ่าน override ทั้งก้อนครั้งเดียว — เดิมเรียก getProperty ทีละแถว (ช้าเมื่อรายการเยอะ)
    var locationOverrides = {};
    try { locationOverrides = PropertiesService.getScriptProperties().getProperties() || {}; } catch (propsErr) {}
    var result = rows.map(function (row, index) {
      var stockValue = Number(pickRowValue(row, map, ['stockqty', 'qtystock', 'qoh', 'stock'], 0)) || 0;
      var minValue = Number(pickRowValue(row, map, ['min', 'qtymin'], 0)) || 0;
      var needToPOValue = Math.max(minValue - stockValue, 0);

      var noText = String(pickRowValue(row, map, ['no'], index + 1));
      var rawLocation = pickRowValue(row, map, ['location', 'jrlocation'], '-');
      var locationOverride = locationOverrides[getLocationOverrideKey(sheetName, noText)] || '';
      var photoValue = pickRowValue(row, map, ['sparepartsphotos', 'photo', 'photourl', 'image', 'imageurl', 'picture', 'pic'], '');
      var mainFileIdValue = pickRowValue(row, map, ['image_main_file_id', 'imagemainfileid'], '');
      var installFileIdValue = pickRowValue(row, map, ['image_install_file_id', 'imageinstallfileid'], '');
      var mainImageValue = pickRowValue(row, map, ['image_main_url', 'imagemainurl', 'image_main', 'imagemain', 'mainimage', 'main_image', 'sparepartsphotos', 'photo', 'photourl', 'image', 'imageurl', 'picture', 'pic'], '') || buildDriveViewUrlFromFileId(mainFileIdValue);
      var installImageValue = pickRowValue(row, map, ['image_install_url', 'imageinstallurl', 'image_install', 'imageinstall', 'installimage', 'install_image'], '') || buildDriveViewUrlFromFileId(installFileIdValue);
      if (!photoValue && mainImageValue) photoValue = mainImageValue;
      return {
        no: noText,
        name: pickRowValue(row, map, ['namedescriptions', 'name', 'description', 'partname', 'jrpartname', 'jrpartnameolderp'], '-'),
        model: pickRowValue(row, map, ['model', 'codeno', 'jrcodeno'], '-'),
        line: pickRowValue(row, map, ['mainline', 'line', 'process', 'ไลน์'], '-'),
        location: resolveItemLocation(rawLocation, locationOverride),
        category: pickRowValue(row, map, ['category'], 'General'),
        brand: pickRowValue(row, map, ['brand'], '-'),
        stock: stockValue,
        max: pickRowValue(row, map, ['max', 'qtymax'], 0),
        min: minValue,
        needToPO: needToPOValue,
        unit: pickRowValue(row, map, ['unit'], 'PCS'),
        remark: pickRowValue(row, map, ['remark'], ''),
        photo: photoValue,
        image_main: mainImageValue,
        image_install: installImageValue,
        image_main_url: mainImageValue,
        image_main_file_id: mainFileIdValue,
        image_install_url: installImageValue,
        image_install_file_id: installFileIdValue,
        drawing_url: isLiteRead ? '' : pickRowValue(row, map, ['drawingurl', 'drawing_url'], ''),
        drawing_file_name: isLiteRead ? '' : pickRowValue(row, map, ['drawingfilename', 'drawing_file_name'], ''),
        drawing_revision: isLiteRead ? '' : pickRowValue(row, map, ['drawingrevision', 'drawingrev', 'drawing_revision', 'drawing_rev'], ''),
        drawing_status: normalizeDrawingStatusValue(pickRowValue(row, map, ['drawingstatus', 'drawing_status'], '')),
        datasheet_url: isLiteRead ? '' : pickRowValue(row, map, ['datasheeturl', 'datasheet_url'], ''),
        quotation_url: isLiteRead ? '' : pickRowValue(row, map, ['quotationurl', 'quotation_url'], ''),
        // unit_price ต้องมาในโหมด lite ด้วย — การ์ดหน้ารายการใช้เช็คว่า "ยังไม่มีราคา" จริงหรือไม่
        // (เดิมตัดทิ้งทำให้การ์ดฟ้องไม่มีราคาทั้งที่ลงไว้แล้ว) เป็นตัวเลขสั้นๆ ไม่ทำ payload บวมแบบพวก URL
        unit_price: pickRowValue(row, map, ['unitprice', 'unit_price'], ''),
        currency: pickRowValue(row, map, ['currency'], 'THB'),
        supplier: isLiteRead ? '' : pickRowValue(row, map, ['supplier'], ''),
        price_updated_at: isLiteRead ? '' : pickRowValue(row, map, ['priceupdatedat', 'price_updated_at'], ''),
        price_remark: isLiteRead ? '' : pickRowValue(row, map, ['priceremark', 'price_remark'], ''),
        coil_size: pickRowValue(row, map, ['coilsize', 'machine_model', 'machinemodel', 'machinemodelcoilsize', 'model_size'], '-'),
        // รายชื่อเครื่องจักรที่ใช้อะไหล่นี้ได้ (comma-separated) — มาจาก master list ในชีต Machines
        machines: pickRowValue(row, map, ['machines', 'machinelist', 'machine_list', 'machinenames'], ''),
        // เวลารับเข้าล่าสุด — หน้า Stock ใช้ขึ้นป้าย "ของใหม่" 7 วัน
        // ห้ามตัดทิ้งในโหมด lite เพราะการ์ดหน้ารายการคือที่ที่ต้องใช้
        last_received_at: pickRowValue(row, map, NEW_ARRIVAL_ALIASES, '')
      };
    }).filter(function (item) {
      return item.name && item.name !== '-';
    });

    if (isDetailRead && detailLookup) {
      result = result.filter(function(item) {
        return String(item.no || '') === detailLookup || String(item.id || '') === detailLookup || String(item.partId || '') === detailLookup || String(item.model || '') === detailLookup;
      });
    }

    if (isLiteRead && liteCache && liteCacheKey) {
      try {
        liteCache.put(liteCacheKey, JSON.stringify(result), 300);
      } catch (cacheWriteErr) {
        Logger.log('lite cache write warning [' + sheetName + ']: ' + (cacheWriteErr && cacheWriteErr.message ? cacheWriteErr.message : cacheWriteErr));
      }
    }

    return respond(result, e);
  } catch (err) {
    return respond(buildErrorResponse(err), e);
  }
}

// =============================
// POST (transaction)
// =============================
function doPost(e) {
  try {
    function parseMultipartFields(rawText, contentType) {
      var out = {};
      var m = String(contentType || '').match(/boundary=([^;]+)/i);
      if (!m || !m[1]) return out;
      var boundary = '--' + m[1];
      var parts = String(rawText || '').split(boundary);
      for (var i = 0; i < parts.length; i += 1) {
        var part = parts[i];
        if (!part || part === '--' || part === '--\r\n') continue;
        var nameMatch = part.match(/name=\"([^\"]+)\"/i);
        if (!nameMatch || !nameMatch[1]) continue;
        var key = nameMatch[1];
        var splitIndex = part.indexOf('\r\n\r\n');
        if (splitIndex < 0) continue;
        var value = part.substring(splitIndex + 4).replace(/\r\n--$/, '').replace(/\r\n$/, '');
        if (!/filename=\"/i.test(part)) out[key] = value;
      }
      return out;
    }

    var body = {};
    var raw = e && e.postData ? String(e.postData.contents || '') : '';
    try {
      body = raw ? JSON.parse(raw) : {};
    } catch (jsonErr) {
      body = e && e.parameter ? e.parameter : {};
      if (!body || !Object.keys(body).length) {
        body = parseMultipartFields(raw, e && e.postData ? e.postData.type : '');
      }
      body.dataUrl = body.dataUrl || body.file || body.fileBase64 || '';
    }
    var action = body && body.action ? String(body.action) : '';
    var authPayload = { authToken: body.authToken || body.token || '' };
    if (!action && (body.itemId || body.imageType || body.kind || body.dataUrl)) action = 'uploadImage';
    if (action === 'login') {
      return respond(loginUser({ username: body.username, password: body.password }), e);
    }
    if (action === 'logout') {
      return respond(logoutUser(authPayload), e);
    }
    if (action === 'session') {
      return respond(getSessionUser(authPayload), e);
    }
    if (action === 'listUsers') {
      return respond(listUsers(authPayload), e);
    }
    if (action === 'auditItemImages') {
      return respond(auditItemImages(body), e);
    }
    if (action === 'runAutoPrNow') {
      return respond(runAutoPrNow(body), e);
    }
    if (action === 'getIssueAnomalies') {
      return respond(getIssueAnomalies(body), e);
    }
    if (action === 'acknowledgeIssueAnomaly') {
      return respond(acknowledgeIssueAnomaly(body), e);
    }
    if (action === 'machineSpareReport') {
      return respond(machineSpareReport(body), e);
    }
    if (action === 'checkCrossLineStock') {
      return respond(checkCrossLineStock(body), e);
    }
    if (action === 'getPendingPrUsage') {
      return respond(getPendingPrUsage(body), e);
    }
    if (action === 'getMachines') return respond(getMachines(body), e);
    if (action === 'getItemAudit') return respond(getItemAudit(body), e);
    if (action === 'getBackupStatus') return respond(getBackupStatus(body), e);
    if (action === 'runBackupNow') return respond(runBackupNow(body), e);
    if (action === 'bulkAssignLocationsByCategory') return respond(bulkAssignLocationsByCategory(body), e);
    if (action === 'addMachine') return respond(addMachine(body), e);
    if (action === 'updateMachine') return respond(updateMachine(body), e);
    if (action === 'deleteMachine') return respond(deleteMachine(body), e);
    if (action === 'aiReadNameplate') {
      return respond(aiReadNameplate(body), e);
    }
    if (action === 'upsertUser') {
      return respond(upsertUser({
        authToken: authPayload.authToken,
        username: body.username,
        password: body.password,
        role: body.role,
        isActive: body.isActive,
        line: body.line,
        permissionsJson: body.permissionsJson
      }), e);
    }
    if (action === 'deleteUser') {
      return respond(deleteUser({ authToken: authPayload.authToken, username: body.username }), e);
    }
    if (action === 'saveStockCountResult') return respond(saveStockCountResult(body), e);
    if (action === 'getStockCountHistory') return respond(getStockCountHistory(body), e);
    if (action === 'adjustStockFromCount') return respond(adjustStockFromCount(body), e);
    if (action === 'approveStockCount') return respond(approveStockCount(body), e);
    if (action === 'getStockCountGroupState') return respond(getStockCountGroupState(body), e);
    if (action === 'getStockCountComparison') return respond(getStockCountComparison(body), e);
    if (action === 'approveStockCountGroup') return respond(approveStockCountGroup(body), e);
    if (action === 'importLegacyStockCount') return respond(importLegacyStockCount(body), e);
    if (action === 'exportManifest') return respond(exportManifest(body), e);
    if (action === 'exportPrBundle') return respond(exportPrBundle(body), e);
    if (action === 'exportAuditTrails') return respond(exportAuditTrails(body), e);
    if (action === 'exportUserRoster') return respond(exportUserRoster(body), e);
    if (action === 'exportRawSheets') return respond(exportRawSheets(body), e);
    if (action === 'exportPartImages') return respond(exportPartImages(body), e);
    if (action === 'logExportEvent') return respond(logExportEvent(body), e);
    if (action === 'createOrderRequest') return respond(createOrderRequest(body), e);
    if (action === 'uploadRequestAttachment') return respond(uploadRequestAttachment(body), e);
    if (action === 'getOrderRequests') return respond(getOrderRequests(body), e);
    if (action === 'getPurchaseHistory') return respond(getPurchaseHistory(body), e);
    if (action === 'editPurchaseHistory') return respond(editPurchaseHistory(body), e);
    if (action === 'deletePurchaseHistory') return respond(deletePurchaseHistory(body), e);
    if (action === 'fillPurchaseHistoryPrices') return respond(fillPurchaseHistoryPrices(body), e);
    if (action === 'getProductionVolume') return respond(getProductionVolume(body), e);
    if (action === 'upsertProductionVolume') return respond(upsertProductionVolume(body), e);
    if (action === 'getProductionCostConfig') return respond(getProductionCostConfig(body), e);
    if (action === 'upsertProductionCostConfig') return respond(upsertProductionCostConfig(body), e);
    if (action === 'checkPurchaseHistoryImportDuplicates') return respond(checkPurchaseHistoryImportDuplicates(body), e);
    if (action === 'addManualPurchaseHistory') return respond(addManualPurchaseHistory(body), e);
    if (action === 'addManualPurchaseHistoryBatch') return respond(addManualPurchaseHistoryBatch(body), e);
    if (action === 'uploadPurchaseHistoryAttachment') return respond(uploadPurchaseHistoryAttachment(body), e);
    if (action === 'getMachineStatusBoard') return respond(getMachineStatusBoard(body), e);
    if (action === 'updateMachineStatus') return respond(updateMachineStatus(body), e);
    if (action === 'getMachineStatusHistory') return respond(getMachineStatusHistory(body), e);
    if (action === 'getMiscExpenses') return respond(getMiscExpenses(body), e);
    if (action === 'addMiscExpense') return respond(addMiscExpense(body), e);
    if (action === 'addMiscExpenseBatch') return respond(addMiscExpenseBatch(body), e);
    if (action === 'updateMiscExpense') return respond(updateMiscExpense(body), e);
    if (action === 'deleteMiscExpense') return respond(deleteMiscExpense(body), e);
    if (action === 'getConsumables') return respond(getConsumables(body), e);
    if (action === 'withdrawConsumables') return respond(withdrawConsumables(body), e);
    if (action === 'restockConsumables') return respond(restockConsumables(body), e);
    if (action === 'adjustConsumableStock') return respond(adjustConsumableStock(body), e);
    if (action === 'upsertConsumable') return respond(upsertConsumable(body), e);
    if (action === 'seedConsumables') return respond(seedConsumables(body), e);
    if (action === 'importConsumables') return respond(importConsumables(body), e);
    if (action === 'uploadConsumableImage') return respond(uploadConsumableImage(body), e);
    if (action === 'uploadMiscExpenseReceipt') return respond(uploadMiscExpenseReceipt(body), e);
    if (action === 'importPurchaseHistoryPdfBatch') return respond(importPurchaseHistoryPdfBatch(body), e);
    if (action === 'createPurchaseHistoryBatch') return respond(createPurchaseHistoryBatch(body), e);
    if (action === 'reconcilePurchaseHistory') return respond(reconcilePurchaseHistory(body), e);
    if (action === 'bulkUpdateOrderRequestStatus') return respond(bulkUpdateOrderRequestStatus(body), e);
    if (action === 'ensureOrderRequestsSheet') return respond(ensureOrderRequestsSheetReady(body), e);
    if (action === 'approveOrderRequest') return respond(approveOrderRequest(body), e);
    if (action === 'rejectOrderRequest') return respond(rejectOrderRequest(body), e);
    if (action === 'holdOrderRequest') return respond(holdOrderRequest(body), e);
    if (action === 'closeOrderRequest') return respond(closeOrderRequest(body), e);
    if (action === 'markOrderRequestPurchased') return respond(markOrderRequestPurchased(body), e);
    if (action === 'markOrderRequestReceived') return respond(markOrderRequestReceived(body), e);
    if (action === 'editOrderRequest') return respond(editOrderRequest(body), e);
    if (action === 'deleteLogEntry') return respond(deleteLogEntry(body), e);
    if (action === 'returnLogEntry') return respond(returnLogEntry(body), e);
    if (action === 'convertOrderRequestsToPR') return respond(convertOrderRequestsToPR(body), e);
    if (action === 'updateOrderRequestStatus') return respond(updateOrderRequestStatus(body, body.status), e);
    if (action === 'getInbox') return respond(getInbox(body), e);
    if (action === 'createPR') return respond(createPR(body), e);
    if (action === 'uploadPrAttachment') return respond(uploadPrAttachment(body), e);
    if (action === 'getPRForApproval') return respond(getPRForApproval(body), e);
    if (action === 'approvePR') return respond(approvePR(body), e);
    if (action === 'rejectPR') return respond(rejectPR(body), e);
    if (action === 'getPRStatus') return respond(getPRStatus(body), e);
    if (action === 'getPrGrSystemStatus') return respond(getPrGrSystemStatus(body), e);
    if (action === 'startPrGrSystem') return respond(startPrGrSystem(body), e);
    if (action === 'markPROrdered') return respond(markPROrdered(body), e);
    if (action === 'cancelPR') return respond(cancelPR(body), e);
    if (action === 'revertPRToPending') return respond(revertPRToPending(body), e);
    if (action === 'closePrLine') return respond(closePrLine(body), e);
    if (action === 'receivePrLineNonStock') return respond(receivePrLineNonStock(body), e);
    if (action === 'listPRs') return respond(listPRs(body), e);
    if (action === 'getPRDetail') return respond(getPRDetail(body), e);
    if (action === 'getGrLog') return respond(getGrLog(body), e);
    if (action === 'getOpenPrLines') return respond(getOpenPrLines(body), e);
    if (action === 'getPrApprovers') return respond(getPrApprovers(body), e);
    requirePermission(authPayload, 'view');
    if (action === 'upsertItem') {
      var itemActor = requirePermission(authPayload, 'manage_items');
      return respond(upsertMainItem({
        actor: itemActor.username,
        actorRole: normalizeRole(itemActor.role),
        sheetName: body.sheet || body.sheetName,
        no: body.no,
        name: body.name,
        model: body.model,
        line: body.line,
        location: body.location,
        category: body.category,
        brand: body.brand,
        photo: body.photo,
        image_main: body.image_main,
        image_install: body.image_install,
        image_main_url: body.image_main_url,
        image_main_file_id: body.image_main_file_id,
        image_install_url: body.image_install_url,
        image_install_file_id: body.image_install_file_id,
        max: body.max,
        min: body.min,
        unit: body.unit,
        stock: body.stock,
        unit_price: body.unit_price,
        currency: body.currency,
        supplier: body.supplier,
        price_updated_at: body.price_updated_at,
        price_remark: body.price_remark,
        coil_size: body.coil_size || body.machine_model,
        drawing_url: body.drawing_url,
        drawing_file_name: body.drawing_file_name,
        drawing_revision: body.drawing_revision,
        drawing_status: body.drawing_status,
        datasheet_url: body.datasheet_url,
        quotation_url: body.quotation_url,
        machines: body.machines
      }), e);
    }
    if (action === 'uploadDrawing' || action === 'uploadAttachment') {
      requirePermission(authPayload, 'manage_items');
      body.kind = body.kind || 'drawing';
      return respond(uploadPartAttachmentToDrive(body), e);
    }
    if (action === 'uploadImage' || action === 'upload') {
      requirePermission(authPayload, 'manage_items');
      return respond(uploadImageToDrive(body), e);
    }
    if (action === 'authStatus') {
      return respond(getDriveAuthStatus(), e);
    }
    if (action === 'authorizeDrive') {
      return respond(authorizeGoogleDriveAccess(), e);
    }
    if (action === 'deleteItem') {
      var delActorPost = requirePermission(authPayload, 'delete_items');
      return respond(deleteMainItem({
        sheetName: body.sheet || body.sheetName,
        no: body.no,
        actor: delActorPost.username,
        actorRole: normalizeRole(delActorPost.role)
      }), e);
    }
    requirePermission(authPayload, 'transact');
    var postTxnType = String(body.type || '');
    if (postTxnType.indexOf('Input') > -1) requirePermission(authPayload, 'receive_part');
    if (postTxnType.indexOf('Output') > -1) requirePermission(authPayload, 'issue_part');
    return respond(processTransaction(body), e);
  } catch (err) {
    Logger.log('doPost error: ' + err);
    return respond(buildErrorResponse(err), e);
  }
}

// =============================
// STOCK COUNT
// =============================
var STOCK_COUNT_SHEET_NAME = 'StockCount';
var STOCK_COUNT_HEADERS = ['session_id','month','line','category','sheets','created_by','created_at','submitted_at','status','total_items','matched','diff_count','items_json','approved_by','approved_at','adjusted_count','count_group_id','round_no'];
// สถานะที่ถือว่ายังรออนุมัติ — 'submitted' คือค่าเก่าจากตอนที่คิวอนุมัติยังอยู่ใน localStorage
// ของเครื่องช่าง แถวเก่าที่ค้างอยู่ต้องยังโผล่ในคิวให้ Engineer กดได้
var STOCK_COUNT_PENDING_STATUSES = ['', 'submitted', 'pending_approval'];

function getOrCreateStockCountSheet() {
  // ทั้งไฟล์นี้ทำงานบนสเปรดชีตที่สคริปต์ผูกอยู่ — ห้ามใช้ openById กับค่าคงที่ที่ไม่มีใครประกาศ
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(STOCK_COUNT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(STOCK_COUNT_SHEET_NAME);
    sheet.appendRow(STOCK_COUNT_HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,STOCK_COUNT_HEADERS.length).setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
    return sheet;
  }
  ensureStockCountHeaders(sheet);
  return sheet;
}

// ชีทที่สร้างไว้ก่อนย้ายคิวอนุมัติขึ้นเซิร์ฟเวอร์มีแค่ 13 คอลัมน์ — เติมหัวที่ขาดต่อท้ายให้เอง
// ต่อท้ายอย่างเดียว ห้ามสลับ/แทรกคอลัมน์เดิม ไม่งั้นข้อมูลเก่าเลื่อนตำแหน่งหมด
function ensureStockCountHeaders(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) { sheet.getRange(1,1,1,STOCK_COUNT_HEADERS.length).setValues([STOCK_COUNT_HEADERS]); return; }
  var current = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h || ''); });
  var missing = STOCK_COUNT_HEADERS.filter(function(h){ return current.indexOf(h) === -1; });
  if (!missing.length) return;
  sheet.getRange(1, lastCol + 1, 1, missing.length).setValues([missing])
    .setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
}

function stockCountIndexMap(headers) {
  var map = {};
  (headers || []).forEach(function(h, i) { map[String(h || '')] = i; });
  return map;
}

function isStockCountPending(status) {
  return STOCK_COUNT_PENDING_STATUSES.indexOf(String(status || '').trim()) > -1;
}

// ── นับซ้ำทาน (double-count) ────────────────────────────────────────────────────
// "รอบนับ" = เดือน + ไลน์ + หมวด เดียวกัน · แต่ละคนที่นับ = 1 แถวในชีท ไม่ยัดรวมกัน
// เพราะ items_json ของ 75 รายการกินราว 15KB ต่อคน ถ้ารวมหลายคนไว้เซลล์เดียวจะชนเพดาน
// 50,000 ตัวอักษรต่อเซลล์ของ Sheets (ยิ่งเลือก 'ทุกไลน์' ยิ่งพังเร็ว)
function stockCountGroupId(month, line, category) {
  var norm = function(v) { return String(v || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '') || 'ALL'; };
  return 'SCG-' + norm(month) + '-' + norm(line) + '-' + norm(category);
}

// คีย์จับคู่อะไหล่ข้ามรอบนับ — ต้องตรงกับ scItemKey ฝั่งหน้าเว็บเป๊ะ ๆ ไม่งั้นรอบ 2
// จะดึงยอดรอบแรกมาโชว์ไม่ได้ · ใส่ชีทต้นทางด้วยเพราะชื่ออะไหล่ซ้ำข้ามชีทได้
function stockCountItemKey(name, model, sheet) {
  var m = String(model === null || model === undefined ? '' : model).trim();
  if (m === '-') m = '';
  return [String(name || '').trim().toLowerCase(), m.toLowerCase(), String(sheet || '').trim().toLowerCase()].join('||');
}

// อ่านทุกแถวของรอบนับหนึ่ง ๆ เรียงตามลำดับการนับ
function readStockCountGroupRows(data, idx, groupId) {
  var rows = [];
  for (var i = 1; i < data.length; i += 1) {
    var rowGroup = idx.count_group_id !== undefined ? String(data[i][idx.count_group_id] || '').trim() : '';
    if (rowGroup !== groupId) continue;
    // แถวที่ยกมาจาก localStorage เก็บเป็นหลักฐานอย่างเดียว ห้ามเอามานับเป็นรอบทาน
    if (String(data[i][idx.status] || '').indexOf('archived_') === 0) continue;
    rows.push({ rowIndex: i, values: data[i] });
  }
  rows.sort(function(a, b) {
    var ra = idx.round_no !== undefined ? Number(a.values[idx.round_no] || 0) : 0;
    var rb = idx.round_no !== undefined ? Number(b.values[idx.round_no] || 0) : 0;
    return ra - rb;
  });
  return rows;
}

function parseStockCountItems(raw) {
  try {
    var parsed = JSON.parse(String(raw || '[]'));
    return Array.isArray(parsed) ? parsed : [];
  } catch (err) { return []; }
}

// ปรับยอดสต็อกจากการเช็คสต็อก = งานของ Admin เท่านั้น
// ห้าม gate ด้วย 'manage_items' — role 'leader' ได้สิทธิ์นั้นติดมาโดยปริยาย
// (ดู getRoleDefaultPermissions) ซึ่งจะทำให้ Leader ปรับยอดสต็อกได้ด้วย
// ไม่เรียก requireAdminUser เพราะตัวนั้นบังคับ 'manage_users' ซึ่งเป็นสิทธิ์คนละเรื่องกัน
function requireStockCountAdmin(payload) {
  var session = getSessionUser(payload);
  var user = findUserByUsername(session.user.username);
  if (!user) throw new Error('ไม่พบผู้ใช้');
  if (normalizeRole(user.role) !== 'admin') {
    throw new Error('เฉพาะ Admin เท่านั้นที่ปรับยอดสต็อกจากการเช็คสต็อกได้');
  }
  return user;
}

// หน้าเว็บเรียกก่อนเปิด Session — บอกว่ารอบนี้มีใครนับไปแล้วบ้าง เราเป็นรอบที่เท่าไหร่
// และส่งยอดของรอบก่อนหน้ากลับไปให้ "ทาน" (รอบแรกจะไม่ได้ยอดอะไรกลับไปเลย = นับแบบปิดยอด)
function getStockCountGroupState(payload) {
  var session = getSessionUser(payload);
  requirePermission(payload, 'view_logs');
  var groupId = stockCountGroupId(payload.month, payload.line, payload.category);
  var sheet = getOrCreateStockCountSheet();
  var data = sheet.getDataRange().getValues();
  var empty = { status: 'success', group_id: groupId, next_round: 1, rounds: [], previous_counts: {}, previous_by: '', my_round: 0 };
  if (data.length <= 1) return empty;
  var idx = stockCountIndexMap(data[0]);
  if (idx.count_group_id === undefined) return empty;

  var rows = readStockCountGroupRows(data, idx, groupId);
  if (!rows.length) return empty;

  var me = String(session.user.username || '').trim().toLowerCase();
  var rounds = [];
  var myRound = 0;
  rows.forEach(function(r) {
    var by = String(r.values[idx.created_by] || '');
    var roundNo = idx.round_no !== undefined ? Number(r.values[idx.round_no] || 0) : 0;
    if (by.trim().toLowerCase() === me) myRound = roundNo;
    rounds.push({
      round_no: roundNo,
      by: by,
      submitted_at: String(r.values[idx.submitted_at] || ''),
      status: String(r.values[idx.status] || ''),
      total_items: Number(r.values[idx.total_items] || 0),
      matched: Number(r.values[idx.matched] || 0),
      diff_count: Number(r.values[idx.diff_count] || 0)
    });
  });

  // ส่งซ้ำของคนเดิม = แก้ยอดของตัวเอง ไม่ใช่นับเป็นคนที่ 2 (นี่คือกติกา "ไม่ซ้ำ User")
  var nextRound = myRound > 0 ? myRound : rows.length + 1;

  // ยอดอ้างอิงมาจากรอบล่าสุดที่ "ไม่ใช่ของเราเอง" — ทานของคนอื่น ไม่ใช่ทานของตัวเอง
  var refRow = null;
  for (var j = rows.length - 1; j >= 0; j -= 1) {
    if (String(rows[j].values[idx.created_by] || '').trim().toLowerCase() !== me) { refRow = rows[j]; break; }
  }
  var prevCounts = {};
  var prevBy = '';
  if (refRow) {
    prevBy = String(refRow.values[idx.created_by] || '');
    parseStockCountItems(refRow.values[idx.items_json]).forEach(function(it) {
      if (!it || it.counted === null || it.counted === undefined || it.counted === '') return;
      prevCounts[stockCountItemKey(it.name, it.model, it.sheet)] = Number(it.counted);
    });
  }

  return {
    status: 'success', group_id: groupId, next_round: nextRound, my_round: myRound,
    rounds: rounds, previous_counts: prevCounts, previous_by: prevBy
  };
}

function saveStockCountResult(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  requireWarehouseWriter({ authToken: payload.authToken }, 'view_logs');
  var sessionId = 'SC-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + (String(payload.line||'ALL').replace(/[^A-Za-z0-9]/g,'')).toUpperCase().substring(0,4);
  var sheet = getOrCreateStockCountSheet();
  var items = payload.items;
  if (typeof items === 'string') { try { items = JSON.parse(items); } catch(e) { items = []; } }
  var groupId = String(payload.count_group_id || '').trim() ||
    stockCountGroupId(payload.month, payload.line, payload.category);
  var countedBy = String(payload.created_by || session.user.username);
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

  var data = sheet.getDataRange().getValues();
  var idx = data.length ? stockCountIndexMap(data[0]) : {};
  var groupRows = data.length > 1 && idx.count_group_id !== undefined
    ? readStockCountGroupRows(data, idx, groupId) : [];

  // คนเดิมส่งซ้ำ = แก้ยอดของตัวเอง ต้องทับแถวเดิม ไม่ใช่แถวใหม่
  // ("นับหลายครั้งโดยไม่ซ้ำ User" — 1 คน = 1 รอบเสมอ ไม่ว่าจะกดส่งกี่ครั้ง)
  // ทับได้เฉพาะแถวที่ยังไม่ถูกตัดสิน — ที่อนุมัติ/ส่งคืนไปแล้วคือหลักฐาน ห้ามแก้ย้อนหลัง
  var mine = null;
  var meKey = countedBy.trim().toLowerCase();
  groupRows.forEach(function(r) {
    if (String(r.values[idx.created_by] || '').trim().toLowerCase() !== meKey) return;
    if (!isStockCountPending(r.values[idx.status])) return;
    mine = r;
  });

  if (mine) {
    var keepId = String(mine.values[idx.session_id] || sessionId);
    var keepRound = idx.round_no !== undefined ? Number(mine.values[idx.round_no] || 1) : 1;
    var rowNumber = mine.rowIndex + 1;
    var setCell = function(colKey, value) {
      if (idx[colKey] === undefined) return;
      sheet.getRange(rowNumber, idx[colKey] + 1).setValue(value);
    };
    setCell('submitted_at', now);
    setCell('status', 'pending_approval');
    setCell('total_items', Number(payload.total_items || 0));
    setCell('matched', Number(payload.matched || 0));
    setCell('diff_count', Number(payload.diff_count || 0));
    setCell('items_json', JSON.stringify(items || []));
    setCell('sheets', String(payload.sheets || ''));
    return {
      status: 'success', session_id: keepId, count_group_id: groupId,
      round_no: keepRound, replaced: true, message: 'อัปเดตผลนับของคุณในรอบนี้แล้ว'
    };
  }

  var roundNo = groupRows.length + 1;
  var row = [];
  // ประกอบแถวตามลำดับหัวจริงของชีท ไม่ใช่ลำดับตายตัว — ชีทเก่าเรียงคอลัมน์ไม่เหมือนกัน
  var valueByHeader = {
    session_id: sessionId,
    month: String(payload.month || ''),
    line: String(payload.line || 'all'),
    category: String(payload.category || 'all'),
    sheets: String(payload.sheets || ''),
    created_by: countedBy,
    created_at: String(payload.created_at || ''),
    submitted_at: now,
    status: 'pending_approval',
    total_items: Number(payload.total_items || 0),
    matched: Number(payload.matched || 0),
    diff_count: Number(payload.diff_count || 0),
    items_json: JSON.stringify(items || []),
    approved_by: '',
    approved_at: '',
    adjusted_count: '',
    count_group_id: groupId,
    round_no: roundNo
  };
  var headers = data.length ? data[0].map(function(h){ return String(h || ''); }) : STOCK_COUNT_HEADERS;
  headers.forEach(function(h) { row.push(valueByHeader[h] !== undefined ? valueByHeader[h] : ''); });
  sheet.appendRow(row);
  return {
    status: 'success', session_id: sessionId, count_group_id: groupId,
    round_no: roundNo, replaced: false, message: 'บันทึกผลเช็คสต็อกแล้ว'
  };
}

function getStockCountHistory(payload) {
  getSessionUser({ authToken: payload.authToken });
  requirePermission({ authToken: payload.authToken }, 'view_logs');
  var sheet = getOrCreateStockCountSheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var headers = data[0];
  return data.slice(1).map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) { obj[String(h)] = row[i]; });
    obj.is_pending = isStockCountPending(obj.status);
    // ปกติไม่ส่ง items ทั้งหมด (ใหญ่เกินสำหรับหน้าประวัติ) — ยกเว้น Export Center ที่ขอมาตรงๆ
    // ด้วย includeItems=1 เพราะรายงานความแม่นการนับต้องเทียบยอดนับ vs ยอดระบบทีละชิ้น
    if (String(payload.includeItems || '') !== '1') obj.items_json = undefined;
    return obj;
  }).reverse();
}

// อนุมัติ / ส่งคืนผลเช็คสต็อก — คิวอนุมัติอยู่บนชีท ไม่ใช่ localStorage ของเครื่องใครเครื่องมัน
// Engineer จึงกดอนุมัติจากเครื่องไหนก็ได้ และ items ที่ใช้ปรับ Stock อ่านจากชีทเสมอ
// ไม่รับมาจาก client — กันการแก้ตัวเลขที่นับได้ระหว่างทางก่อนอนุมัติ
//
// ไม่จับ script lock ตรงนี้: adjustStockFromCount เรียก processTransaction ซึ่งจับ lock เอง
// (ดู returnLogEntryUnlocked ที่ต้องเรียก processTransactionUnlocked ด้วยเหตุผลเดียวกัน)
// กันกดซ้ำด้วยการเช็คสถานะปัจจุบันก่อนแทน
// นำเข้าประวัติเช็คสต็อกที่ค้างอยู่ใน localStorage ของเครื่องช่าง
// เวอร์ชันแรกของฟีเจอร์ (คอมมิต cb174ff) บันทึกผลนับลง localStorage อย่างเดียว ไม่เคยยิงขึ้น
// เซิร์ฟเวอร์เลย ผลนับรอบนั้นจึงมีอยู่ที่เดียวคือเบราว์เซอร์ของช่าง — ถ้าไม่ดึงขึ้นมาเก็บ
// จะหายไปพร้อมการล้าง browser data
//
// สถานะขึ้นต้นด้วย 'archived_' เสมอ = เก็บเป็นหลักฐานอย่างเดียว ห้ามเข้าคิวอนุมัติเด็ดขาด
// เพราะยอดที่นับไว้อาจเก่าเป็นเดือน เอาไปปรับ Stock ย้อนหลังตอนนี้จะยิ่งทำให้ยอดเพี้ยน
function importLegacyStockCount(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  requireWarehouseWriter({ authToken: payload.authToken }, 'view_logs');
  var sessionId = String(payload.session_id || '').trim();
  if (!sessionId) throw new Error('ต้องระบุ session_id');

  var sheet = getOrCreateStockCountSheet();
  var data = sheet.getDataRange().getValues();
  var idx = stockCountIndexMap(data[0]);
  for (var i = 1; i < data.length; i += 1) {
    // กันนำเข้าซ้ำ — ช่างเปิดหน้าใหม่ หรือ record เดียวกันค้างอยู่หลายเครื่อง
    if (String(data[i][idx.session_id]).trim() === sessionId) {
      return { status: 'success', session_id: sessionId, imported: false, message: 'มีอยู่แล้ว' };
    }
  }

  var items = payload.items;
  if (typeof items === 'string') { try { items = JSON.parse(items); } catch (e) { items = []; } }
  // เก็บผลตัดสินเดิมไว้ด้วย — บาง record ถูกอนุมัติ/ส่งคืนไปแล้วสมัยที่คิวยังอยู่ในเครื่อง
  var legacyStatus = String(payload.legacy_status || '').trim();
  var archivedStatus = legacyStatus === 'approved' ? 'archived_approved'
    : legacyStatus === 'rejected' ? 'archived_rejected'
    : 'archived_legacy';

  sheet.appendRow([
    sessionId,
    String(payload.month || ''),
    String(payload.line || 'all'),
    String(payload.category || 'all'),
    String(payload.sheets || 'นำเข้าจาก localStorage ของเครื่องช่าง'),
    String(payload.created_by || session.user.username),
    String(payload.created_at || ''),
    String(payload.submitted_at || ''),
    archivedStatus,
    Number(payload.total_items || 0),
    Number(payload.matched || 0),
    Number(payload.diff_count || 0),
    JSON.stringify(items || []),
    '', // approved_by — ของเก่าไม่รู้ว่าใครกด
    '', // approved_at
    ''  // adjusted_count
  ]);
  return { status: 'success', session_id: sessionId, imported: true, archived_status: archivedStatus };
}

// Admin เปิดดูผลเทียบของรอบนับ — แต่ละอะไหล่ใครนับได้เท่าไหร่ ตรงกันไหม ตรงกับระบบไหม
// ยอดในระบบเปิดเผยเฉพาะตรงนี้ (Admin เท่านั้น) ฝั่งช่างนับแบบปิดยอดเสมอ
function getStockCountComparison(payload) {
  requireStockCountAdmin(payload);
  var groupId = String(payload.count_group_id || '').trim() ||
    stockCountGroupId(payload.month, payload.line, payload.category);
  var sheet = getOrCreateStockCountSheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) throw new Error('ยังไม่มีผลเช็คสต็อกในระบบ');
  var idx = stockCountIndexMap(data[0]);
  if (idx.count_group_id === undefined) throw new Error('ชีท ' + STOCK_COUNT_SHEET_NAME + ' ยังไม่มีคอลัมน์ count_group_id');
  var rows = readStockCountGroupRows(data, idx, groupId);
  if (!rows.length) throw new Error('ไม่พบรอบนับ: ' + groupId);

  var counters = [];
  var byKey = {};
  rows.forEach(function(r) {
    var by = String(r.values[idx.created_by] || '');
    var roundNo = idx.round_no !== undefined ? Number(r.values[idx.round_no] || 0) : 0;
    counters.push({
      round_no: roundNo, by: by,
      submitted_at: String(r.values[idx.submitted_at] || ''),
      status: String(r.values[idx.status] || ''),
      session_id: String(r.values[idx.session_id] || '')
    });
    parseStockCountItems(r.values[idx.items_json]).forEach(function(it) {
      if (!it || !it.name) return;
      var key = stockCountItemKey(it.name, it.model, it.sheet);
      if (!byKey[key]) {
        byKey[key] = {
          key: key, id: it.id || '', name: it.name, model: it.model || '-', brand: it.brand || '-',
          unit: it.unit || 'PCS', location: it.location || '-', sheet: it.sheet || '',
          category: it.category || 'General', system_qty: Number(it.systemQty || 0), counts: []
        };
      }
      if (it.counted === null || it.counted === undefined || it.counted === '') return;
      byKey[key].counts.push({ round_no: roundNo, by: by, counted: Number(it.counted), reason: String(it.reason || '') });
    });
  });

  var items = Object.keys(byKey).map(function(k) { return byKey[k]; });
  items.forEach(function(it) {
    var values = it.counts.map(function(c) { return c.counted; });
    it.counted_by_count = values.length;
    // ทุกคนที่นับให้ตัวเลขเดียวกันไหม
    it.agree = values.length > 0 && values.every(function(v) { return v === values[0]; });
    it.agreed_value = it.agree ? values[0] : null;
    it.matches_system = it.agree && values[0] === it.system_qty;
    // 3 ถัง: ตรงกันหมดและตรงระบบ / ตรงกันแต่ต่างจากระบบ (น่าเชื่อถือ ปรับได้) / นับไม่ตรงกันเอง
    it.bucket = values.length === 0 ? 'uncounted'
      : !it.agree ? 'conflict'
      : it.matches_system ? 'ok'
      : 'adjust';
  });
  items.sort(function(a, b) {
    var order = { conflict: 0, adjust: 1, uncounted: 2, ok: 3 };
    if (order[a.bucket] !== order[b.bucket]) return order[a.bucket] - order[b.bucket];
    return String(a.name).localeCompare(String(b.name), 'th');
  });

  return {
    status: 'success', count_group_id: groupId, counters: counters, items: items,
    summary: {
      total: items.length,
      ok: items.filter(function(i){ return i.bucket === 'ok'; }).length,
      adjust: items.filter(function(i){ return i.bucket === 'adjust'; }).length,
      conflict: items.filter(function(i){ return i.bucket === 'conflict'; }).length,
      uncounted: items.filter(function(i){ return i.bucket === 'uncounted'; }).length,
      counter_count: counters.length
    }
  };
}

// Admin ตัดสินรอบนับทั้งรอบ: ส่ง resolutions = ยอดสุดท้ายที่เลือกไว้ต่อรายการ
// ปรับสต็อกก่อน แล้วค่อยประทับสถานะทุกแถวของรอบ — ล้มกลางทางแถวยัง pending ให้กดซ้ำได้
function approveStockCountGroup(payload) {
  var user = requireStockCountAdmin(payload);
  var groupId = String(payload.count_group_id || '').trim();
  if (!groupId) throw new Error('ต้องระบุ count_group_id');
  var decision = String(payload.decision || 'approved').trim();
  if (decision !== 'approved' && decision !== 'rejected') throw new Error('decision ต้องเป็น approved หรือ rejected');

  var sheet = getOrCreateStockCountSheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) throw new Error('ยังไม่มีผลเช็คสต็อกในระบบ');
  var idx = stockCountIndexMap(data[0]);
  if (idx.count_group_id === undefined) throw new Error('ชีท ' + STOCK_COUNT_SHEET_NAME + ' ยังไม่มีคอลัมน์ count_group_id');
  var rows = readStockCountGroupRows(data, idx, groupId).filter(function(r) {
    return isStockCountPending(r.values[idx.status]);
  });
  if (!rows.length) throw new Error('รอบนับนี้ถูกดำเนินการไปแล้ว หรือไม่พบรอบ: ' + groupId);

  var adjustResult = { adjusted: 0, results: [] };
  if (decision === 'approved') {
    var resolutions = payload.resolutions;
    if (typeof resolutions === 'string') { try { resolutions = JSON.parse(resolutions); } catch (e) { resolutions = []; } }
    resolutions = Array.isArray(resolutions) ? resolutions : [];
    var diffItems = resolutions.filter(function(r) {
      return r && r.counted !== null && r.counted !== undefined && r.counted !== '' &&
        Number(r.counted) !== Number(r.system_qty);
    }).map(function(r) {
      return {
        id: r.id || '', name: r.name, model: r.model || '-', brand: r.brand || '-',
        unit: r.unit || 'PCS', counted: Number(r.counted), system_qty: Number(r.system_qty),
        reason: r.reason || ('อนุมัติโดย ' + user.username), line: String(payload.line || ''),
        sheet: r.sheet || '', category: r.category || 'General'
      };
    });
    adjustResult = adjustStockFromCount({
      authToken: payload.authToken,
      session_id: groupId,
      line: String(payload.line || ''),
      diff_items: diffItems
    });
  }

  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  rows.forEach(function(r) {
    var rowNumber = r.rowIndex + 1;
    sheet.getRange(rowNumber, idx.status + 1).setValue(decision);
    if (idx.approved_by !== undefined) sheet.getRange(rowNumber, idx.approved_by + 1).setValue(user.username);
    if (idx.approved_at !== undefined) sheet.getRange(rowNumber, idx.approved_at + 1).setValue(now);
  });
  // จำนวนที่ปรับจริงเป็นของทั้งรอบ ประทับไว้ที่แถวสุดท้ายแถวเดียว กันนับซ้ำตอนอ่านย้อนหลัง
  if (idx.adjusted_count !== undefined) {
    sheet.getRange(rows[rows.length - 1].rowIndex + 1, idx.adjusted_count + 1)
      .setValue(Number(adjustResult.adjusted || 0));
  }

  var failed = (adjustResult.results || []).filter(function(r){ return r.status === 'error'; });
  return {
    status: 'success', count_group_id: groupId, decision: decision,
    rounds_closed: rows.length,
    adjusted: Number(adjustResult.adjusted || 0),
    failed: failed.length,
    results: adjustResult.results || [],
    message: decision === 'approved'
      ? ('อนุมัติรอบนับแล้ว — ปรับ Stock ' + Number(adjustResult.adjusted || 0) + ' รายการ')
      : 'ส่งคืนให้นับใหม่แล้ว'
  };
}

function approveStockCount(payload) {
  // Admin เท่านั้น — เดิม gate ด้วย 'manage_items' ซึ่ง role 'leader' ก็มีติดมาด้วย
  var user = requireStockCountAdmin({ authToken: payload.authToken });
  var sessionId = String(payload.session_id || '').trim();
  if (!sessionId) throw new Error('ต้องระบุ session_id');
  var decision = String(payload.decision || 'approved').trim();
  if (decision !== 'approved' && decision !== 'rejected') throw new Error('decision ต้องเป็น approved หรือ rejected');

  var sheet = getOrCreateStockCountSheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) throw new Error('ยังไม่มีผลเช็คสต็อกในระบบ');
  var idx = stockCountIndexMap(data[0]);
  if (idx.session_id === undefined || idx.status === undefined) throw new Error('ชีท ' + STOCK_COUNT_SHEET_NAME + ' ไม่มีคอลัมน์ session_id/status');

  var rowIndex = -1;
  for (var i = 1; i < data.length; i += 1) {
    if (String(data[i][idx.session_id]).trim() === sessionId) { rowIndex = i; break; }
  }
  if (rowIndex === -1) throw new Error('ไม่พบผลเช็คสต็อก: ' + sessionId);

  var currentStatus = String(data[rowIndex][idx.status] || '');
  if (!isStockCountPending(currentStatus)) {
    throw new Error('ผลเช็คสต็อกนี้ถูกดำเนินการไปแล้ว (สถานะปัจจุบัน: ' + currentStatus + ')');
  }

  var sessionLine = idx.line !== undefined ? String(data[rowIndex][idx.line] || '') : '';
  var adjustResult = { adjusted: 0, results: [] };

  if (decision === 'approved') {
    var items = [];
    try { items = JSON.parse(String(data[rowIndex][idx.items_json] || '[]')) || []; } catch (parseErr) { items = []; }
    var diffItems = items.filter(function(it) {
      if (!it) return false;
      if (it.counted === null || it.counted === undefined || it.counted === '') return false; // ยังไม่ได้นับ ไม่ใช่ส่วนต่าง
      return Number(it.counted) !== Number(it.systemQty);
    }).map(function(it) {
      return {
        id: it.id || '', name: it.name, model: it.model || '-', brand: it.brand || '-',
        unit: it.unit || 'PCS', counted: it.counted, system_qty: it.systemQty,
        reason: it.reason || ('อนุมัติโดย ' + user.username), line: sessionLine,
        // ชีทต้นทางของอะไหล่ตัวนั้น — ขาดค่านี้ไปยอดจะถูกปรับผิดชีท
        sheet: it.sheet || '', category: it.category || 'General'
      };
    });
    // ปรับ Stock ให้เสร็จก่อนค่อยประทับสถานะ — ถ้าล้มกลางทางแถวยังเป็น pending ให้กดซ้ำได้
    adjustResult = adjustStockFromCount({
      authToken: payload.authToken,
      session_id: sessionId,
      line: sessionLine,
      diff_items: diffItems
    });
  }

  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  sheet.getRange(rowIndex + 1, idx.status + 1).setValue(decision);
  if (idx.approved_by !== undefined) sheet.getRange(rowIndex + 1, idx.approved_by + 1).setValue(user.username);
  if (idx.approved_at !== undefined) sheet.getRange(rowIndex + 1, idx.approved_at + 1).setValue(now);
  if (idx.adjusted_count !== undefined) sheet.getRange(rowIndex + 1, idx.adjusted_count + 1).setValue(Number(adjustResult.adjusted || 0));

  var failed = (adjustResult.results || []).filter(function(r){ return r.status === 'error'; });
  return {
    status: 'success',
    session_id: sessionId,
    decision: decision,
    adjusted: Number(adjustResult.adjusted || 0),
    failed: failed.length,
    results: adjustResult.results || [],
    message: decision === 'approved'
      ? ('อนุมัติแล้ว — ปรับ Stock ' + Number(adjustResult.adjusted || 0) + ' รายการ')
      : 'ส่งคืนให้แก้ไขแล้ว'
  };
}

function adjustStockFromCount(payload) {
  var session = getSessionUser({ authToken: payload.authToken });
  // ปรับ Stock จริง — Admin เท่านั้น ('view_logs' คือสิทธิ์ของช่างที่แค่กรอกยอดนับ กว้างเกินไป
  // ส่วน 'manage_items' ก็ยังกว้างไป เพราะ role 'leader' ได้ติดมาโดยปริยาย)
  requireStockCountAdmin({ authToken: payload.authToken });
  var diffItems = payload.diff_items;
  if (typeof diffItems === 'string') { try { diffItems = JSON.parse(diffItems); } catch(e) { diffItems = []; } }
  if (!diffItems || !diffItems.length) return { status: 'success', adjusted: 0, results: [] };
  var results = [];
  diffItems.forEach(function(item) {
    try {
      var variance = Number(item.counted) - Number(item.system_qty);
      if (variance === 0) return;
      // ไม่รู้ชีทต้นทาง = เดาไม่ได้ว่าจะไปแก้ยอดที่ไหน — ล้มรายการนี้ไปเลยดีกว่าปล่อยให้
      // fallback ไปชีท default แล้วไปแก้ยอดของชีทที่ไม่ได้นับ (ผลนับที่บันทึกก่อนแก้บั๊กไม่มีค่านี้)
      if (!String(item.sheet || '').trim()) {
        throw new Error('ไม่รู้ว่าอะไหล่นี้อยู่ชีทไหน (ผลนับถูกบันทึกไว้ก่อนแก้บั๊ก) — ต้องนับใหม่แล้วส่งผลอีกครั้ง');
      }
      var txnPayload = {
        authToken: payload.authToken,
        partName: String(item.name || ''),
        model: String(item.model || '-'),
        brand: String(item.brand || '-'),
        type: variance > 0 ? 'Input' : 'Output',
        qty: Math.abs(variance),
        unit: String(item.unit || 'PCS'),
        by: session.user.username,
        process: String(payload.line || item.line || ''),
        reason: 'Stock Adjustment',
        reasonRemark: 'Stock Count: ' + String(payload.session_id || '') + ' | ' + String(item.reason || 'ปรับจากการนับจริง'),
        partNo: String(item.id || ''),
        category: String(item.category || 'General'),
        // ต้องระบุชีทต้นทางเสมอ — ถ้าไม่ส่ง resolveReadSheetName จะ fallback ไปชีท default
        // ('Main List Stock') แล้วไปหาอะไหล่ผิดชีท: ถ้าไม่เจอก็ error, ถ้าเจอชื่อซ้ำ
        // ก็ไปแก้ยอดของชีทที่ไม่ได้นับ
        sheetName: String(item.sheet || ''),
        // การปรับยอดขึ้นไม่ใช่การซื้อของเข้ามาจริง — ถ้าไม่กันไว้ processTransaction จะสร้าง
        // Purchase History ให้ (ทำให้ยอดค่าใช้จ่ายเดือนนั้นบวมเกินจริง) และติดป้าย "ของใหม่" ในหน้า Stock
        skipPurchaseHistory: true
      };
      processTransaction(txnPayload);
      results.push({ name: item.name, variance: variance, status: 'adjusted' });
    } catch(err) {
      results.push({ name: item.name, status: 'error', error: err.message || String(err) });
    }
  });
  return { status: 'success', adjusted: results.filter(function(r){ return r.status==='adjusted'; }).length, results: results };
}

// =============================
// SMART AUTOMATION + AI FEATURES
// =============================
// อ่านรายการอะไหล่แบบเบา (เฉพาะฟิลด์ที่งานอัตโนมัติใช้) จากทุกชีตสต็อก — dedupe ด้วยชื่อชีตจริง
// เพราะรายชื่อ candidate มีชื่อซ้ำ/ชื่อเก่าปนอยู่ (getSheetByFlexibleName จับคู่หลายแบบ)
function readAllStockItemsLean() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var candidates = Array.from(new Set([SPARE_APP_CONFIG.readSheetName].concat(STOCK_LOCATION_SHEETS)));
  var seenSheetIds = {};
  var items = [];
  candidates.forEach(function(sheetName) {
    var sheet = getSheetByFlexibleName(spreadsheet, sheetName);
    if (!sheet || seenSheetIds[sheet.getSheetId()]) return;
    seenSheetIds[sheet.getSheetId()] = true;
    var lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;
    var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    var headerRowIndex = findHeaderRowIndex(data);
    var map = buildHeaderIndexMap(data[headerRowIndex]);
    data.slice(headerRowIndex + 1).forEach(function(row) {
      var name = String(pickRowValue(row, map, ['namedescriptions', 'name', 'description', 'partname', 'jrpartname', 'jrpartnameolderp'], '')).trim();
      if (!name || name === '-') return;
      items.push({
        sheet: sheet.getName(),
        no: String(pickRowValue(row, map, ['no'], '')).trim(),
        name: name,
        model: String(pickRowValue(row, map, ['model', 'codeno', 'jrcodeno'], '')).trim(),
        brand: String(pickRowValue(row, map, ['brand'], '')).trim(),
        category: String(pickRowValue(row, map, ['category'], 'General')).trim(),
        line: String(pickRowValue(row, map, ['mainline', 'line', 'process', 'ไลน์'], '')).trim(),
        unit: String(pickRowValue(row, map, ['unit'], 'PCS')).trim(),
        stock: Number(pickRowValue(row, map, ['stockqty', 'qtystock', 'qoh', 'stock'], 0)) || 0,
        min: Number(pickRowValue(row, map, ['min', 'qtymin'], 0)) || 0,
        max: Number(pickRowValue(row, map, ['max', 'qtymax'], 0)) || 0,
        unit_price: Number(pickRowValue(row, map, ['unitprice', 'unit_price'], 0)) || 0,
        supplier: String(pickRowValue(row, map, ['supplier'], '')).trim(),
        // ให้ runAutoPrJob สแนปช็อตรูปแนบ PR ได้เหมือน PR ที่สร้างจากหน้าเว็บ (alias เดียวกับ lite/detail reader)
        image_main_url: String(pickRowValue(row, map, ['image_main_url', 'imagemainurl', 'image_main', 'imagemain', 'mainimage', 'main_image', 'sparepartsphotos', 'photo', 'photourl', 'image', 'imageurl', 'picture', 'pic'], '') || buildDriveViewUrlFromFileId(pickRowValue(row, map, ['image_main_file_id', 'imagemainfileid'], ''))).trim()
      });
    });
  });
  return items;
}

function normalizePartKeyText(value) {
  return String(value || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function partKeyOf(name, model) {
  return normalizePartKeyText(name) + '||' + normalizePartKeyText(model === '-' ? '' : model);
}

// ── F6: เช็คสต็อกข้ามไลน์ ─────────────────────────────────────────
// หา "ของตัวเดียวกัน" ในชีตอื่นที่ยังมีเหลือเกิน Min — จับคู่ด้วย model ก่อน (แม่นสุด)
// ถ้าไม่มี model ใช้ชื่อเทียบแบบ normalize
function findCrossLineStockMatches(allItems, name, model, excludeSheet) {
  var modelKey = normalizePartKeyText(model === '-' ? '' : model);
  var nameKey = normalizePartKeyText(name);
  return allItems.filter(function(it) {
    if (String(it.sheet) === String(excludeSheet)) return false;
    var surplus = it.stock - it.min;
    if (surplus <= 0) return false;
    var itModel = normalizePartKeyText(it.model === '-' ? '' : it.model);
    // ถ้าฝั่งที่ขาดมี model ให้จับคู่ด้วย model เท่านั้น — ชื่อเดียวกันแต่คนละรุ่นห้ามนับว่าโอนแทนกันได้
    if (modelKey) return itModel === modelKey;
    return normalizePartKeyText(it.name) === nameKey;
  }).map(function(it) {
    return { sheet: it.sheet, line: it.line || it.sheet, stock: it.stock, min: it.min, surplus: it.stock - it.min, no: it.no };
  });
}

function checkCrossLineStock(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var allItems = readAllStockItemsLean();
  var matches = findCrossLineStockMatches(allItems, payload.name, payload.model, String(payload.sheet || ''));
  return { status: 'success', matches: matches };
}

// ── อัตราการใช้จาก Log (ใช้ทั้ง Auto-PR และตรวจจับเบิกผิดปกติ) ────────
function computeIssueUsageStats(logRows, nowMs) {
  var now = nowMs || Date.now();
  var d30 = now - 30 * 86400000, d7 = now - 7 * 86400000, d63 = now - 63 * 86400000;
  var stats = {}; // key -> { qty30, qty7, qtyBase56, users7: {user: qty}, lastTs }
  (logRows || []).forEach(function(r) {
    if (String(r.type || '').toLowerCase() !== 'output') return;
    var ts = new Date(String(r.timestamp || '').replace(' ', 'T') + '+07:00').getTime();
    if (isNaN(ts) || ts < d63) return;
    var key = partKeyOf(r.partName, r.model);
    if (!stats[key]) stats[key] = { name: r.partName, model: r.model, qty30: 0, qty7: 0, qtyBase56: 0, users7: {}, lastTs: 0 };
    var s = stats[key];
    var qty = Math.abs(Number(r.qty) || 0);
    if (ts >= d30) s.qty30 += qty;
    if (ts >= d7) {
      s.qty7 += qty;
      var user = String(r.by || 'Unknown');
      s.users7[user] = (s.users7[user] || 0) + qty;
    } else {
      s.qtyBase56 += qty; // 8 สัปดาห์ก่อนหน้า (ไม่รวม 7 วันล่าสุด)
    }
    if (ts > s.lastTs) s.lastTs = ts;
  });
  return stats;
}

// ── F1: Auto-PR ทุกเช้า ───────────────────────────────────────────
// จำนวนแนะนำ: เติมให้พอใช้ 45 วันตามอัตราเบิกจริง 30 วันล่าสุด หรือเติมถึง Max — เอาค่ามากกว่า
// (ถ้าไม่มีข้อมูลการใช้เลย ใช้ min-stock+ให้ถึง max ตามเดิม)
function computeSuggestedOrderQty(item, usage30) {
  var dailyUse = (usage30 || 0) / 30;
  var coverTarget = Math.ceil(dailyUse * 45);
  var refillToMax = item.max > 0 ? item.max - item.stock : 0;
  var refillToMin = Math.max(item.min - item.stock, 0) + Math.max(Math.ceil(item.min * 0.5), 1);
  var suggested = Math.max(coverTarget - item.stock, refillToMax, refillToMin);
  return Math.max(suggested, 1);
}

function listPendingPrPartKeys() {
  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  if (hData.length <= 1) return {};
  var hIdx = prIndexMap(hData[0]);
  // รออนุมัติ = นับทุกบรรทัด / ระบบ PR → รับของ: ใบที่อนุมัติแล้วแต่ของยังไม่ครบ ก็ถือว่า "สั่งอยู่แล้ว" เช่นกัน
  // (ไม่งั้น Auto-PR จะเสนอของที่รอส่งอยู่ซ้ำทุกเช้า และ Inbox จะขึ้นว่ายังไม่อยู่ใน PR)
  var pendingIds = {}, openIds = {}, createdAt = {};
  for (var i = 1; i < hData.length; i += 1) {
    createdAt[String(hData[i][hIdx.pr_id])] = normalizeLogTimestamp(hData[i][hIdx.created_at]);
    var st = String(hData[i][hIdx.status]);
    if (st === 'PENDING') pendingIds[String(hData[i][hIdx.pr_id])] = true;
    else if (PR_RECEIVABLE_STATUSES.indexOf(st) > -1 && prIsTracked(hIdx, hData[i])) openIds[String(hData[i][hIdx.pr_id])] = true;
  }
  var keys = {};
  if (!Object.keys(pendingIds).length && !Object.keys(openIds).length) return keys;
  var linesSheet = getPrLinesSheet();
  var lData = linesSheet.getDataRange().getValues();
  if (lData.length <= 1) return keys;
  var lIdx = prIndexMap(lData[0]);
  var renames = listItemRenames();
  for (var j = 1; j < lData.length; j += 1) {
    var id = String(lData[j][lIdx.pr_id]);
    if (!pendingIds[id] && !openIds[id]) continue;
    var ln = prLineRowToObject(lIdx, lData[j]);
    if (!pendingIds[id] && ln.qty_outstanding <= 0) continue;
    keys[partKeyOf(ln.part_name, ln.model)] = true;
    attachPrLineAliases(ln, createdAt[id], renames).aliases.forEach(function(a) { keys[partKeyOf(a.part_name, a.model)] = true; });
  }
  return keys;
}

function runAutoPrJob() {
  var allItems = readAllStockItemsLean();
  var usageStats = computeIssueUsageStats(getLogRows());
  var pendingKeys = listPendingPrPartKeys();
  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

  var candidates = allItems.filter(function(it) {
    return it.min > 0 && it.stock < it.min && !pendingKeys[partKeyOf(it.name, it.model)];
  });
  if (!candidates.length) return { status: 'success', created: [], itemCount: 0, message: 'ไม่มีรายการต่ำกว่า Min ที่ยังไม่อยู่ใน PR ค้างอนุมัติ' };

  // จัดกลุ่มตามชีต (= ไลน์) → PR ใบละไลน์ อ่านง่ายตอนอนุมัติ
  var bySheet = {};
  candidates.forEach(function(it) {
    if (!bySheet[it.sheet]) bySheet[it.sheet] = [];
    bySheet[it.sheet].push(it);
  });

  var headerSheet = getPrHeaderSheet();
  var hData = headerSheet.getDataRange().getValues();
  var hIdx = prIndexMap(hData[0]);
  var linesSheet = getPrLinesSheet();
  var lHeaderRow = linesSheet.getRange(1, 1, 1, linesSheet.getLastColumn()).getValues()[0];
  var lIdx = prIndexMap(lHeaderRow);

  var createdPrs = [];
  var totalItems = 0;
  // ระบบ PR → รับของเปิดแล้ว: ใบอัตโนมัติต้องติดธงติดตามการรับของ และใช้เลขรันต่อเนื่องเหมือนใบที่คนสร้าง
  // ไม่งั้นอนุมัติแล้วจะไม่ขึ้นในช่อง "รับตาม PR" (กันสร้างซ้ำวันเดียวกันด้วย listPendingPrPartKeys แทนเลขใบ)
  var tracked = isPrGrSystemEnabled();
  Object.keys(bySheet).forEach(function(sheetName) {
    var items = bySheet[sheetName];
    var prId = tracked
      ? generatePrRunningId(headerSheet.getDataRange().getValues(), hIdx, new Date())
      : 'PR-AUTO-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd') + '-' + sanitizeDrivePathSegment(sheetName, 'LINE').slice(0, 12);
    if (!tracked && findPrHeaderRow(headerSheet.getDataRange().getValues(), hIdx, prId) !== -1) return; // วันนี้สร้างของไลน์นี้ไปแล้ว
    var totalAmount = 0;
    var lineRows = items.map(function(it, i) {
      var usage = usageStats[partKeyOf(it.name, it.model)];
      var qty = computeSuggestedOrderQty(it, usage ? usage.qty30 : 0);
      var price = it.unit_price || 0;
      totalAmount += qty * price;
      var remarkParts = ['🤖 Auto: คงเหลือ ' + it.stock + '/Min ' + it.min];
      if (usage && usage.qty30 > 0) remarkParts.push('ใช้ ' + usage.qty30 + ' ชิ้น/30วัน');
      if (it.supplier) remarkParts.push('เจ้าเดิม: ' + it.supplier);
      var crossMatches = findCrossLineStockMatches(allItems, it.name, it.model, it.sheet);
      if (crossMatches.length) {
        var cm = crossMatches[0];
        remarkParts.push('♻️ ' + cm.sheet + ' มีเหลือ ' + cm.surplus + ' ชิ้น — พิจารณาโอนก่อนสั่ง');
      }
      var rowArr = new Array(lHeaderRow.length).fill('');
      rowArr[lIdx.pr_id] = prId;
      rowArr[lIdx.line_no] = i + 1;
      rowArr[lIdx.part_no] = it.no;
      rowArr[lIdx.part_name] = it.name;
      rowArr[lIdx.model] = it.model;
      rowArr[lIdx.brand] = it.brand;
      rowArr[lIdx.category] = it.category;
      rowArr[lIdx.unit] = it.unit;
      rowArr[lIdx.qty_requested] = qty;
      rowArr[lIdx.qty_approved] = qty;
      rowArr[lIdx.unit_price] = price;
      rowArr[lIdx.remark] = remarkParts.join(' | ');
      if (lIdx.image_url !== undefined) rowArr[lIdx.image_url] = it.image_main_url || '';
      if (tracked && lIdx.qty_received !== undefined) rowArr[lIdx.qty_received] = 0;
      return rowArr;
    });
    linesSheet.getRange(linesSheet.getLastRow() + 1, 1, lineRows.length, lHeaderRow.length).setValues(lineRows);

    var headerRowArr = new Array(hData[0].length).fill('');
    headerRowArr[hIdx.pr_id] = prId;
    headerRowArr[hIdx.status] = 'PENDING';
    headerRowArr[hIdx.created_by] = 'AUTO-BOT';
    headerRowArr[hIdx.created_at] = now;
    headerRowArr[hIdx.line] = String(items[0].line || sheetName);
    headerRowArr[hIdx.dept] = 'Auto Reorder';
    headerRowArr[hIdx.item_count] = items.length;
    headerRowArr[hIdx.total_amount] = totalAmount;
    headerRowArr[hIdx.updated_at] = now;
    if (tracked && hIdx.gr_tracked !== undefined) headerRowArr[hIdx.gr_tracked] = 'Y';
    headerSheet.appendRow(headerRowArr);
    appendPrAudit(prId, 'CREATE', 'AUTO-BOT', sheetName, '', '', items.length + ' รายการ (สร้างอัตโนมัติจากรายการต่ำกว่า Min)');
    createdPrs.push(prId);
    totalItems += items.length;
  });

  return { status: 'success', created: createdPrs, itemCount: totalItems };
}

function runAutoPrNow(payload) {
  requirePermission({ authToken: payload.authToken }, 'pr_approve');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return runAutoPrJob(); } finally { lock.releaseLock(); }
}

// ── F4: ตรวจจับการเบิกผิดปกติ ─────────────────────────────────────
var ANOMALY_SHEET_NAME = 'AnomalyAlerts';
var ANOMALY_HEADERS = ['detected_at', 'part_name', 'model', 'qty_7d', 'weekly_avg', 'ratio', 'top_user', 'top_user_qty', 'detail', 'status'];

function getAnomalySheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(ANOMALY_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(ANOMALY_SHEET_NAME);
    sheet.appendRow(ANOMALY_HEADERS);
  }
  return sheet;
}

function runIssueAnomalyScan() {
  var stats = computeIssueUsageStats(getLogRows());
  var sheet = getAnomalySheet();
  var data = sheet.getDataRange().getValues();
  var idx = prIndexMap(data[0] || ANOMALY_HEADERS);
  var recentFlagged = {}; // กันแจ้งซ้ำ: part เดียวกันที่ยังสถานะ NEW ใน 7 วันล่าสุด
  var now = Date.now();
  for (var i = 1; i < data.length; i += 1) {
    var ts = new Date(String(data[i][idx.detected_at] || '').replace(' ', 'T') + '+07:00').getTime();
    if (String(data[i][idx.status]) === 'NEW' && !isNaN(ts) && now - ts < 7 * 86400000) {
      recentFlagged[partKeyOf(data[i][idx.part_name], data[i][idx.model])] = true;
    }
  }

  var flagged = [];
  Object.keys(stats).forEach(function(key) {
    var s = stats[key];
    if (recentFlagged[key]) return;
    var weeklyAvg = s.qtyBase56 / 8;
    // เกณฑ์: 7 วันล่าสุดเบิก >= 5 ชิ้น และมากกว่า 3 เท่าของค่าเฉลี่ยรายสัปดาห์ 8 สัปดาห์ก่อนหน้า
    // (ถ้าไม่เคยเบิกเลยในอดีต ใช้เกณฑ์ >= 10 ชิ้นใน 7 วัน กันของใหม่เข้าระบบโดน flag มั่ว)
    var isSpike = s.qty7 >= 5 && weeklyAvg > 0 && s.qty7 > weeklyAvg * 3;
    var isNewHeavy = s.qty7 >= 10 && weeklyAvg === 0;
    if (!isSpike && !isNewHeavy) return;
    var topUser = '', topUserQty = 0;
    Object.keys(s.users7).forEach(function(u) {
      if (s.users7[u] > topUserQty) { topUser = u; topUserQty = s.users7[u]; }
    });
    var ratio = weeklyAvg > 0 ? (s.qty7 / weeklyAvg) : 0;
    var detail = 'เบิก ' + s.qty7 + ' ชิ้นใน 7 วัน' +
      (weeklyAvg > 0 ? ' (ปกติ ~' + weeklyAvg.toFixed(1) + ' ชิ้น/สัปดาห์ = ' + ratio.toFixed(1) + ' เท่า)' : ' (ไม่เคยมีการเบิกใน 8 สัปดาห์ก่อนหน้า)') +
      (topUser && topUserQty >= s.qty7 * 0.7 ? ' — ผู้เบิกหลัก: ' + topUser + ' (' + topUserQty + ' ชิ้น)' : '');
    flagged.push([
      Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'),
      s.name, s.model || '', s.qty7, Number(weeklyAvg.toFixed(2)), Number(ratio.toFixed(2)),
      topUser, topUserQty, detail, 'NEW'
    ]);
  });

  if (flagged.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, flagged.length, ANOMALY_HEADERS.length).setValues(flagged);
  }
  return { status: 'success', flagged: flagged.length };
}

function getIssueAnomalies(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var sheet = getAnomalySheet();
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return { status: 'success', anomalies: [] };
  var idx = prIndexMap(data[0]);
  var now = Date.now();
  var out = [];
  // all=1 = เอาทั้งทะเบียนไม่จำกัดสถานะ/อายุ (Export Center ต้องได้ประวัติย้อนหลังทั้งหมด)
  // ค่าปกติยังเป็น "เฉพาะ NEW ใน 14 วัน" เหมือนเดิม เพราะการ์ดเตือนบนหน้าเว็บต้องการแค่ของสด
  var includeAll = String((payload && payload.all) || '') === '1';
  for (var i = 1; i < data.length; i += 1) {
    var row = data[i];
    if (!includeAll && String(row[idx.status]) !== 'NEW') continue;
    var ts = new Date(String(row[idx.detected_at] || '').replace(' ', 'T') + '+07:00').getTime();
    if (!includeAll && (isNaN(ts) || now - ts > 14 * 86400000)) continue;
    out.push({
      rowNumber: i + 1,
      detected_at: String(row[idx.detected_at] || ''),
      part_name: String(row[idx.part_name] || ''),
      model: String(row[idx.model] || ''),
      qty_7d: Number(row[idx.qty_7d] || 0),
      weekly_avg: Number(row[idx.weekly_avg] || 0),
      ratio: Number(row[idx.ratio] || 0),
      top_user: String(row[idx.top_user] || ''),
      detail: String(row[idx.detail] || ''),
      status: String(row[idx.status] || ''),
      top_user_qty: Number(row[idx.top_user_qty] || 0)
    });
  }
  out.sort(function(a, b) { return b.ratio - a.ratio; });
  return { status: 'success', anomalies: out };
}

function acknowledgeIssueAnomaly(payload) {
  requirePermission({ authToken: payload.authToken }, 'pr_approve');
  var rowNumber = Number(payload.rowNumber || 0);
  if (!rowNumber || rowNumber < 2) throw new Error('ไม่พบรายการแจ้งเตือน');
  var sheet = getAnomalySheet();
  var idx = prIndexMap(sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]);
  sheet.getRange(rowNumber, idx.status + 1).setValue('ACKNOWLEDGED');
  return { status: 'success' };
}

// ── ตัวติดตั้ง trigger รายวัน — รันครั้งเดียวจาก Apps Script editor ──
// =============================
// BACKUP — สำรองสเปรดชีตอัตโนมัติทุกวัน
// =============================
// สเปรดชีตไฟล์เดียวคือจุดตายจุดเดียวของทั้งระบบ (ข้อมูลอะไหล่ ประวัติเบิก ประวัติซื้อ
// ทะเบียนชิ้น ค่าใช้จ่าย อยู่ในไฟล์เดียวกันหมด) ใครลบแถวผิดหรือสคริปต์เขียนพลาด
// แล้วรู้ตัวช้า version history ของ Google ก็ไล่กลับไปหาจุดที่ยังดีได้ยาก
// เก็บสำเนาเป็นไฟล์แยกวันละชุด ใน Drive โฟลเดอร์ backups/

function getBackupFolder() {
  return getOrCreateChildFolder(DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID), 'backups');
}

function backupFileNameFor(date) {
  return 'SpareParts-Backup-' + Utilities.formatDate(date, 'Asia/Bangkok', 'yyyy-MM-dd');
}

// เก็บรายวัน 30 วัน + เก็บของวันที่ 1 ของเดือนไว้ 1 ปี (ไว้ไล่ย้อนแบบรายเดือน)
// ใช้ setTrashed แทนการลบถาวร — กู้จากถังขยะได้อีก 30 วันถ้าตัดสินใจผิด
function pruneOldBackups(folder) {
  var now = Date.now();
  var files = folder.getFiles();
  var removed = [];
  while (files.hasNext()) {
    var file = files.next();
    var matched = String(file.getName()).match(/(\d{4})-(\d{2})-(\d{2})$/);
    if (!matched) continue;
    var ts = new Date(matched[1] + '-' + matched[2] + '-' + matched[3] + 'T00:00:00+07:00').getTime();
    if (isNaN(ts)) continue;
    var ageDays = (now - ts) / 86400000;
    var isMonthly = Number(matched[3]) === 1;
    if (ageDays <= (isMonthly ? 365 : 30)) continue;
    try {
      file.setTrashed(true);
      removed.push(file.getName());
    } catch (err) {
      Logger.log('pruneOldBackups warning: ' + (err && err.message ? err.message : err));
    }
  }
  return removed;
}

function runDailyBackup() {
  var folder = getBackupFolder();
  var name = backupFileNameFor(new Date());
  // รันซ้ำวันเดียวกันต้องไม่ได้สำเนาซ้ำ (กดปุ่มสำรองเดี๋ยวนี้หลัง trigger ทำไปแล้ว)
  if (folder.getFilesByName(name).hasNext()) {
    return { status: 'success', skipped: true, name: name, pruned: [], message: 'มีไฟล์สำรองของวันนี้อยู่แล้ว' };
  }
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var copied = DriveApp.getFileById(spreadsheet.getId()).makeCopy(name, folder);
  var pruned = pruneOldBackups(folder);
  return { status: 'success', skipped: false, name: name, file_id: copied.getId(), url: copied.getUrl(), pruned: pruned };
}

// อ่านสถานะไฟล์สำรองทั้งหมด — ใช้ทั้งหน้า Admin และเตือนใน LINE ตอนเช้า
function readBackupState() {
  var folder = getBackupFolder();
  var files = folder.getFiles();
  var count = 0, latestName = '', latestTs = 0;
  while (files.hasNext()) {
    var file = files.next();
    var matched = String(file.getName()).match(/(\d{4})-(\d{2})-(\d{2})$/);
    if (!matched) continue;
    count += 1;
    var ts = new Date(matched[1] + '-' + matched[2] + '-' + matched[3] + 'T00:00:00+07:00').getTime();
    if (!isNaN(ts) && ts > latestTs) { latestTs = ts; latestName = file.getName(); }
  }
  var ageDays = latestTs ? Math.floor((Date.now() - latestTs) / 86400000) : -1;
  return { count: count, latest_name: latestName, latest_date: latestTs ? Utilities.formatDate(new Date(latestTs), 'Asia/Bangkok', 'yyyy-MM-dd') : '', age_days: ageDays, folder_url: folder.getUrl() };
}

function getBackupStatus(payload) {
  requireAdminUser({ authToken: payload.authToken });
  var state = readBackupState();
  state.status = 'success';
  return state;
}

function runBackupNow(payload) {
  requireAdminUser({ authToken: payload.authToken });
  var result = runDailyBackup();
  result.state = readBackupState();
  return result;
}

function setupAutomation() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    var fn = t.getHandlerFunction();
    if (fn === 'runDailyAutoJobs' || fn === 'runDailyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runDailyAutoJobs').timeBased().everyDays(1).atHour(7).create();
  // สำรองข้อมูลตอนตี 1 — ก่อนงานเช้าและก่อนคนเริ่มทำงาน สำเนาจะได้เป็นภาพของสิ้นวันก่อนหน้า
  ScriptApp.newTrigger('runDailyBackup').timeBased().everyDays(1).atHour(1).create();
  Logger.log('ติดตั้ง trigger สำเร็จ — สำรองข้อมูล 01:00 และสร้าง Auto-PR + สแกนการเบิกผิดปกติ ทุกเช้า 07:00');
  return 'OK';
}

function runDailyAutoJobs() {
  var results = {};
  try { results.autoPr = runAutoPrJob(); } catch (e1) { results.autoPr = { error: String(e1 && e1.message || e1) }; }
  try { results.anomaly = runIssueAnomalyScan(); } catch (e2) { results.anomaly = { error: String(e2 && e2.message || e2) }; }
  Logger.log(JSON.stringify(results));
  return results;
}

// ── F5: รายงานอะไหล่ต่อเครื่องจักร ─────────────────────────────────
function machineSpareReport(payload) {
  requirePermission({ authToken: payload.authToken }, 'view');
  var logRows = getLogRows();
  var allItems = readAllStockItemsLean();
  var priceByKey = {};
  allItems.forEach(function(it) {
    var key = partKeyOf(it.name, it.model);
    if (!priceByKey[key]) priceByKey[key] = it.unit_price || 0;
  });
  var byMachine = {};
  logRows.forEach(function(r) {
    if (String(r.type || '').toLowerCase() !== 'output') return;
    var machine = String(r.machine || '').trim();
    if (!machine) return;
    if (!byMachine[machine]) byMachine[machine] = { machine: machine, issueCount: 0, totalQty: 0, estCost: 0, byReason: {}, parts: {}, lastIssue: '' };
    var m = byMachine[machine];
    var qty = Math.abs(Number(r.qty) || 0);
    m.issueCount += 1;
    m.totalQty += qty;
    m.estCost += qty * (priceByKey[partKeyOf(r.partName, r.model)] || 0);
    var reason = String(r.reason || 'ไม่ระบุ');
    m.byReason[reason] = (m.byReason[reason] || 0) + qty;
    var pk = String(r.partName || '') + (r.model && r.model !== '-' ? ' (' + r.model + ')' : '');
    m.parts[pk] = (m.parts[pk] || 0) + qty;
    if (String(r.timestamp) > m.lastIssue) m.lastIssue = String(r.timestamp);
  });
  var report = Object.keys(byMachine).map(function(k) {
    var m = byMachine[k];
    var topParts = Object.keys(m.parts).map(function(p) { return { part: p, qty: m.parts[p] }; })
      .sort(function(a, b) { return b.qty - a.qty; }).slice(0, 5);
    return {
      machine: m.machine, issueCount: m.issueCount, totalQty: m.totalQty,
      estCost: Math.round(m.estCost), byReason: m.byReason, topParts: topParts, lastIssue: m.lastIssue
    };
  }).sort(function(a, b) { return b.estCost - a.estCost; });
  return { status: 'success', machines: report };
}

// ── AI helpers (F2 + F3) — Claude API ผ่าน UrlFetchApp ─────────────
// ตั้งค่า: Apps Script > Project Settings > Script Properties เพิ่ม ANTHROPIC_API_KEY
// (เลือกรุ่นได้ด้วย property AI_MODEL — default claude-sonnet-5, ประหยัดกว่าใช้ claude-haiku-4-5)
function getAnthropicApiKey() {
  var key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('AI_KEY_MISSING: ยังไม่ได้ตั้งค่า ANTHROPIC_API_KEY ใน Script Properties (Apps Script > Project Settings)');
  return key;
}

function callClaudeApi(systemPrompt, userContent, maxTokens) {
  var model = PropertiesService.getScriptProperties().getProperty('AI_MODEL') || 'claude-sonnet-5';
  var response = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': getAnthropicApiKey(), 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: model,
      max_tokens: maxTokens || 1024,
      system: systemPrompt,
      messages: [{ role: 'user', content: userContent }]
    }),
    muteHttpExceptions: true
  });
  var code = response.getResponseCode();
  var body = JSON.parse(response.getContentText() || '{}');
  if (code !== 200) {
    throw new Error('AI_API_ERROR: ' + (body && body.error && body.error.message ? body.error.message : ('HTTP ' + code)));
  }
  var parts = (body.content || []).filter(function(b) { return b.type === 'text'; });
  return parts.map(function(b) { return b.text; }).join('\n');
}

function parseAiJson(text) {
  var cleaned = String(text || '').replace(/```json/gi, '').replace(/```/g, '').trim();
  var start = cleaned.indexOf('{');
  var end = cleaned.lastIndexOf('}');
  if (start === -1 || end === -1) throw new Error('AI ตอบกลับมาไม่ใช่รูปแบบ JSON');
  return JSON.parse(cleaned.slice(start, end + 1));
}

// ── F2: อ่านป้ายอะไหล่จากรูป ──────────────────────────────────────
function aiReadNameplate(payload) {
  requirePermission({ authToken: payload.authToken }, 'manage_items');
  var dataUrl = String(payload.dataUrl || '');
  var mimeType = getDataUrlMimeType(dataUrl);
  var allowed = { 'image/jpeg': true, 'image/png': true, 'image/webp': true };
  if (!allowed[mimeType]) throw new Error('รองรับเฉพาะรูป jpg, png, webp');
  var base64Content = dataUrl.split(',')[1] || '';
  if (!base64Content) throw new Error('ไม่พบข้อมูลรูป');

  var text = callClaudeApi(
    'คุณเป็นผู้เชี่ยวชาญอ่านป้ายอะไหล่/nameplate ของชิ้นส่วนอุตสาหกรรม ตอบเป็น JSON เท่านั้น',
    [
      { type: 'image', source: { type: 'base64', media_type: mimeType, data: base64Content } },
      { type: 'text', text: 'อ่านข้อมูลจากป้าย/ฉลาก/ตัวพิมพ์บนอะไหล่ในรูปนี้ แล้วตอบ JSON: {"name": "ชื่อประเภทอะไหล่ภาษาไทยหรืออังกฤษสั้นๆ เช่น Solenoid Valve, Bearing", "model": "รหัสรุ่นที่พิมพ์บนป้าย", "brand": "ยี่ห้อ", "category": "หมวดหมู่ เช่น Electrical, Mechanical, Pneumatic", "specs": "สเปคสำคัญที่อ่านได้ เช่น แรงดัน กระแส ขนาด"} — ช่องไหนอ่านไม่ได้ให้ใส่ค่าว่าง ห้ามเดา' }
    ],
    500
  );
  var parsed = parseAiJson(text);
  return {
    status: 'success',
    name: String(parsed.name || ''),
    model: String(parsed.model || ''),
    brand: String(parsed.brand || ''),
    category: String(parsed.category || ''),
    specs: String(parsed.specs || '')
  };
}

// =============================
// EXPORT CENTER — ศูนย์ส่งออกข้อมูลทั้งระบบ
// =============================
// ฝั่งเว็บมีปุ่ม Export กระจายอยู่ 6 จุด แต่ทุกปุ่มคือ "เซฟสิ่งที่เห็นบนจอ" ไม่มีทางดึงข้อมูล
// ทั้งระบบออกไปเสนอลูกค้าได้ ส่วนใหญ่ของ 20 ชุดข้อมูลมี action อ่านอยู่แล้ว (ฝั่งเว็บเรียกเอง
// ได้เลย) ที่เพิ่มในนี้คือชุดที่ "ยังไม่มีทางอ่าน" — PR เต็มวงจร (3 ชีตต่อกัน), ชีต audit
// ที่ไม่เคยมี getter, ผลนับพร้อม items_json, anomaly ย้อนหลัง — บวกทะเบียนว่าใคร export อะไรไป
//
// เจตนา: ไฟล์ที่ออกจากตรงนี้ออกไปอยู่นอกองค์กร (มือลูกค้า) จึงต้องตามรอยได้ว่าใครดึงไปเมื่อไหร่
// และต้องกันคอลัมน์ที่ห้ามหลุด (password / session_token) ตั้งแต่ฝั่ง server ไม่ใช่ซ่อนบน UI
SPARE_APP_CONFIG.exportLogSheetName = SPARE_APP_CONFIG.exportLogSheetName || 'ExportLog';
var EXPORT_LOG_HEADERS = ['Timestamp', 'User', 'Role', 'Scope', 'Datasets', 'Row Count', 'Format', 'Date From', 'Date To', 'Line', 'Customer Mode', 'Note'];

// สิทธิ์ export: ใช้ 'export_data' เป็นหลัก แต่ยอมรับ view_logs / role=admin ด้วย
// เพราะ getRoleDefaultPermissions() ไม่เคยมี export_data มาก่อน — ผู้ใช้ที่สร้างไว้ก่อนฟีเจอร์นี้
// จะไม่มีคีย์นี้ใน permissions_json เลย ถ้าเช็คเข้มตัวเดียวคือ Admin ปัจจุบันใช้ไม่ได้ทั้งที่ควรได้
function requireExportAccess(payload) {
  var session = getSessionUser({ authToken: payload && payload.authToken });
  var user = findUserByUsername(session.user.username);
  if (!user) throw new Error('ไม่พบผู้ใช้');
  if (hasPermissionForUser(user, 'export_data')) return user;
  if (hasPermissionForUser(user, 'view_logs')) return user;
  if (normalizeRole(user.role) === 'admin') return user;
  throw new Error('ไม่มีสิทธิ์ใช้งานฟังก์ชันนี้ (export_data)');
}

// ไลน์ที่ผู้ใช้คนนี้ export ได้ — คนที่ถูกจำกัดไลน์ต้องได้เฉพาะไลน์ตัวเอง
// บังคับที่ server ไม่ใช่ที่ UI: ถ้าเช็คแค่ฝั่งเว็บ ใครก็ยิง URL ตรงเอาข้อมูลไลน์อื่นได้
function exportAllowedLine(user) {
  var line = String((user && user.line) || '').trim();
  if (!line || line.toLowerCase() === 'all') return '';
  return line;
}

// 'yyyy-MM-dd' จากค่าที่อาจเป็น string ('2026-09-10 14:30:00') หรือ Date object
// (Google Sheets ชอบแปลงคอลัมน์ที่หน้าตาเป็นวันที่ให้เอง) — อ่านที่โซนเวลาไทยเสมอ
// ไม่งั้น 31 ส.ค. 17:00Z จะกลายเป็นเดือนสิงหาคมทั้งที่เวลาไทยคือ 1 ก.ย.
function exportDateKey(value) {
  if (value === undefined || value === null || value === '') return '';
  if (Object.prototype.toString.call(value) === '[object Date]') {
    if (isNaN(value.getTime())) return '';
    return Utilities.formatDate(value, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  var raw = String(value).trim();
  var m = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  var slash = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); // d/M/yyyy จากไฟล์นำเข้าเก่า
  if (slash) {
    return slash[3] + '-' + ('0' + slash[2]).slice(-2) + '-' + ('0' + slash[1]).slice(-2);
  }
  var parsed = new Date(raw);
  if (!isNaN(parsed.getTime())) return Utilities.formatDate(parsed, 'Asia/Bangkok', 'yyyy-MM-dd');
  return '';
}

// เทียบช่วงวันที่แบบ string ('yyyy-MM-dd' เรียงลำดับได้ตรงๆ) — ไม่ต้องแปลงเป็น timestamp
// ค่าว่างในคอลัมน์วันที่ = ไม่รู้ว่าอยู่ในช่วงไหน ให้ผ่าน (ดีกว่าตกหายไปเงียบๆ)
function exportInDateRange(value, from, to) {
  if (!from && !to) return true;
  var key = exportDateKey(value);
  if (!key) return true;
  if (from && key < from) return false;
  if (to && key > to) return false;
  return true;
}

function normalizeExportDateInput(raw) {
  var key = exportDateKey(raw);
  return key || '';
}

// ดึงทั้งชีตออกมาเป็น { headers, rows } — รูปแบบนี้เอาไปทำ .xlsx ได้ตรงๆ ไม่ต้องแปลงอีก
// (array-of-objects จะบวมกว่าเยอะเมื่อชีตมีหลายหมื่นแถว และเสียลำดับคอลัมน์เดิมของชีต)
// dropColumns = ชื่อคอลัมน์ที่ห้ามส่งออกไปเด็ดขาด (ตัดที่นี่ ไม่ใช่ให้ฝั่งเว็บซ่อน)
function dumpSheetForExport(sheetName, opts) {
  var options = opts || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { sheet: sheetName, headers: [], rows: [], missing: true };
  var values = sheet.getDataRange().getValues();
  if (!values.length) return { sheet: sheetName, headers: [], rows: [] };
  var rawHeaders = (values[0] || []).map(function(h) { return String(h === undefined || h === null ? '' : h); });
  var drop = {};
  (options.dropColumns || []).forEach(function(name) { drop[normalizeHeaderName(name)] = true; });
  var keepIdx = [];
  rawHeaders.forEach(function(h, i) { if (!drop[normalizeHeaderName(h)]) keepIdx.push(i); });
  var headers = keepIdx.map(function(i) { return rawHeaders[i]; });

  var dateColIdx = -1;
  if (options.dateColumn) {
    for (var c = 0; c < rawHeaders.length; c += 1) {
      if (normalizeHeaderName(rawHeaders[c]) === normalizeHeaderName(options.dateColumn)) { dateColIdx = c; break; }
    }
  }
  var lineColIdx = -1;
  if (options.lineColumn) {
    for (var lc = 0; lc < rawHeaders.length; lc += 1) {
      if (normalizeHeaderName(rawHeaders[lc]) === normalizeHeaderName(options.lineColumn)) { lineColIdx = lc; break; }
    }
  }
  var lineFilter = String(options.line || '').trim().toLowerCase();

  var out = [];
  for (var r = 1; r < values.length; r += 1) {
    var row = values[r];
    var blank = true;
    for (var b = 0; b < row.length; b += 1) {
      if (String(row[b] === undefined || row[b] === null ? '' : row[b]).trim() !== '') { blank = false; break; }
    }
    if (blank) continue;
    if (dateColIdx > -1 && !exportInDateRange(row[dateColIdx], options.from, options.to)) continue;
    if (lineColIdx > -1 && lineFilter && String(row[lineColIdx] || '').trim().toLowerCase() !== lineFilter) continue;
    var picked = [];
    for (var k = 0; k < keepIdx.length; k += 1) {
      var v = row[keepIdx[k]];
      // Date object ผ่าน JSON.stringify จะกลายเป็น UTC ISO แล้วฝั่งเว็บอ่านวันเพี้ยนไป 1 วัน
      // แปลงเป็นข้อความโซนเวลาไทยตั้งแต่ตรงนี้เลย
      if (Object.prototype.toString.call(v) === '[object Date]') {
        picked.push(isNaN(v.getTime()) ? '' : Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'));
      } else {
        picked.push(v === undefined || v === null ? '' : v);
      }
    }
    out.push(picked);
  }
  if (options.newestFirst) out.reverse();
  var limit = Number(options.limit || 0);
  if (limit > 0 && out.length > limit) out = out.slice(0, limit);
  return { sheet: sheetName, headers: headers, rows: out };
}

// PR เต็มวงจร 3 ชีตต่อกัน — getPRForApproval() อ่านได้ทีละใบ, getInbox() ให้แค่การ์ดสรุป
// ไม่มีทางไหนได้ทั้งประวัติ ทำให้ export "ประวัติการอนุมัติทั้งปี" ไม่ได้เลย
// กรอง PRLines/PRAudit ตาม pr_id ที่เหลือจากการกรองหัวใบ ไม่ใช่กรองวันที่ซ้ำอีกชั้น
// (บรรทัดในใบไม่มีคอลัมน์วันที่ของตัวเอง ถ้ากรองด้วยวันจะได้ใบที่หัวมีแต่ไม่มีรายการ)
function exportPrBundle(payload) {
  var user = requireExportAccess(payload);
  var from = normalizeExportDateInput(payload && payload.from);
  var to = normalizeExportDateInput(payload && payload.to);
  var line = String((payload && payload.line) || '').trim();
  var forcedLine = exportAllowedLine(user);
  if (forcedLine) line = forcedLine;

  var headersDump = dumpSheetForExport(SPARE_APP_CONFIG.prHeaderSheetName, {
    dateColumn: 'created_at', from: from, to: to, lineColumn: 'line', line: line
  });
  var keepIds = {};
  var idIdx = -1;
  headersDump.headers.forEach(function(h, i) { if (normalizeHeaderName(h) === 'prid') idIdx = i; });
  if (idIdx > -1) headersDump.rows.forEach(function(r) { keepIds[String(r[idIdx] || '').trim()] = true; });

  function filterByPrId(dump) {
    var col = -1;
    dump.headers.forEach(function(h, i) { if (normalizeHeaderName(h) === 'prid') col = i; });
    if (col < 0 || idIdx < 0) return dump;
    dump.rows = dump.rows.filter(function(r) { return keepIds[String(r[col] || '').trim()]; });
    return dump;
  }

  return {
    status: 'success',
    prHeaders: headersDump,
    prLines: filterByPrId(dumpSheetForExport(SPARE_APP_CONFIG.prLinesSheetName, {})),
    prAudit: filterByPrId(dumpSheetForExport(SPARE_APP_CONFIG.prAuditSheetName, {})),
    range: { from: from, to: to, line: line }
  };
}

// ชีต audit หลายตัวที่ไม่เคยมี getter — เป็นหลักฐานว่าใครแก้อะไร เป็นของที่ลูกค้าถามหาเวลา
// ตรวจสอบระบบ ("แก้ราคาย้อนหลังได้ไหม / ตามรอยได้ไหม") จึงต้อง export ได้
function exportAuditTrails(payload) {
  var user = requireExportAccess(payload);
  var from = normalizeExportDateInput(payload && payload.from);
  var to = normalizeExportDateInput(payload && payload.to);
  var want = String((payload && payload.sets) || '').trim();
  function wanted(key) { return !want || want.indexOf(key) > -1; }
  var out = { status: 'success', range: { from: from, to: to } };
  if (wanted('itemAudit')) {
    out.itemAudit = dumpSheetForExport(SPARE_APP_CONFIG.itemAuditSheetName, { dateColumn: 'Date Time', from: from, to: to, newestFirst: true });
  }
  if (wanted('purchaseHistoryLog')) {
    out.purchaseHistoryLog = dumpSheetForExport(SPARE_APP_CONFIG.purchaseHistoryAuditSheetName, { dateColumn: 'Date Time', from: from, to: to, newestFirst: true });
  }
  if (wanted('purchaseImportLog')) {
    out.purchaseImportLog = dumpSheetForExport(SPARE_APP_CONFIG.purchaseHistoryImportLogSheetName, { dateColumn: 'Imported At', from: from, to: to, newestFirst: true });
  }
  if (wanted('miscExpenseLog')) {
    out.miscExpenseLog = dumpSheetForExport(SPARE_APP_CONFIG.miscExpenseAuditSheetName, { dateColumn: 'Date Time', from: from, to: to, newestFirst: true });
  }
  if (wanted('prAudit')) {
    out.prAudit = dumpSheetForExport(SPARE_APP_CONFIG.prAuditSheetName, { dateColumn: 'timestamp', from: from, to: to, newestFirst: true });
  }
  if (wanted('exportLog') && normalizeRole(user.role) === 'admin') {
    out.exportLog = dumpSheetForExport(SPARE_APP_CONFIG.exportLogSheetName, { dateColumn: 'Timestamp', from: from, to: to, newestFirst: true });
  }
  return out;
}

// รายชื่อผู้ใช้แบบปลอดภัย — password / session_token ถูกตัดที่ server
// ไม่ใช่ให้ฝั่งเว็บเลือกไม่แสดง (ถ้าตัดบน UI ข้อมูลก็ยังวิ่งผ่านเน็ตและอยู่ใน devtools)
function exportUserRoster(payload) {
  requireAdminUser({ authToken: payload && payload.authToken });
  var users = getAllUsers();
  return {
    status: 'success',
    headers: ['Username', 'Role', 'Active', 'Line', 'สิทธิ์ที่เปิด', 'จำนวนสิทธิ์'],
    rows: users.map(function(u) {
      var allowed = Object.keys(u.permissions || {}).filter(function(k) { return u.permissions[k]; });
      return [u.username, u.role, u.isActive ? 'ใช้งาน' : 'ปิด', u.line || 'ทุกไลน์', allowed.sort().join(', '), allowed.length];
    })
  };
}

// นับจำนวนแถวของทุกชุดข้อมูลแบบเร็ว (getLastRow ไม่ต้องอ่านค่าทั้งชีต) — หน้า Export Center
// เอาไปโชว์ข้าง checkbox ว่าชุดนี้มีกี่แถว ก่อนกดโหลดจริง คนกดจะรู้ตัวว่ากำลังจะดึงของหนัก
function exportManifest(payload) {
  requireExportAccess(payload);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var names = [
    SPARE_APP_CONFIG.writeSheetName, SPARE_APP_CONFIG.requestSheetName,
    SPARE_APP_CONFIG.prHeaderSheetName, SPARE_APP_CONFIG.prLinesSheetName, SPARE_APP_CONFIG.prAuditSheetName,
    SPARE_APP_CONFIG.purchaseHistorySheetName, SPARE_APP_CONFIG.purchaseHistoryAuditSheetName,
    SPARE_APP_CONFIG.purchaseHistoryImportLogSheetName, SPARE_APP_CONFIG.miscExpenseSheetName,
    SPARE_APP_CONFIG.miscExpenseAuditSheetName, SPARE_APP_CONFIG.productionVolumeSheetName,
    SPARE_APP_CONFIG.productionCostConfigSheetName, SPARE_APP_CONFIG.machinesSheetName,
    SPARE_APP_CONFIG.itemAuditSheetName, SPARE_APP_CONFIG.partTagsSheetName,
    SPARE_APP_CONFIG.partTagGroupsSheetName, SPARE_APP_CONFIG.partTagGroupItemsSheetName,
    STOCK_COUNT_SHEET_NAME, ANOMALY_SHEET_NAME, SPARE_APP_CONFIG.exportLogSheetName
  ].concat(STOCK_LOCATION_SHEETS);
  var counts = {};
  Array.from(new Set(names)).forEach(function(name) {
    if (!name) return;
    try {
      var sh = ss.getSheetByName(name);
      counts[name] = sh ? Math.max(0, sh.getLastRow() - 1) : -1; // -1 = ยังไม่มีชีตนี้
    } catch (err) {
      counts[name] = -1;
    }
  });
  return { status: 'success', counts: counts, generatedAt: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss') };
}

// ดึงชีตดิบตามชื่อ — จำกัดด้วย whitelist เท่านั้น (ห้ามเปิดให้ระบุชีตอิสระ ไม่งั้นกลายเป็น
// ช่องอ่านชีต Users ที่มีรหัสผ่านผ่าน query string) ใช้กับชีตที่ getter เดิมบังคับต้องมี id
// เช่น PartTagGroupItems ที่ getPartTagGroupItems() ต้องส่ง group_id มาทุกครั้ง
var EXPORT_RAW_SHEET_WHITELIST = [
  'PartTagGroups', 'PartTagGroupItems', 'Machines', 'ProductionVolume', 'ProductionCostConfig',
  'AnomalyAlerts', 'StockCount', 'OrderRequests', 'PurchaseHistory', 'MiscExpenses', 'PartTags',
  'MachineStatus', 'MachineStatusLog'
];
function exportRawSheets(payload) {
  var user = requireExportAccess(payload);
  var requested = String((payload && payload.sheets) || '').split(',').map(function(n) { return n.trim(); }).filter(Boolean);
  var from = normalizeExportDateInput(payload && payload.from);
  var to = normalizeExportDateInput(payload && payload.to);
  var line = exportAllowedLine(user) || String((payload && payload.line) || '').trim();
  var out = { status: 'success', sheets: {} };
  requested.forEach(function(name) {
    if (EXPORT_RAW_SHEET_WHITELIST.indexOf(name) === -1) {
      out.sheets[name] = { sheet: name, headers: [], rows: [], denied: true };
      return;
    }
    out.sheets[name] = dumpSheetForExport(name, {
      dateColumn: String((payload && payload.dateColumn) || '') || '',
      from: from, to: to, lineColumn: 'Line', line: line
    });
  });
  return out;
}
// รูปย่อของอะไหล่สำหรับฝังลงไฟล์ Excel — คืนเป็น base64 ให้ฝั่งเว็บเอาไปใส่ชีตได้ตรงๆ
//
// ทำไมต้องมีฝั่งเซิร์ฟเวอร์: รูปเก็บที่ Google Drive และฝั่งเว็บอ่าน "ไบต์" ของรูปไม่ได้เสมอ
// เพราะ drive.google.com/thumbnail redirect ไป lh3.googleusercontent.com ซึ่งอาจไม่ส่ง
// CORS header กลับมา ทำให้ canvas ที่วาดรูปนั้นกลายเป็น tainted แล้ว toDataURL() โยน
// SecurityError — ฝั่งเว็บจะลองทางนั้นก่อน (เร็ว ไม่ต้องยิงเซิร์ฟเวอร์) ถ้าไม่ได้จึงมาที่นี่
//
// ขอทีละไม่เกิน 30 ไอดี: Apps Script มีเพดานเวลา 6 นาทีต่อการเรียก และ payload ที่ใหญ่เกิน
// จะโหลดผ่าน JSONP ไม่จบ — ฝั่งเว็บแบ่งก้อนเองแล้วโชว์ความคืบหน้า
var EXPORT_IMAGE_MAX_IDS = 30;
var EXPORT_IMAGE_MAX_SIZE = 400;

function exportPartImages(payload) {
  requireExportAccess(payload);
  var raw = String((payload && payload.ids) || '').split(',');
  var ids = [];
  for (var i = 0; i < raw.length && ids.length < EXPORT_IMAGE_MAX_IDS; i += 1) {
    var id = String(raw[i] || '').trim();
    // รับเฉพาะรูปแบบ Drive file id จริงๆ — กันการยัด URL อื่นเข้ามาให้เซิร์ฟเวอร์ไปดึงแทน
    if (/^[A-Za-z0-9_-]{20,}$/.test(id) && ids.indexOf(id) === -1) ids.push(id);
  }
  var size = Math.min(EXPORT_IMAGE_MAX_SIZE, Math.max(48, Number((payload && payload.size) || 160)));
  var images = {};
  var failed = {};
  ids.forEach(function(id) {
    try {
      images[id] = fetchDriveThumbnailBase64(id, size);
      if (!images[id]) {
        delete images[id];
        failed[id] = 'ไม่มีรูปย่อ';
      }
    } catch (err) {
      failed[id] = err && err.message ? String(err.message).slice(0, 200) : 'อ่านรูปไม่สำเร็จ';
    }
  });
  return { status: 'success', images: images, failed: failed, size: size };
}

// คืน data URL ('data:image/...;base64,...') ของรูปย่อ หรือ '' ถ้าไม่มี
// ลอง getThumbnail() ก่อนเพราะไม่ต้องยิง HTTP (เร็วและไม่กิน quota) แต่ Drive ไม่ได้ทำ
// รูปย่อให้ทุกไฟล์ — ถ้าไม่มีจึงขอผ่าน endpoint thumbnail ที่ระบุขนาดได้เอง
// ห้ามใช้ file.getBlob() แทน: ไฟล์รูปต้นฉบับใหญ่หลาย MB ฝังลง Excel แล้วไฟล์บวมจนเปิดไม่ไหว
function fetchDriveThumbnailBase64(fileId, size) {
  var thumb = null;
  try {
    var file = DriveApp.getFileById(fileId);
    if (file && typeof file.getThumbnail === 'function') thumb = file.getThumbnail();
  } catch (err) {
    Logger.log('getThumbnail warning [' + fileId + ']: ' + (err && err.message ? err.message : err));
  }
  if (!thumb) {
    var url = 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(fileId) + '&sz=w' + size;
    var res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
    });
    if (res.getResponseCode() !== 200) return '';
    thumb = res.getBlob();
  }
  var type = String(thumb.getContentType() || 'image/png');
  if (type.indexOf('image/') !== 0) return '';
  return 'data:' + type + ';base64,' + Utilities.base64Encode(thumb.getBytes());
}

function getExportLogSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SPARE_APP_CONFIG.exportLogSheetName);
  if (!sheet) {
    sheet = ss.insertSheet(SPARE_APP_CONFIG.exportLogSheetName);
    sheet.appendRow(EXPORT_LOG_HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, EXPORT_LOG_HEADERS.length).setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
  }
  return sheet;
}

// ทะเบียนว่าใคร export อะไรออกไป — ไฟล์นี้ออกไปนอกองค์กรจริง (มือลูกค้า/ผู้จัดการ)
// ถ้าวันหลังมีคำถามว่าข้อมูลชุดไหนหลุดไปทางไหน ต้องมีที่ให้ไล่
// ห้าม throw ถ้าเขียนไม่ได้ — การบันทึกร่องรอยล้มเหลวไม่ควรทำให้ export ที่ทำสำเร็จแล้วพัง
function logExportEvent(payload) {
  try {
    var user = requireExportAccess(payload);
    getExportLogSheet().appendRow([
      Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'),
      user.username, normalizeRole(user.role),
      String((payload && payload.scope) || ''),
      String((payload && payload.datasets) || '').slice(0, 2000),
      Number((payload && payload.rowCount) || 0),
      String((payload && payload.format) || ''),
      normalizeExportDateInput(payload && payload.from),
      normalizeExportDateInput(payload && payload.to),
      String((payload && payload.line) || 'ทุกไลน์'),
      String((payload && payload.customerMode) || '') === '1' ? 'ใช่' : 'ไม่',
      String((payload && payload.note) || '').slice(0, 500)
    ]);
    return { status: 'success' };
  } catch (err) {
    Logger.log('logExportEvent warning: ' + (err && err.message ? err.message : err));
    return { status: 'success', logged: false };
  }
}

// =============================
// RESPONSE HELPERS
// =============================
function respond(data, e) {
  var callback = e && e.parameter ? e.parameter.callback : null;
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + JSON.stringify(data) + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
