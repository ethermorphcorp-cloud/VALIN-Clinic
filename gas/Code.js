/* =====================================================================
 * VALIN CLINIC — Google Apps Script backend
 * =====================================================================
 * Files in this project:
 *   Code.gs       — this file. All server-side logic.
 *   index.html    — the main single-page app (client). Self-contained
 *                   HTML/CSS/JS, calls server functions via
 *                   google.script.run.
 *   Receipt.html  — printable receipt page, served via
 *                   doGet(?page=receipt&ticket=...).
 *   Line.html     — HTML template for the LINE daily-summary message
 *                   body (evaluated server-side, sent as text via the
 *                   LINE Messaging API — LINE Notify was shut down by
 *                   LINE on 2025-03-31 and can no longer be used).
 *
 * DATA STORE
 * ----------
 * A single Google Spreadsheet (created automatically by setupProject()
 * the first time it runs) holds one sheet/tab per entity. This list is
 * kept in sync with the literal source of truth, `CONFIG.HEADERS` below —
 * (round 20 cleanup: this comment had drifted badly out of date across 16
 * rounds of append-only schema growth, e.g. it was still missing every
 * Records column added since round 4, and the entire Promotions sheet;
 * if the two ever disagree again, `CONFIG.HEADERS` is what's actually
 * running — treat this comment as documentation, not configuration):
 *
 *   Patients       ID, FirstName, LastName, Phone, DOB, Gender, Email,
 *                  PhotoFileId, JoinedDate, CreatedAt, UpdatedAt, Nickname, HN
 *   Records       Core: RID, Date, PatientID, PatientName, Phone,
 *                  ServiceCategory, Detail, DoctorID, DoctorName, SalesID,
 *                  SalesName, PaymentMethod, SuppliesJSON, UseCanula,
 *                  CanulaAmount, Amount, Status, ReceiptNo, Note,
 *                  CreatedBy, CreatedAt, UpdatedAt.
 *                  Revenue-split (round 4/13, see "Revenue-split fields"
 *                  comment on CONFIG.HEADERS.Records below for the full
 *                  formulas): OtherAmount, SalesCommissionPct, SalesShare,
 *                  DoctorCommissionPct, DoctorShareRaw, DoctorShare,
 *                  DoctorShareNote, ClinicShare, VisitStatus.
 *                  Round 13 itemized lines (each *JSON is an array, see
 *                  parseLineItems_): UsePromo, PromoJSON, PromoAmount,
 *                  UseMedicine, MedicineJSON, MedicineAmount, UseOther,
 *                  OtherItemsJSON, SupplierPayAmount.
 *                  Round 14: OpdImageFileId (optional Drive attachment,
 *                  no revenue-split involvement at all).
 *   Stock          ItemID, Name, Category, Unit, Qty, CreatedAt, UpdatedAt —
 *                  Qty (round 25) is a denormalized cache of the touched
 *                  item's TRUE latest StockLog entry by date, kept in sync
 *                  by resyncStockQtyFromLog_() on every StockLog write.
 *   StockLog       (round 25) LogID, Date, ItemID, ItemName, QtyIn,
 *                  QtyRemaining, Note, CreatedBy, CreatedAt — one row per
 *                  item per "อัพเดตสต๊อก" batch save (Date/Note repeated
 *                  across every item line in that same batch, no separate
 *                  header sheet — see saveStockUpdate below). Feeds the
 *                  Stock page's per-item history sub-table and its
 *                  "เรียงตาม update ล่าสุด" sort.
 *   Expenses       ExpID, Date, Name, Category, Amount, CreatedBy, CreatedAt
 *   Orders         PoID, Date, Supplier, TotalAmount, CreatedBy, CreatedAt
 *   OrderLines     LineID, PoID, Category, ItemName, Qty, UnitPrice, LineTotal
 *   Doctors        DoctorID, Name, Status, MinAmount, CreatedAt, CommissionPct
 *   Sales          SalesID, Name, Status, CommissionRate, MinAmount, CreatedAt
 *   Promotions     (round 12/13) PromoID, Name, Price, DoctorSharePct,
 *                  Status, CreatedAt, UpdatedAt — feeds the record modal's
 *                  "รายการโปร" picker and the Records.PromoJSON lines above;
 *                  ClinicSharePct is always derived as (100 - DoctorSharePct)
 *                  at read time, never stored.
 *   Procedures     ProcID, Name, Category, Price, Status, CreatedAt, UpdatedAt
 *                  — รายการหัตถการ picked by the record modal (ProcedureJSON).
 *   MedDeposits / MedWithdrawals — ยาฝาก lots and จัดยา-เบิกยา lines, see
 *                  CONFIG.HEADERS.
 *   Categories     CategoryID, Type, Name, SortOrder      (Type: treatment (หัตถการ)|stock|expense)
 *   Staff          StaffID, Name, Role, Username, PasswordHash, PasswordSalt,
 *                  LineID, Level, Active, CreatedAt — LineID (round 20) is
 *                  what the LINE webhook chat commands authorize against,
 *                  see doPost()/findLineAuthorizedStaff_() below. Round 21:
 *                  LineID + Level=admin + Active together are also now what
 *                  the "ส่งข้อมูลไป LINE" push button sends to, see
 *                  getLineAdminTargets_() below. Role is a separate,
 *                  free-text job-title field (e.g. "ผู้ดูแลระบบ") — NOT the
 *                  same thing as Level, which is the actual admin/staff
 *                  auth level checked everywhere else in this file.
 *   ClinicSettings Key, Value    (single key/value table: name, phone, address, ...)
 *   Counters       Key, LastSeq  (used for receipt-number sequencing)
 *   AuditLog       Timestamp, User, Action, Entity, EntityID, Detail
 *
 * NOTE ON ORDERS: a purchase order (PO) has one header row (date,
 * supplier, grand total) in `Orders`, and one row per line item
 * (category, item, qty, unit price, line total) in `OrderLines`,
 * linked by PoID. The UI table lists one row per PO; editing a PO
 * opens all of its lines together, matching the "รองรับมากกว่า 1
 * รายการ" requirement in the order modal spec. Flow: an admin creates the
 * PO (รอตรวจรับ — stock untouched); staff open it under เช็ครายการจัดซื้อ,
 * type each line's จำนวนที่รับจริง and confirm (receiveOrder), which adds
 * that to Stock and tells the admins on LINE.
 *
 * SETUP (run once from the Apps Script editor):
 *   1. Run `setupProject` — creates the spreadsheet, all sheets with
 *      headers, the Drive folder structure, and default Script
 *      Properties. Authorize the requested scopes when prompted.
 *   2. (Optional) Run `seedDemoData` to replace the business data with
 *      sample data in the current format, or `clearAllData` to empty it.
 *      Both keep the Staff sheet and ClinicSettings (company info/logo).
 *   3. Deploy > New deployment > Web app. Execute as "Me", access
 *      "Anyone" (or "Anyone within your organization").
 *   4. Set Script Properties (Project Settings > Script Properties):
 *        LINE_CHANNEL_ACCESS_TOKEN  — from your LINE Official Account
 *      (Round 21: the old LINE_TARGET_ID property is no longer used — see
 *      step 4a.)
 *   4a. (Round 21) The "ส่งข้อมูลไป LINE" push button no longer sends to one
 *      fixed saved id. It now sends to EVERY Staff record whose Level is
 *      "admin" AND whose "LINE ID" field (ตั้งค่า > ตั้งค่าพนักงาน) is
 *      filled in and who is Active — have each admin message the bot
 *      "Line ID ของฉัน" (see step 5 below) to learn their own LINE user id,
 *      then enter it into their own staff record. Until at least one admin
 *      has done this, the push button will fail with a clear error instead
 *      of silently doing nothing.
 *   5. (Round 20 item 2, optional — only needed for the interactive LINE
 *      chat commands, not the "ส่งข้อมูลไป LINE" push button, which only
 *      needs step 4/4a) Set the Webhook URL in the LINE Developers Console,
 *      under your channel's Messaging API tab, and turn "Use webhook" ON.
 *      **(Round 23) Use a SEPARATE deployment's URL here, not the same
 *      /exec URL staff use to log into the web app**: from "Deploy" >
 *      "Manage deployments" > "New deployment" (Web app, Execute as "Me",
 *      access "Anyone"), create a second deployment and copy ITS /exec URL
 *      for the LINE Webhook URL field — keep the original deployment's URL
 *      (step 3) as what staff use. Both deployments run the exact same
 *      `doGet`/`doPost` code (nothing is actually split functionally —
 *      GAS has no way to give one script two different behaviors per URL),
 *      this purely gives LINE its own address separate from the one you
 *      hand out to staff. **Whenever you push a code update, re-select the
 *      latest version on BOTH deployments** (Manage deployments > pencil
 *      icon on each > "Version: New version" > Deploy) — updating only one
 *      leaves the other silently running stale code. Then, for each staff
 *      member who should be allowed to use the chat commands, have them
 *      message the bot "Line ID ของฉัน" to learn their LINE user id, and
 *      enter it into their staff record's "LINE ID" field (ตั้งค่า >
 *      ตั้งค่าพนักงาน) — see doPost()/handleLineWebhookEvent_() below for
 *      the full command list and authorization rule. **Note**: the
 *      chat-bot commands remain open to any Active staff member (not just
 *      admins) per Round 20's design (assumption #31 in the project
 *      notes) — only the PUSH button's recipient list was scoped to
 *      admins in Round 22.
 * =====================================================================
 */

/* ---------------------------------------------------------------- */
/* CONFIG                                                             */
/* ---------------------------------------------------------------- */
var CONFIG = {
  SHEETS: {
    PATIENTS: 'Patients',
    RECORDS: 'Records',
    STOCK: 'Stock',
    STOCK_LOG: 'StockLog',
    EXPENSES: 'Expenses',
    ORDERS: 'Orders',
    ORDER_LINES: 'OrderLines',
    DOCTORS: 'Doctors',
    SALES: 'Sales',
    PROMOTIONS: 'Promotions',
    CATEGORIES: 'Categories',
    STAFF: 'Staff',
    CLINIC_SETTINGS: 'ClinicSettings',
    COUNTERS: 'Counters',
    MED_DEPOSITS: 'MedDeposits',
    MED_WITHDRAWALS: 'MedWithdrawals',
    PROCEDURES: 'Procedures',
    AUDIT_LOG: 'AuditLog',
    DAILY_SUMMARY: 'DailySummary',
    BACKUPS: 'Backups'
  },
  HEADERS: {
    // NOTE ON SCHEMA CHANGES: new columns are always appended at the END of
    // these arrays, never inserted/renamed in the middle — ensureSheet_()
    // rewrites row 1 (headers only, never data) whenever this array doesn't
    // match what's on the sheet, so appending keeps every existing row's
    // values correctly aligned under their original columns. Re-running
    // setupProject() after a schema change like this is always safe.
    // HN = the clinic's own patient number, typed by staff (optional, unique
    // when filled) — separate from the auto-generated ID.
    Patients: ['ID', 'FirstName', 'LastName', 'Phone', 'DOB', 'Gender', 'Email', 'PhotoFileId', 'JoinedDate', 'CreatedAt', 'UpdatedAt', 'Nickname', 'HN'],
    // Revenue-split fields (added for the commission engine): OtherAmount is
    // now the SUM of the round-13 repeatable "รายการอื่นๆ" lines (see
    // OtherItemsJSON) — still excluded from anyone's commission share, only
    // feeds SupplierPayAmount. SalesCommissionPct/DoctorCommissionPct
    // snapshot the rate actually used at save time (so later rate changes on
    // the Doctors/Sales sheets don't retroactively rewrite historical
    // splits). DoctorShareRaw is the plain commission BEFORE the
    // daily-minimum top-up — as of round 13 it is
    // Amount*DoctorCommissionPct/100 + sum(each PromoJSON line's amount *
    // that promo's own DoctorSharePct/100) (see buildDoctorShares_).
    // DoctorShare is the FINAL amount actually used (topped up if needed);
    // DoctorShareNote records when/why a top-up was applied. ClinicShare =
    // (Amount + PromoAmount + CanulaAmount) - SalesShare - DoctorShare —
    // i.e. whatever's left of the procedure + promo + canula amounts after the
    // sales/doctor cuts (canula is commissioned like a หัตถการ; see recomputeDoctorDayShares_).
    // VisitStatus is a separate นัดหมาย/เสร็จสิ้น workflow marker, independent
    // of the payment Status column.
    //
    // Round 13 additions (appended, never reorder/rename existing columns):
    // UsePromo/PromoJSON/PromoAmount — checkbox-gated, repeatable "รายการโปร
    // หน้าคลีนิค" lines, each {promoId,name,price,doctorSharePct,amount};
    // PromoAmount is the denormalized sum of each line's `amount`, used
    // directly in the share formulas above and by recomputeDoctorDayShares_.
    // UseMedicine/MedicineJSON/MedicineAmount — checkbox-gated, repeatable
    // free-text "ซื้อเพิ่มสินค้า/เบิกยาหน้าคลีนิค" lines, each {name,amount} —
    // deliberately separate from the existing stock-linked SuppliesJSON
    // picker (which still deducts Stock qty on save); these medicine lines
    // are NOT linked to inventory, they only feed SupplierPayAmount.
    // UseOther/OtherItemsJSON — the itemized version of "รายการอื่นๆ", each
    // {label,amount}; OtherAmount (existing column, above) is kept as the
    // denormalized sum for backward compatibility.
    // SupplierPayAmount — denormalized MedicineAmount + OtherAmount ("จ่าย
    // supplier" in the record modal); a DIFFERENT concept from the
    // dashboard's Orders-based "ยอดจ่าย Supplier" slice (purchase orders) —
    // the two are not reconciled/merged.
    // UseProcedure/ProcedureJSON: รายการหัตถการ lines picked from the
    // Procedures sheet, each {procId,name,price,amount,doctorId}; Amount
    // (above) is their sum on records saved since. Older records only have
    // Amount.
    // DoctorSharesJSON: one entry per doctor on the record ({doctorId, name,
    // pct, raw, share, note}) — each หัตถการ/โปร line names its own doctor, so
    // one visit can pay several doctors. DoctorID/DoctorName/DoctorShareRaw/
    // DoctorShare/DoctorShareNote keep the first doctor / the names joined /
    // the totals for older readers (see applyDoctorShares_). Records from
    // before it have one doctor, read from those columns (recordDoctorShares_).
    // WithdrawJSON: the จัดยา-เบิกยา lines this record took in, each
    // {withdrawId, itemId, name, qtyDispensed, qtyUsed, qtyDeposit, expiry} —
    // not charged here (the sales person sells them); only their ยาฝาก part
    // matters to the record.
    // VisitStatus: 'dispensed' จัดยาแล้ว → 'waiting_doctor' รอพบแพทย์ →
    // 'with_doctor' พบแพทย์ → 'waiting_payment' รอชำระเงิน → 'completed' เสร็จสิ้น (= paid); older
    // ''/'scheduled' read as 'dispensed', a stored 'completed' that isn't paid
    // reads as 'waiting_payment' (see visitStatusOf_). QueueDate/QueueDoctor:
    // the day's queue number, taken when the customer arrives (รอพบแพทย์) and
    // kept through the later steps; QueuePay is no longer used. VisitDoctorID/
    // VisitDoctorName: the doctor chosen when it moved to พบแพทย์.
    // ClinicShare is now everything collected (incl. ยาเบิกเพิ่ม and
    // รายการอื่นๆ) minus the sales and doctor shares — there is no separate
    // supplier share any more (SupplierPayAmount is still written, unused).
    Records: ['RID', 'Date', 'PatientID', 'PatientName', 'Phone', 'ServiceCategory', 'Detail', 'DoctorID', 'DoctorName', 'SalesID', 'SalesName', 'PaymentMethod', 'SuppliesJSON', 'UseCanula', 'CanulaAmount', 'Amount', 'Status', 'ReceiptNo', 'Note', 'CreatedBy', 'CreatedAt', 'UpdatedAt', 'OtherAmount', 'SalesCommissionPct', 'SalesShare', 'DoctorCommissionPct', 'DoctorShareRaw', 'DoctorShare', 'DoctorShareNote', 'ClinicShare', 'VisitStatus', 'UsePromo', 'PromoJSON', 'PromoAmount', 'UseMedicine', 'MedicineJSON', 'MedicineAmount', 'UseOther', 'OtherItemsJSON', 'SupplierPayAmount', 'OpdImageFileId', 'UseSupplies', 'UseOwnMed', 'OwnMedJSON', 'UseDepositUse', 'DepositUseJSON', 'UseMessenger', 'MessengerJSON', 'StockApplied', 'UseProcedure', 'ProcedureJSON', 'DoctorSharesJSON', 'WithdrawJSON', 'QueueDate', 'QueueDoctor', 'QueuePay', 'VisitDoctorID', 'VisitDoctorName', 'CanulaJSON', 'UseOralMed', 'OralMedJSON', 'OralMedAmount', 'PaymentJSON'],
    // UseOralMed/OralMedJSON/OralMedAmount: รายการจ่ายยาทาน — lines picked from the รายการยาทาน stock (StockType 'oral'), each
    // {itemId, name, qty, unit, unitPrice, amount = qty × unitPrice}; charged in the ยอดรับชำระ (recordCollected_) and taken
    // out of Stock (recordStockEffects_). OralMedAmount is their sum.
    // CanulaJSON: the รายการ Canula (เข็มทู่) lines, each {name, qty, amount}; CanulaAmount is their sum (records from before
    // keep just CanulaAmount and read as one line). MedicineJSON holds BOTH ยา groups of the record form: lines with
    // charged=true are รายการซื้อยาเพิ่มหน้าคลีนิค (คิดค่ายา) — {…, unitPrice, amount = qtyDispensed × unitPrice, unitCost} —
    // the others are (ไม่คิดค่ายา) with amount 0; see medicineLines_ / splitMedicineLines_. ProcedureJSON lines also carry
    // a free-text detail.
    // MedDeposits — ยาฝาก, one row per lot: a record's medicine line that is
    // not all used creates a lot (RecordID = that record) with its own
    // ExpiryDate; รายการใช้ยาฝาก takes from the patient's lots, earliest
    // expiry first (see planDeposits_). QtyDeposited is what the lot started
    // with. Rows from before lots existed are one balance per patient + item
    // with blank RecordID/ExpiryDate/QtyDeposited.
    MedDeposits: ['DepositID', 'Date', 'PatientID', 'PatientName', 'ItemName', 'QtyRemaining', 'CreatedBy', 'ItemID', 'UpdatedAt', 'ExpiryDate', 'RecordID', 'QtyDeposited'],
    // MedWithdrawals — เมนู "จัดยา-เบิกยา": one row per medicine line. UnitCost
    // is the item's ราคาทุน snapshotted at save time (Amount = Qty * UnitCost);
    // both are admin-only on the way out. Qty is taken out of Stock.
    // BatchID groups the lines saved together in one save. UnitPrice/
    // UnitPrice/SaleAmount are no longer used (the customer pays the sales
    // person for the ยา directly, so no selling price is kept; the columns stay
    // for older rows); RecordID = the บันทึกการรักษา the line belongs to.
    MedWithdrawals: ['WithdrawID', 'Date', 'PatientID', 'PatientName', 'Phone', 'SalesID', 'SalesName', 'ItemID', 'ItemName', 'Qty', 'UnitCost', 'Amount', 'Note', 'CreatedBy', 'CreatedAt', 'BatchID', 'UnitPrice', 'SaleAmount', 'RecordID', 'PhotoFileIds'],
    // Procedures — รายการหัตถการ (จัดการสินค้า/บริการ). Category is a
    // Categories row of Type 'treatment'.
    Procedures: ['ProcID', 'Name', 'Category', 'Price', 'Status', 'CreatedAt', 'UpdatedAt'],
    // StockType: 'supply' (เวชภัณฑ์) | 'medicine' (ยา) | 'oral' (ยาทาน, one ราคาขาย kept in Price1) — splits the Stock page
    // into two tabs and feeds the record modal's stock-backed name
    // suggestions (รายการเวชภัณฑ์ที่ใช้ / รายการซื้อยาเพิ่ม). Blank on rows
    // created before the split, which read as 'supply' (see stockTypeOf_).
    // MinQty = จำนวนสต๊อกขั้นต่ำ (drives the ใกล้หมด badge); CostPrice =
    // ราคาทุน (admin-only — stripped from every non-admin response and never
    // overwritten by a non-admin save); Price1..Price50 = ราคาขาย per quantity
    // tier, see STOCK_PRICE_TIERS.
    // PackUnit/PackSize (optional): a bigger unit, 1 PackUnit (กล่อง) = PackSize x Unit (ขวด). Unit is the smallest one: Qty, MinQty, StockLog and
    // CostPrice stay in it (CostPrice itself is per PackUnit when there is one; stockUnitCost_ divides it by PackSize). Price1..Price50 are per PackUnit when it is set (a line of q Unit is charged q / PackSize x the price; the tiers
    // count whole packs); see stockPack_. SmallPrice (optional, only with a pack): ราคาขาย per Unit for what is left after the whole packs —
    // 12 ขวด at 850/กล่อง + 200/ขวด = 2 x 850 + 2 x 200; blank = pro rata (the pack price ÷ PackSize). See packAmount_.
    Stock: ['ItemID', 'Name', 'Category', 'Unit', 'Qty', 'CreatedAt', 'UpdatedAt', 'StockType', 'MinQty', 'CostPrice', 'Price1', 'Price3', 'Price5', 'Price10', 'Price20', 'Price50', 'PackUnit', 'PackSize', 'SmallPrice'],
    // StockLog (round 25) — one row per item PER "อัพเดตสต๊อก" batch save; a
    // single save (one Date + one Note) can spawn several StockLog rows,
    // one per item line, sharing that Date/Note (mirrors the
    // Orders/OrderLines header+lines split, except here there's no separate
    // header sheet — Date/Note are simply repeated on each line row, since
    // unlike a PO there's no other header-only field like Supplier/Total to
    // justify a second sheet). QtyIn = จำนวนรับเข้า for this entry;
    // QtyRemaining = จำนวนคงเหลือ the staff counted/typed for this entry
    // (NOT auto-computed as a running total — round 25's spec has the user
    // type the remaining count directly each time, e.g. after a physical
    // stock count). Stock.Qty (above) is kept in sync as a denormalized
    // "latest QtyRemaining across this item's StockLog rows" on every save
    // (see saveStockUpdate below), so listStock's existing sort/filter/
    // display logic and any other reader of Stock.Qty keeps working
    // unchanged; the Stock page's new table always shows the latest
    // StockLog entry's QtyRemaining per item, sorted by that entry's Date.
    // QtyOut/Kind appended later: Kind is what produced the row (see
    // STOCK_LOG_KINDS); rows written before QtyOut existed have it blank and
    // getStockLog derives it from the previous row's QtyRemaining instead.
    StockLog: ['LogID', 'Date', 'ItemID', 'ItemName', 'QtyIn', 'QtyRemaining', 'Note', 'CreatedBy', 'CreatedAt', 'QtyOut', 'Kind'],
    Expenses: ['ExpID', 'Date', 'Name', 'Category', 'Amount', 'CreatedBy', 'CreatedAt'],
    // StockApplied/ItemID appended later: lines picked from the stock list
    // carry ItemID and their Qty is added to Stock — only on POs created
    // since then (StockApplied=TRUE), so editing an older PO never re-adds it.
    // OrderType: 'sales' = ยา(จากเซลล์), Supplier holds the sales person's name; 'other' (or blank) = อื่นๆ, Supplier is the vendor.
    // Status: 'pending' = รอตรวจรับ (made by admin, stock untouched) | 'received' = ตรวจรับแล้ว (blank on rows from before
    // the check step = received). ReceivedDate/By/At/Note are the staff check; OrderLines.QtyReceived is จำนวนที่รับจริง.
    Orders: ['PoID', 'Date', 'Supplier', 'TotalAmount', 'CreatedBy', 'CreatedAt', 'StockApplied', 'OrderType', 'Status', 'ReceivedDate', 'ReceivedBy', 'ReceivedAt', 'ReceiveNote'],
    OrderLines: ['LineID', 'PoID', 'Category', 'ItemName', 'Qty', 'UnitPrice', 'LineTotal', 'ItemID', 'QtyReceived'],
    Doctors: ['DoctorID', 'Name', 'Status', 'MinAmount', 'CreatedAt', 'CommissionPct'],
    Sales: ['SalesID', 'Name', 'Status', 'CommissionRate', 'MinAmount', 'CreatedAt'],
    // Promotions (round 12, item 3) — reference/display table for the
    // "จัดการโปรโมชันหน้าคลินิก" page. NOTE: round 12 deliberately kept this
    // standalone from the treatment record modal / revenue-split engine; round
    // 13 explicitly REVERSES that — the record modal's "รายการโปร" picker now
    // reads this list live, and each promo's DoctorSharePct feeds directly
    // into ส่วนแบ่งแพทย์ (see buildDoctorShares_ / Records.PromoJSON above).
    // ClinicSharePct is always derived as (100 - DoctorSharePct), never
    // stored, so it can never drift.
    Promotions: ['PromoID', 'Name', 'Price', 'DoctorSharePct', 'Status', 'CreatedAt', 'UpdatedAt'],
    Categories: ['CategoryID', 'Type', 'Name', 'SortOrder'],
    // LineNotify: TRUE/FALSE — whether this person gets the LINE pushes (blank on rows from before the column = TRUE for admins, FALSE for staff,
    // which is who got them before; see staffLineNotify_).
    Staff: ['StaffID', 'Name', 'Role', 'Username', 'PasswordHash', 'PasswordSalt', 'LineID', 'Level', 'Active', 'CreatedAt', 'LineNotify'],
    ClinicSettings: ['Key', 'Value'],
    Counters: ['Key', 'LastSeq'],
    AuditLog: ['Timestamp', 'User', 'Action', 'Entity', 'EntityID', 'Detail'],
    // DailySummary — what the dashboard still needs from data that was moved to a backup file (see backupData): one row per
    // Date + Metric (+ Key), long format. Metrics: customerRevenue, proc, promo, canula, drug (money collected from customers,
    // paid records), salesIncome (รายงานรายเซลล์ ราคาขาย), doctorShareTotal, salesShareTotal, doctorShare[Key=name],
    // salesShare[Key=name], promoLine[Key=name], expense[Key=category], orders, patient[Key=PatientID, Count=1].
    DailySummary: ['Date', 'Metric', 'Key', 'Amount', 'Count', 'BackupID'],
    // Backups — one row per backup file: where it is and what it holds. Status 'เสร็จสิ้น' once the main sheets were cleaned.
    Backups: ['BackupID', 'CreatedAt', 'CreatedBy', 'FromDate', 'ToDate', 'CutoffDate', 'FileName', 'SpreadsheetID', 'SpreadsheetUrl', 'FolderID', 'CountsJSON', 'Status']
  },
  // Columns that must be stored/read as literal text so leading zeros
  // (phone numbers, ID codes) are never lost to number coercion.
  TEXT_COLUMNS: {
    Patients: ['Phone', 'HN'],
    Records: ['Phone', 'ReceiptNo'],
    MedWithdrawals: ['Phone'],
    Staff: ['Username']
  },
  // Numeric columns whose cell format is reset to automatic on every write
  // (see applyTextColumnFormat_), so a cell left date-formatted from earlier
  // data can't turn a quantity or price into a date.
  NUMBER_COLUMNS: {
    Stock: ['Qty', 'MinQty', 'CostPrice', 'Price1', 'Price3', 'Price5', 'Price10', 'Price20', 'Price50', 'PackSize', 'SmallPrice'],
    DailySummary: ['Amount', 'Count'],
    StockLog: ['QtyIn', 'QtyRemaining', 'QtyOut'],
    MedDeposits: ['QtyRemaining', 'QtyDeposited'],
    MedWithdrawals: ['Qty', 'UnitCost', 'Amount', 'UnitPrice', 'SaleAmount'],
    Procedures: ['Price']
  },
  PROPS: {
    SPREADSHEET_ID: 'SPREADSHEET_ID',
    PHOTOS_FOLDER_ID: 'PHOTOS_FOLDER_ID',
    RECEIPTS_FOLDER_ID: 'RECEIPTS_FOLDER_ID',
    // Round 17 item 2: OPD photos now live in their own Year/Month/Day tree
    // (like Receipts already did), separate from the flat "Photos" folder
    // (patient photos / login image / clinic logo) so the daily structure
    // doesn't mix with those un-dated, flat-named files.
    OPD_PHOTOS_FOLDER_ID: 'OPD_PHOTOS_FOLDER_ID',
    ROOT_FOLDER_ID: 'ROOT_FOLDER_ID',
    // Round 21: LINE_TARGET_ID (a single fixed push target) was removed —
    // the "ส่งข้อมูลไป LINE" push now multicasts to every admin-level Staff
    // row that has its own LineID filled in, via getLineAdminTargets_()
    // below, instead of one shared Script Property. Only the channel
    // access token is still needed as a Script Property.
    LINE_CHANNEL_ACCESS_TOKEN: 'LINE_CHANNEL_ACCESS_TOKEN',
    // หน้าสต๊อกมือถือ: the key that signs its 24-hour links (made on first use), and optionally the web app /exec URL the
    // links should use (otherwise the URL of the deployment that makes the link).
    STOCK_LINK_SECRET: 'STOCK_LINK_SECRET',
    // PUBLIC_URL: the address the stock-page links start with (default: the GitHub Pages wrapper, STOCK_PAGE_BASE_URL_); 'off' = use
    // APP_URL / this deployment's /exec URL instead (that page shows Apps Script's banner).
    PUBLIC_URL: 'PUBLIC_URL',
    APP_URL: 'APP_URL'
  },
  CACHE: {
    MASTER_DATA_KEY: 'MASTER_DATA_V2', // V2: carries `procedures`
    MASTER_DATA_TTL: 21600, // 6h, the max CacheService allows
    SESSION_PREFIX: 'SESSION_',
    SESSION_TTL: 21600,     // 6h
    RECEIPT_TICKET_PREFIX: 'RTKT_',
    RECEIPT_TICKET_TTL: 300, // 5 minutes
    // Lightweight full-list caches used to power client-side autocomplete
    // (patient/stock suggest boxes) without a server round-trip per keystroke.
    PATIENTS_LITE_KEY: 'PATIENTS_LITE_V3', // V3: entries carry everything the patients table / edit form shows; stored in chunks
    STOCK_LITE_KEY: 'STOCK_LITE_V5', // V5: entries also carry `qty` (พร้อมใช้, for the pickers); never cost; stored in chunks
    LITE_CHUNK_BYTES: 80000, // each CacheService value is capped at 100KB
    LITE_TTL: 21600,
    // Round 19 item 4: getDashboardData's per-date-range result cache. Keyed
    // by a version tag (DASH_VERSION_KEY, bumped by any write that could
    // change dashboard numbers — see bumpDashboardCacheVersion_) rather than
    // invalidated by key removal, since the actual cache key also varies by
    // date range and CacheService has no prefix/wildcard delete — bumping
    // the version makes every previously-cached range unreachable at once.
    DASH_KEY_PREFIX: 'DASH_V1_',
    DASH_VERSION_KEY: 'DASH_VERSION_V1',
    DASH_TTL: 1800, // 30 min — safe because correctness comes from the version bump, not the TTL
    // The stamp of each cached list the browser keeps (master / patients / stock, see dataVersion_).
    DATA_VERSION_PREFIX: 'DATAVER_',
    // A save's answer per browser clientKey, so a resent save is not saved twice (see seenSave_).
    WITHDRAW_KEY_PREFIX: 'WDKEY_',
    RECORD_KEY_PREFIX: 'RECKEY_',
    PAY_KEY_PREFIX: 'PAYKEY_',
    SAVE_KEY_TTL: 21600
  },
  PAGE_SIZE_DEFAULT: 15
};

/* ---------------------------------------------------------------- */
/* Web app entry point                                                */
/* ---------------------------------------------------------------- */
function doGet(e) {
  var page = (e && e.parameter && e.parameter.page) || 'app';
  if (page === 'receipt') {
    return renderReceiptPage_(e.parameter.ticket);
  }
  if (page === 'stock') {
    return renderStockPage_(e.parameter.t, e.parameter.q);
  }
  // The login image is not in the page (most loads are by someone already logged in): the login screen asks getLoginImage.
  var tpl = HtmlService.createTemplateFromFile('index');
  return tpl.evaluate()
    .setTitle('VALIN CLINIC | ระบบบริหารคลินิก')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderReceiptPage_(ticket) {
  var cache = CacheService.getScriptCache();
  var raw = ticket ? cache.get(CONFIG.CACHE.RECEIPT_TICKET_PREFIX + ticket) : null;
  var tpl = HtmlService.createTemplateFromFile('Receipt');
  if (!raw) {
    tpl.valid = false;
    tpl.data = null;
  } else {
    var rid = JSON.parse(raw).rid;
    tpl.valid = true;
    tpl.data = buildReceiptData_(rid);
  }
  return tpl.evaluate().setTitle('ใบเสร็จรับเงิน | VALIN CLINIC');
}

/* ---------------------------------------------------------------- */
/* Spreadsheet / sheet helpers                                        */
/* ---------------------------------------------------------------- */
// Round 17 item 4 (performance): every server function that touches more
// than one sheet — which is most of them (saveRecord alone looks up
// RECORDS, then STOCK, then re-reads RECORDS to recompute doctor shares,
// etc.) — used to call SpreadsheetApp.openById() and getScriptProperties()
// fresh on every single getSheet_()/getSS_() call. Each Apps Script web-app
// request runs in its own fresh execution (top-level vars never carry
// data between separate requests), so memoizing the opened Spreadsheet —
// and each looked-up Sheet — for the lifetime of THIS request only cuts
// pure repeat-lookup overhead; it can never serve stale data across
// requests, and within a request the underlying sheet identity never
// changes mid-call anyway (only its cell VALUES do, and those are always
// re-read fresh via getDataRange()/getRows_ regardless of this cache).
var _ssCache_ = null;
function getSS_() {
  if (_ssCache_) return _ssCache_;
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(CONFIG.PROPS.SPREADSHEET_ID);
  if (!id) throw new Error('ยังไม่ได้ตั้งค่าโปรเจกต์ กรุณารัน setupProject() ก่อน (SPREADSHEET_ID ไม่พบใน Script Properties)');
  _ssCache_ = SpreadsheetApp.openById(id);
  return _ssCache_;
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  var firstRow = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  var needsHeader = headers.some(function (h, i) { return firstRow[i] !== h; });
  if (needsHeader) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#E9EDF7');
  }
  // Force text-only columns to plain-text number format so values like
  // "081-234-5678" or "0812345678" never lose a leading zero.
  var textCols = CONFIG.TEXT_COLUMNS[name] || [];
  textCols.forEach(function (col) {
    var idx = headers.indexOf(col);
    if (idx > -1) {
      sh.getRange(1, idx + 1, Math.max(sh.getMaxRows(), 1000), 1).setNumberFormat('@');
    }
  });
  return sh;
}

// Same per-request memoization as getSS_ above, keyed by sheet name — the
// Sheet *object reference* is cheap to reuse; cell data is still always
// read fresh (getRows_ calls getDataRange().getValues() every time it's
// invoked, cache or no cache), so this cannot serve stale rows.
var _sheetCache_ = {};
function getSheet_(name) {
  if (_sheetCache_[name]) return _sheetCache_[name];
  var ss = getSS_();
  var sh = ss.getSheetByName(name);
  // A sheet added to CONFIG after setup (e.g. MedDeposits) is created on first use.
  if (!sh && CONFIG.HEADERS[name]) sh = ensureSheet_(ss, name, CONFIG.HEADERS[name]);
  if (!sh) throw new Error('ไม่พบชีต: ' + name + ' — กรุณารัน setupProject() ก่อน');
  // Columns are only ever appended (see CONFIG.HEADERS), so a header row
  // narrower than the schema means a newly-appended column hasn't been
  // written to row 1 yet — write it now instead of requiring a manual
  // setupProject() re-run after every schema change.
  var expected = CONFIG.HEADERS[name];
  if (expected && sh.getLastColumn() < expected.length) ensureSheet_(ss, name, expected);
  _sheetCache_[name] = sh;
  return sh;
}

// Reads all data rows as an array of plain objects keyed by header name.
// Skips rows whose first column is blank (avoids GAS's "phantom" empty
// rows at the bottom of getDataRange()).
/*
 * Write-scope cache. A save reads the same sheets several times (Stock three times, Doctors three, Counters once per id...) and
 * every read is a full Sheets API call. Inside beginWriteScope_() .. endWriteScope_() — which a write operation opens only
 * AFTER it holds the script lock, so nobody else can change the sheets meanwhile — each sheet is read once; the write
 * helpers below keep the cached copy in step with what they write. Outside a scope nothing is cached.
 */
var _rowsCache_ = null;
function beginWriteScope_() { _rowsCache_ = {}; }
function endWriteScope_() { _rowsCache_ = null; }
function sheetValues_(sheet) {
  if (!_rowsCache_) return sheet.getDataRange().getValues();
  var name = sheet.getName();
  return _rowsCache_[name] || (_rowsCache_[name] = sheet.getDataRange().getValues());
}
function cachePutRow_(sheet, rowIndex, vals) {
  if (!_rowsCache_) return;
  var cached = _rowsCache_[sheet.getName()];
  if (!cached) return;
  while (cached.length < rowIndex - 1) cached.push([]);
  cached[rowIndex - 1] = vals;
}

function getRows_(sheet) {
  var values = sheetValues_(sheet);
  if (values.length < 2) return [];
  var headers = values[0];
  var rows = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (row[0] === '' || row[0] === null) continue;
    var obj = {};
    for (var c = 0; c < headers.length; c++) obj[headers[c]] = row[c];
    // Stock names are matched by text on the forms: spaces typed before / after one (also on rows saved earlier) are dropped.
    if (obj.StockType !== undefined) obj.Name = String(obj.Name).trim();
    obj._row = r + 1; // 1-based sheet row number, for update/delete
    rows.push(obj);
  }
  return rows;
}

/**
 * getRows_ with only the named columns (+ the first, which says a row holds data) — for a wide sheet read for a few fields:
 * Records has 63 columns, most of them JSON, and getQueueAlerts / listMedWithdrawals need 4 or 5. Positions come from the
 * header row; columns close together are read as one block. Rows with an empty first column are skipped like getRows_.
 */
function getColumnRows_(sheet, names) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var want = [headers[0]].concat(names.filter(function (n) { return n !== headers[0]; }));
  var cols = want.map(function (n) { var i = headers.indexOf(n); if (i < 0) throw new Error('ไม่พบคอลัมน์ ' + n + ' ในชีต ' + sheet.getName()); return i; });
  var sorted = cols.slice().sort(function (a, b) { return a - b; }), blocks = [];
  sorted.forEach(function (c) { var b = blocks[blocks.length - 1]; if (b && c - b.to <= 3) b.to = c; else blocks.push({ from: c, to: c }); });
  var n = last - 1, values = {}; // column index -> its n values
  blocks.forEach(function (b) {
    var v = sheet.getRange(2, b.from + 1, n, b.to - b.from + 1).getValues();
    for (var c = b.from; c <= b.to; c++) values[c] = v.map(function (row) { return row[c - b.from]; });
  });
  var rows = [];
  for (var r = 0; r < n; r++) {
    if (values[cols[0]][r] === '' || values[cols[0]][r] === null) continue;
    var obj = { _row: r + 2 };
    want.forEach(function (name, k) { obj[name] = values[cols[k]][r]; });
    rows.push(obj);
  }
  return rows;
}

/**
 * One row by the id in column A (RID, PatientID, ...) without reading the sheet: a text finder on the column, then that
 * row's cells — two calls however long the sheet is. Same shape as a getRows_ entry (with _row); null if there is none.
 */
function getRowById_(sheet, headers, id) {
  var hit = sheet.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).matchCase(true).findNext();
  if (!hit || hit.getRow() < 2) return null;
  var r = hit.getRow(), vals = sheet.getRange(r, 1, 1, headers.length).getValues()[0], o = {};
  for (var c = 0; c < headers.length; c++) o[headers[c]] = vals[c];
  o._row = r;
  return o;
}

function findRowIndexById_(sheet, idCol, id) {
  var rows = getRows_(sheet);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][idCol]) === String(id)) return rows[i]._row;
  }
  return -1;
}

/**
 * Applies the '@' (plain text) number format to a row's TEXT_COLUMNS cells
 * BEFORE the values are written. ensureSheet_() only pre-formats the first
 * ~1000 rows at setup time, so relying on that alone silently breaks once a
 * sheet grows past it — Sheets auto-detects a numeric-looking string
 * ("0812345678") on a still-"Automatic"-formatted cell and strips the
 * leading zero. Setting the format immediately before every single write
 * (append or update) makes this correct regardless of sheet size.
 */
/** Column number -> letters (1 = A). */
function colLetter_(n) { var out = ''; while (n > 0) { var m = (n - 1) % 26; out = String.fromCharCode(65 + m) + out; n = Math.floor((n - 1) / 26); } return out; }
function a1_(row, col, numRows, numCols) { return colLetter_(col) + row + ':' + colLetter_(col + numCols - 1) + (row + numRows - 1); }

function applyTextColumnFormat_(sheet, headers, rowIndex, numRows) {
  var n = numRows || 1;
  var textRanges = (CONFIG.TEXT_COLUMNS[sheet.getName()] || []).map(function (col) { return headers.indexOf(col); })
    .filter(function (i) { return i > -1; }).map(function (i) { return a1_(rowIndex, i + 1, n, 1); });
  if (textRanges.length) sheet.getRangeList(textRanges).setNumberFormat('@'); // all text columns in ONE call
  resetNumberFormats_(sheet, headers, rowIndex, n);
}

/**
 * NUMBER_COLUMNS: resets any leftover (e.g. date) format on `numRows` rows
 * from `rowIndex` so numbers are stored as numbers — ONE call for all the
 * contiguous runs of numeric columns. Bulk writers (CSV import, seed) call
 * this directly for their whole block.
 */
function resetNumberFormats_(sheet, headers, rowIndex, numRows) {
  var numIdx = (CONFIG.NUMBER_COLUMNS[sheet.getName()] || []).map(function (c) { return headers.indexOf(c); })
    .filter(function (i) { return i > -1; }).sort(function (a, b) { return a - b; });
  var runs = [];
  for (var k = 0; k < numIdx.length; k++) {
    var start = numIdx[k];
    while (k + 1 < numIdx.length && numIdx[k + 1] === numIdx[k] + 1) k++;
    runs.push(a1_(rowIndex, start + 1, numRows, numIdx[k] - start + 1));
  }
  if (runs.length) sheet.getRangeList(runs).clearFormat();
}

function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }

/** obj -> row values in header order; a NUMBER_COLUMNS value that was read back as a Date (see numOrNull_) goes back as its number. */
function rowValues_(sheet, headers, obj) {
  var numCols = CONFIG.NUMBER_COLUMNS[sheet.getName()] || [];
  return headers.map(function (h) {
    var v = obj[h] !== undefined ? obj[h] : '';
    return isDate_(v) && numCols.indexOf(h) > -1 ? numOrNull_(v) : v;
  });
}

/**
 * setValues that survives the sheet's row limit: a new sheet has 1000 rows, and writing below the last one fails, so
 * once the data reaches the bottom (StockLog gets there within weeks at a busy clinic) the sheet grows by 1000 rows.
 */
function setValuesGrowing_(sheet, rowIndex, numRows, numCols, values) {
  try {
    sheet.getRange(rowIndex, 1, numRows, numCols).setValues(values);
  } catch (e) {
    var missing = rowIndex + numRows - 1 - sheet.getMaxRows();
    if (missing <= 0) throw e;
    sheet.insertRowsAfter(sheet.getMaxRows(), Math.max(1000, missing));
    sheet.getRange(rowIndex, 1, numRows, numCols).setValues(values);
  }
}

function appendRow_(sheet, headers, obj) {
  var rowIndex = sheet.getLastRow() + 1, vals = rowValues_(sheet, headers, obj);
  applyTextColumnFormat_(sheet, headers, rowIndex);
  setValuesGrowing_(sheet, rowIndex, 1, headers.length, [vals]);
  cachePutRow_(sheet, rowIndex, vals);
  return rowIndex;
}

/** Appends several rows with one getLastRow, one format pass and one write (objs: an array of row objects). */
function appendRows_(sheet, headers, objs) {
  if (!objs.length) return [];
  var rowIndex = sheet.getLastRow() + 1, block = objs.map(function (o) { return rowValues_(sheet, headers, o); });
  applyTextColumnFormat_(sheet, headers, rowIndex, block.length);
  setValuesGrowing_(sheet, rowIndex, block.length, headers.length, block);
  block.forEach(function (vals, i) { cachePutRow_(sheet, rowIndex + i, vals); });
  return block.map(function (v, i) { return rowIndex + i; });
}

function updateRowByIndex_(sheet, headers, rowIndex, obj) {
  var vals = rowValues_(sheet, headers, obj);
  applyTextColumnFormat_(sheet, headers, rowIndex);
  sheet.getRange(rowIndex, 1, 1, headers.length).setValues([vals]);
  cachePutRow_(sheet, rowIndex, vals);
}

function deleteRowByIndex_(sheet, rowIndex) {
  sheet.deleteRow(rowIndex);
  if (_rowsCache_ && _rowsCache_[sheet.getName()]) _rowsCache_[sheet.getName()].splice(rowIndex - 1, 1);
}

/* Generic paginate + simple text search over an already-filtered array */
function paginate_(items, page, pageSize) {
  pageSize = pageSize || CONFIG.PAGE_SIZE_DEFAULT;
  page = Math.max(1, page || 1);
  var total = items.length;
  var pages = Math.max(1, Math.ceil(total / pageSize));
  page = Math.min(page, pages);
  var start = (page - 1) * pageSize;
  return { items: items.slice(start, start + pageSize), total: total, page: page, pages: pages, pageSize: pageSize };
}

/* ======================================================================
   SETUP — run setupProject() once manually from the Apps Script editor
   ====================================================================== */

/**
 * Idempotent project bootstrap.
 * - Creates a bound/target Spreadsheet if SPREADSHEET_ID script property is not set
 *   (or uses the one already configured), then ensures every sheet + header row exists.
 * - Creates the Drive folder structure (root > Photos, root > Receipts).
 * - Creates a default admin user (username: admin / password: 12345) if Staff sheet is empty.
 * Safe to run multiple times.
 */
function setupProject() {
  var props = PropertiesService.getScriptProperties();
  var ssId = props.getProperty(CONFIG.PROPS.SPREADSHEET_ID);
  var ss;
  if (!ssId) {
    ss = SpreadsheetApp.create('VALIN CLINIC - Database');
    props.setProperty(CONFIG.PROPS.SPREADSHEET_ID, ss.getId());
  } else {
    ss = SpreadsheetApp.openById(ssId);
  }

  // Remove the default blank "Sheet1" once we have at least one real sheet, keep otherwise.
  Object.keys(CONFIG.SHEETS).forEach(function (key) {
    var name = CONFIG.SHEETS[key];
    ensureSheet_(ss, name, CONFIG.HEADERS[name]);
  });
  var sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1) {
    ss.deleteSheet(sheet1);
  }

  // Drive folders
  ensureDriveFolders_();

  // Default admin account
  var staffSheet = getSheet_(CONFIG.SHEETS.STAFF);
  var staffRows = getRows_(staffSheet);
  if (staffRows.length === 0) {
    var salt = Utilities.getUuid();
    appendRow_(staffSheet, CONFIG.HEADERS.Staff, {
      StaffID: 'S' + nextSeq_('STAFF', 4),
      Name: 'ผู้ดูแลระบบ',
      Role: 'ผู้ดูแลระบบ',
      Username: 'admin',
      PasswordHash: hashPassword_('12345', salt),
      PasswordSalt: salt,
      LineID: '',
      Level: 'admin',
      Active: 'TRUE',
      CreatedAt: nowStr_()
    });
  }

  invalidateMasterCache_();

  return { ok: true, spreadsheetId: ss.getId(), spreadsheetUrl: ss.getUrl() };
}

function ensureDriveFolders_() {
  var props = PropertiesService.getScriptProperties();
  var rootId = props.getProperty(CONFIG.PROPS.ROOT_FOLDER_ID);
  var root;
  if (rootId) {
    try { root = DriveApp.getFolderById(rootId); } catch (e) { root = null; }
  }
  if (!root) {
    root = DriveApp.createFolder('VALIN CLINIC - Files');
    props.setProperty(CONFIG.PROPS.ROOT_FOLDER_ID, root.getId());
  }
  var photos = getOrCreateChildFolder_(root, 'Photos');
  var receipts = getOrCreateChildFolder_(root, 'Receipts');
  // Round 17 item 2 — dedicated root for the OPD photo Year/Month/Day tree.
  var opdPhotos = getOrCreateChildFolder_(root, 'OPD Photos');
  props.setProperty(CONFIG.PROPS.PHOTOS_FOLDER_ID, photos.getId());
  props.setProperty(CONFIG.PROPS.RECEIPTS_FOLDER_ID, receipts.getId());
  props.setProperty(CONFIG.PROPS.OPD_PHOTOS_FOLDER_ID, opdPhotos.getId());
  return { rootId: root.getId(), photosId: photos.getId(), receiptsId: receipts.getId(), opdPhotosId: opdPhotos.getId() };
}

function getOrCreateChildFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent.createFolder(name);
}

/** Year > Month(01-12, Thai label optional) > Day folder chain under Receipts root. */
function getReceiptDayFolder_(dateObj) {
  var props = PropertiesService.getScriptProperties();
  var rootId = props.getProperty(CONFIG.PROPS.RECEIPTS_FOLDER_ID);
  if (!rootId) rootId = ensureDriveFolders_().receiptsId;
  var root = DriveApp.getFolderById(rootId);
  var y = String(dateObj.getFullYear());
  var m = ('0' + (dateObj.getMonth() + 1)).slice(-2);
  var d = ('0' + dateObj.getDate()).slice(-2);
  var yFolder = getOrCreateChildFolder_(root, y);
  var mFolder = getOrCreateChildFolder_(yFolder, m);
  var dFolder = getOrCreateChildFolder_(mFolder, d);
  return dFolder;
}

function getPhotosFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(CONFIG.PROPS.PHOTOS_FOLDER_ID);
  if (!id) id = ensureDriveFolders_().photosId;
  return DriveApp.getFolderById(id);
}

/** Year > Month(01-12) > Day folder chain under "OPD Photos" root — same
 *  pattern as getReceiptDayFolder_ above (Round 17 item 2). */
function getOpdPhotoDayFolder_(dateObj) {
  var props = PropertiesService.getScriptProperties();
  var rootId = props.getProperty(CONFIG.PROPS.OPD_PHOTOS_FOLDER_ID);
  if (!rootId) rootId = ensureDriveFolders_().opdPhotosId;
  var root = DriveApp.getFolderById(rootId);
  var y = String(dateObj.getFullYear());
  var m = ('0' + (dateObj.getMonth() + 1)).slice(-2);
  var d = ('0' + dateObj.getDate()).slice(-2);
  var yFolder = getOrCreateChildFolder_(root, y);
  var mFolder = getOrCreateChildFolder_(yFolder, m);
  var dFolder = getOrCreateChildFolder_(mFolder, d);
  return dFolder;
}

/* ======================================================================
   UTIL — dates, phone numbers, ids
   ====================================================================== */

function todayStr_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyy-MM-dd');
}
function nowStr_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
}
function dateStr_(d) {
  if (!d) return '';
  if (typeof d === 'string') return d.length >= 10 ? d.substring(0, 10) : d;
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyy-MM-dd');
}

/** Keep phone numbers as plain text with leading zeros intact. Strips spaces/dashes. */
function normalizePhone_(phone) {
  if (phone === null || phone === undefined) return '';
  var s = String(phone).trim().replace(/[^\d]/g, '');
  return s;
}

function newId_(prefix) {
  return prefix + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyMMdd') +
    '-' + Math.floor(Math.random() * 9000 + 1000);
}

/**
 * Sequential, collision-safe receipt number generator: REC-YYYYMMDD-XXX (XXX resets daily).
 * Protected by LockService so concurrent submissions never collide.
 */
function generateReceiptNo_() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getSheet_(CONFIG.SHEETS.COUNTERS);
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyyMMdd');
    var rows = getRows_(sheet);
    var found = null;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].Key === 'RECEIPT_' + today) { found = rows[i]; break; }
    }
    var next;
    if (found) {
      next = Number(found.LastSeq) + 1;
      updateRowByIndex_(sheet, CONFIG.HEADERS.Counters, found._row, { Key: found.Key, LastSeq: next });
    } else {
      next = 1;
      appendRow_(sheet, CONFIG.HEADERS.Counters, { Key: 'RECEIPT_' + today, LastSeq: next });
    }
    var seq = ('00' + next).slice(-3);
    return 'REC-' + today + '-' + seq;
  } finally {
    lock.releaseLock();
  }
}

/** Generic per-key sequential counter (used for PatientID / RID / StockID / etc if needed). */
function nextSeq_(counterKey, pad) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getSheet_(CONFIG.SHEETS.COUNTERS);
    var rows = getRows_(sheet);
    var found = null;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].Key === counterKey) { found = rows[i]; break; }
    }
    var next;
    if (found) {
      next = Number(found.LastSeq) + 1;
      updateRowByIndex_(sheet, CONFIG.HEADERS.Counters, found._row, { Key: counterKey, LastSeq: next });
    } else {
      next = 1;
      appendRow_(sheet, CONFIG.HEADERS.Counters, { Key: counterKey, LastSeq: next });
    }
    return String(next).padStart(pad || 4, '0');
  } finally {
    lock.releaseLock();
  }
}

/* ======================================================================
   AUTH — 2-level (admin / staff) session-token based
   ====================================================================== */

function hashPassword_(password, salt) {
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password) + '::' + String(salt));
  return digest.map(function (b) { return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
}

/**
 * login(username, password) -> { ok, token, user:{staffId,name,level,username} } or { ok:false, message }
 * Called from client on the login screen.
 */
function login(username, password) {
  try {
    username = String(username || '').trim();
    var sheet = getSheet_(CONFIG.SHEETS.STAFF);
    var rows = getRows_(sheet);
    var user = null;
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].Username).toLowerCase() === username.toLowerCase()) { user = rows[i]; break; }
    }
    if (!user) return { ok: false, message: 'ไม่พบชื่อผู้ใช้นี้ในระบบ' };
    if (String(user.Active).toUpperCase() === 'FALSE') return { ok: false, message: 'บัญชีนี้ถูกระงับการใช้งาน' };
    var hash = hashPassword_(password, user.PasswordSalt);
    if (hash !== user.PasswordHash) return { ok: false, message: 'รหัสผ่านไม่ถูกต้อง' };

    var token = Utilities.getUuid();
    var cache = CacheService.getScriptCache();
    var sessionObj = { staffId: user.StaffID, name: user.Name, level: user.Level, username: user.Username };
    cache.put(CONFIG.CACHE.SESSION_PREFIX + token, JSON.stringify(sessionObj), CONFIG.CACHE.SESSION_TTL);

    return { ok: true, token: token, user: sessionObj };
  } catch (err) {
    return { ok: false, message: 'เกิดข้อผิดพลาด: ' + err.message };
  }
}

function logout(token) {
  try {
    CacheService.getScriptCache().remove(CONFIG.CACHE.SESSION_PREFIX + token);
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.message };
  }
}

/**
 * Validates a session token and (optionally) enforces a minimum access level.
 * level: 'staff' (any logged-in user) or 'admin' (admin only). Throws on failure —
 * callers should let this bubble up to withFailureHandler on the client.
 */
function requireAuth_(token, level) {
  if (!token) throw new Error('AUTH: กรุณาเข้าสู่ระบบ');
  var cache = CacheService.getScriptCache();
  var raw = cache.get(CONFIG.CACHE.SESSION_PREFIX + token);
  if (!raw) throw new Error('AUTH: เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  var session = JSON.parse(raw);
  if (level === 'admin' && session.level !== 'admin') {
    throw new Error('AUTH: การดำเนินการนี้ต้องใช้สิทธิ์ผู้ดูแลระบบ');
  }
  // sliding expiration
  cache.put(CONFIG.CACHE.SESSION_PREFIX + token, raw, CONFIG.CACHE.SESSION_TTL);
  return session;
}

function getCurrentUser(token) {
  var session = requireAuth_(token, 'staff');
  return { ok: true, user: session };
}

/**
 * The Staff row for a StaffID. IDs aren't guaranteed unique in a live sheet
 * (a row added by hand can repeat one — S0001 for both admin and staff), so
 * the caller narrows it with the session's username or the sheet row number
 * listStaff handed out. Never falls back to "first match": an ambiguous or
 * stale lookup throws instead of touching someone else's account.
 */
function findStaffRow_(rows, staffId, by) {
  var matches = rows.filter(function (r) { return String(r.StaffID) === String(staffId); });
  if (by && by.username != null) matches = matches.filter(function (r) { return String(r.Username).toLowerCase() === String(by.username).toLowerCase(); });
  if (by && by.row != null && by.row !== '') matches = matches.filter(function (r) { return r._row === Number(by.row); });
  if (!matches.length) throw ValidationError_('ไม่พบผู้ใช้ (ข้อมูลอาจเปลี่ยนไปแล้ว กรุณาโหลดหน้าใหม่)');
  if (matches.length > 1) throw ValidationError_('รหัสพนักงาน ' + staffId + ' ซ้ำกันหลายแถว กรุณาโหลดหน้าใหม่แล้วลองอีกครั้ง');
  return matches[0];
}

function changePassword(token, currentPassword, newPassword) {
  return safeCall_(function () {
  var session = requireAuth_(token, 'staff');
  if (!newPassword) throw ValidationError_('กรุณากรอกรหัสผ่านใหม่');
  var sheet = getSheet_(CONFIG.SHEETS.STAFF);
  var user = findStaffRow_(getRows_(sheet), session.staffId, { username: session.username });
  var rowIndex = user._row;
  var currentHash = hashPassword_(currentPassword, user.PasswordSalt);
  if (currentHash !== user.PasswordHash) return { ok: false, message: 'รหัสผ่านเดิมไม่ถูกต้อง' };
  var salt = Utilities.getUuid();
  updateRowByIndex_(sheet, CONFIG.HEADERS.Staff, rowIndex, Object.assign({}, user, {
    PasswordHash: hashPassword_(newPassword, salt), PasswordSalt: salt
  }));
  return { ok: true };
  });
}

/** Admin-only: reset a staff member's password back to the default 12345. */
function resetStaffPassword(token, staffId, row) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.STAFF);
    var user = findStaffRow_(getRows_(sheet), staffId, { row: row });
    var salt = Utilities.getUuid();
    updateRowByIndex_(sheet, CONFIG.HEADERS.Staff, user._row, Object.assign({}, user, {
      PasswordHash: hashPassword_('12345', salt), PasswordSalt: salt
    }));
    invalidateMasterCache_();
    writeAudit_(session, 'UPDATE', 'Staff', staffId, 'reset password: ' + user.Username);
    return { ok: true, message: 'รีเซ็ตรหัสผ่านของ ' + user.Username + ' เป็น 12345 เรียบร้อยแล้ว' };
  });
}

/* ======================================================================
   MASTER CACHE — dropdown / reference data, refreshed on every relevant edit
   ====================================================================== */

/**
 * Returns cached master/reference data used to populate dropdowns across the app:
 * doctors, sales staff, treatment categories, stock categories, clinic info,
 * and (admin only) the staff list. Cached in CacheService for CONFIG.CACHE.MASTER_DATA_TTL
 * seconds; invalidated by invalidateMasterCache_() whenever underlying sheets change.
 */
function getMasterData(token, have) {
  var session = requireAuth_(token, 'staff');
  return masterPart_(session, have);
}
/** `have` = the stamp of the copy the browser holds: unchanged → {same: true} and nothing is read or sent. */
function masterPart_(session, have) {
  var v = dataVersion_(CONFIG.CACHE.MASTER_DATA_KEY); // before reading: a change while reading leaves the browser an old stamp, so it asks again
  if (have && have === v) return { ok: true, same: true, v: v };
  var cache = CacheService.getScriptCache();
  var raw = cache.get(CONFIG.CACHE.MASTER_DATA_KEY);
  var data;
  if (raw) {
    data = JSON.parse(raw);
  } else {
    data = buildMasterData_();
    try { cache.put(CONFIG.CACHE.MASTER_DATA_KEY, JSON.stringify(data), CONFIG.CACHE.MASTER_DATA_TTL); } catch (e) { /* too big / unavailable — live data still returned */ }
  }
  var result = Object.assign({}, data);
  if (session.level !== 'admin') delete result.staff; // staff list is admin-only
  return { ok: true, data: result, v: v };
}

/**
 * The stamp of one cached list (master / patients / stock): it changes whenever that list's cache is dropped
 * (bumpDataVersion_ in the invalidate*_ helpers). The browser keeps the list with its stamp, sends the stamp back and gets
 * the list again only when it differs. It starts with the list's cache key, so a new payload shape (a new _V key) also
 * reads as changed. A stamp lost from CacheService just becomes a new one — one extra download, never stale data.
 */
function dataVersion_(cacheKey) {
  var k = CONFIG.CACHE.DATA_VERSION_PREFIX + cacheKey;
  try {
    var cache = CacheService.getScriptCache(), v = cache.get(k);
    if (!v) { v = cacheKey + ':' + Utilities.getUuid().slice(0, 8); cache.put(k, v, 21600); }
    return v;
  } catch (e) { return cacheKey + ':' + Utilities.getUuid().slice(0, 8); } // no cache: always "changed"
}
function bumpDataVersion_(cacheKey) {
  try { CacheService.getScriptCache().remove(CONFIG.CACHE.DATA_VERSION_PREFIX + cacheKey); } catch (e) { /* ignore */ }
}

/**
 * Start-up in one request (was getCurrentUser + getMasterData + listAllPatientsLite + listAllStockLite): the session's user
 * and the three lists, each {data, v} or {same: true, v} when `have` (the stamps the browser holds: {master, patients,
 * stock}) still match. An expired session answers ok:false like any call.
 */
function getBootData(token, have) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    have = have || {};
    return { ok: true, user: session, master: masterPart_(session, have.master), patients: patientsLitePart_(have.patients), stock: stockLitePart_(have.stock) };
  });
}

// Doctors/Sales use a 'Status' column with values 'active' | 'inactive'.
function isActiveStatus_(v) {
  var s = String(v || '').trim().toLowerCase();
  return s === '' || s === 'active' || s === 'ปกติ';
}

function buildMasterData_() {
  var doctors = getRows_(getSheet_(CONFIG.SHEETS.DOCTORS)).filter(function (d) { return isActiveStatus_(d.Status); });
  var salesRows = getRows_(getSheet_(CONFIG.SHEETS.SALES)).filter(function (s) { return isActiveStatus_(s.Status); });
  var staff = getRows_(getSheet_(CONFIG.SHEETS.STAFF));
  var categories = getRows_(getSheet_(CONFIG.SHEETS.CATEGORIES));
  // Round 13: active promotions are now needed by the record modal's
  // "รายการโปร" picker, not just the standalone Promotions page — expose them
  // here so they load with the rest of master data on first app load instead
  // of requiring a separate listPromotions() round trip before the modal
  // can render its dropdown.
  var promoRows = getRows_(getSheet_(CONFIG.SHEETS.PROMOTIONS)).filter(function (p) { return isActiveStatus_(p.Status); });
  var procRows = getRows_(getSheet_(CONFIG.SHEETS.PROCEDURES)).filter(function (p) { return isActiveStatus_(p.Status); });
  var treatmentCats = categories.filter(function (c) { return c.Type === 'treatment'; });
  var stockCats = categories.filter(function (c) { return c.Type === 'stock'; });
  var expenseCats = categories.filter(function (c) { return c.Type === 'expense'; });
  // ClinicSettings is a generic Key/Value store (one row per setting) -> flatten to a single object.
  var settingsRows = getRows_(getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS));
  var clinicInfo = {};
  settingsRows.forEach(function (r) { clinicInfo[r.Key] = r.Value; });

  return {
    doctors: doctors.map(function (d) { return { id: d.DoctorID, name: d.Name, minAmount: d.MinAmount || 0, commissionPct: d.CommissionPct || 0 }; }),
    sales: salesRows.map(function (s) { return { id: s.SalesID, name: s.Name, commissionRate: s.CommissionRate || 0, minAmount: s.MinAmount || 0 }; }),
    staff: staff.map(function (s) { return { id: s.StaffID, name: s.Name, username: s.Username, level: s.Level, active: !isFalse_(s.Active) }; }),
    treatmentCategories: treatmentCats.map(function (c) { return { id: c.CategoryID, name: c.Name }; }),
    stockCategories: stockCats.map(function (c) { return { id: c.CategoryID, name: c.Name }; }),
    expenseCategories: expenseCats.map(function (c) { return { id: c.CategoryID, name: c.Name }; }),
    promotions: promoRows.map(function (p) { return { id: p.PromoID, name: p.Name, price: Number(p.Price) || 0, doctorSharePct: Number(p.DoctorSharePct) || 0 }; }),
    procedures: procRows.map(function (p) { return { id: p.ProcID, name: p.Name, category: p.Category || '', price: Number(p.Price) || 0 }; }),
    clinicInfo: clinicInfo
  };
}

function invalidateMasterCache_() {
  CacheService.getScriptCache().remove(CONFIG.CACHE.MASTER_DATA_KEY);
  bumpDataVersion_(CONFIG.CACHE.MASTER_DATA_KEY);
}

/**
 * Full (lightweight) patient / stock lists used to seed client-side
 * suggestion caches on first app load. The client keeps these in memory and
 * filters locally instead of round-tripping to the server on every
 * keystroke; it only re-fetches when told to (after a save/delete of the
 * relevant entity — see invalidatePatientsLiteCache_/invalidateStockLiteCache_
 * callers). Cached server-side too so repeated logins/tabs stay cheap.
 * The lists are stored in several CacheService values (each capped at 100KB),
 * see cachePutChunked_, so they stay cached however many rows there are.
 */
function listAllPatientsLite(token, have) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    return patientsLitePart_(have);
  });
}
function patientsLitePart_(have) {
  var v = dataVersion_(CONFIG.CACHE.PATIENTS_LITE_KEY);
  if (have && have === v) return { ok: true, same: true, v: v };
  var cached = cacheGetChunked_(CONFIG.CACHE.PATIENTS_LITE_KEY);
  if (cached) return { ok: true, data: cached, v: v };
  var rows = getRows_(getSheet_(CONFIG.SHEETS.PATIENTS));
  var data = rows.map(function (p) {
    return {
      id: p.ID, hn: p.HN || '', firstName: p.FirstName, lastName: p.LastName, nickname: p.Nickname || '', phone: p.Phone,
      gender: p.Gender || '', email: p.Email || '', dob: dateStr_(p.DOB), photoFileId: p.PhotoFileId || '',
      joinedDate: dateStr_(p.JoinedDate),
      createdAt: p.CreatedAt instanceof Date ? Utilities.formatDate(p.CreatedAt, Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss') : String(p.CreatedAt || '')
    };
  });
  cachePutChunked_(CONFIG.CACHE.PATIENTS_LITE_KEY, data, CONFIG.CACHE.LITE_TTL);
  return { ok: true, data: data, v: v };
}
function invalidatePatientsLiteCache_() {
  cacheRemoveChunked_(CONFIG.CACHE.PATIENTS_LITE_KEY);
  bumpDataVersion_(CONFIG.CACHE.PATIENTS_LITE_KEY);
}

/**
 * A list too big for one CacheService value (100KB) is split into chunks of whole items, written as
 * <key>_<version>_<i>, then a small index <key> = {v, n} last. Dropping the index alone invalidates the
 * whole list (the orphaned chunks expire by their TTL), and a reader that finds a chunk missing
 * treats it as a cache miss.
 */
function cachePutChunked_(key, items, ttl) {
  try {
    var cache = CacheService.getScriptCache(), limit = CONFIG.CACHE.LITE_CHUNK_BYTES;
    var chunks = [], cur = [], size = 2;
    items.forEach(function (it) {
      var json = JSON.stringify(it);
      var bytes = json.replace(/[\u0080-\u07FF]/g, 'xx').replace(/[\u0800-\uFFFF]/g, 'xxx').length + 1; // UTF-8 length, close enough
      if (cur.length && size + bytes > limit) { chunks.push(cur); cur = []; size = 2; }
      cur.push(it); size += bytes;
    });
    chunks.push(cur);
    var v = Utilities.getUuid().slice(0, 8), put = {};
    chunks.forEach(function (c, i) { put[key + '_' + v + '_' + i] = JSON.stringify(c); });
    cache.putAll(put, ttl);
    cache.put(key, JSON.stringify({ v: v, n: chunks.length }), ttl);
  } catch (e) { /* cache unavailable — the caller still returns live data */ }
}
function cacheGetChunked_(key) {
  try {
    var cache = CacheService.getScriptCache(), raw = cache.get(key);
    if (!raw) return null;
    var idx = JSON.parse(raw), keys = [];
    for (var i = 0; i < idx.n; i++) keys.push(key + '_' + idx.v + '_' + i);
    var got = cache.getAll(keys), out = [];
    for (var j = 0; j < keys.length; j++) {
      if (!got[keys[j]]) return null;
      out = out.concat(JSON.parse(got[keys[j]]));
    }
    return out;
  } catch (e) { return null; }
}
function cacheRemoveChunked_(key) {
  try {
    var cache = CacheService.getScriptCache(), raw = cache.get(key);
    cache.remove(key);
    if (!raw) return;
    var idx = JSON.parse(raw), keys = [];
    for (var i = 0; i < idx.n; i++) keys.push(key + '_' + idx.v + '_' + i);
    cache.removeAll(keys);
  } catch (e) { /* ignore */ }
}

/** Stock list counterpart (the pickers' dropdown/suggest data). */
function listAllStockLite(token, have) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    return stockLitePart_(have);
  });
}
function stockLitePart_(have) {
  var v = dataVersion_(CONFIG.CACHE.STOCK_LITE_KEY);
  if (have && have === v) return { ok: true, same: true, v: v };
  var cached = cacheGetChunked_(CONFIG.CACHE.STOCK_LITE_KEY);
  if (cached) return { ok: true, data: cached, v: v };
  var rows = getRows_(getSheet_(CONFIG.SHEETS.STOCK));
  var data = rows.map(function (s) {
    return { id: s.ItemID, name: s.Name, category: s.Category, unit: s.Unit, packUnit: stockPack_(s).unit, packSize: stockPack_(s).size, smallPrice: stockPack_(s).size > 1 ? numOrNull_(s.SmallPrice) : null, qty: Number(s.Qty) || 0, type: stockTypeOf_(s), prices: STOCK_PRICE_TIERS.map(function (t) { return numOrNull_(s['Price' + t]); }) };
  });
  cachePutChunked_(CONFIG.CACHE.STOCK_LITE_KEY, data, CONFIG.CACHE.LITE_TTL);
  return { ok: true, data: data, v: v };
}
function invalidateStockLiteCache_() {
  cacheRemoveChunked_(CONFIG.CACHE.STOCK_LITE_KEY);
  bumpDataVersion_(CONFIG.CACHE.STOCK_LITE_KEY);
}

/* ======================================================================
   VALIDATION HELPERS — server-side "layer validation"
   ====================================================================== */

function ValidationError_(message) {
  var e = new Error('VALIDATE: ' + message);
  e.isValidation = true;
  return e;
}

/** Throws ValidationError_ listing every missing/blank required field (Thai labels). */
function requireFields_(obj, fieldLabelMap) {
  var missing = [];
  Object.keys(fieldLabelMap).forEach(function (key) {
    var v = obj[key];
    if (v === undefined || v === null || String(v).trim() === '') missing.push(fieldLabelMap[key]);
  });
  if (missing.length) throw ValidationError_('กรุณากรอกข้อมูลให้ครบถ้วน: ' + missing.join(', '));
}

function requireDateStr_(value, label) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(value || ''))) {
    throw ValidationError_(label + ' ต้องอยู่ในรูปแบบ yyyy-mm-dd');
  }
}

function requireNumber_(value, label, opts) {
  opts = opts || {};
  var n = Number(value);
  if (isNaN(n)) throw ValidationError_(label + ' ต้องเป็นตัวเลข');
  if (opts.min !== undefined && n < opts.min) throw ValidationError_(label + ' ต้องไม่น้อยกว่า ' + opts.min);
  return n;
}

/** Wraps a server function so validation/auth errors return {ok:false,message} instead of throwing raw to the client. */
function safeCall_(fn) {
  try {
    return fn();
  } catch (err) {
    var msg = String(err.message || err);
    if (msg.indexOf('VALIDATE: ') === 0) msg = msg.substring('VALIDATE: '.length);
    else if (msg.indexOf('AUTH: ') === 0) msg = msg.substring('AUTH: '.length);
    return { ok: false, message: msg };
  }
}

/*
 * clientKey: the browser's id for one save. Sent again (a retry after a lost answer), it gets the first answer back instead
 * of saving twice. Call seenSave_ with the script lock held (so a resend waits for the first one to finish) and keepSave_
 * with the answer of a save that went through; a refused or failed save is not remembered.
 */
function seenSave_(prefix, clientKey) {
  if (!clientKey) return null;
  try { var raw = CacheService.getScriptCache().get(prefix + String(clientKey).slice(0, 64)); return raw ? JSON.parse(raw) : null; }
  catch (e) { return null; } // no cache: no dedupe this time
}
function keepSave_(prefix, clientKey, result) {
  if (clientKey) { try { CacheService.getScriptCache().put(prefix + String(clientKey).slice(0, 64), JSON.stringify(result), CONFIG.CACHE.SAVE_KEY_TTL); } catch (e) { /* no dedupe this time */ } }
  return result;
}

/** Only keeps keys with non-empty values — used so filter objects only apply the filters actually set. */
function compactFilters_(filters) {
  var out = {};
  if (!filters) return out;
  Object.keys(filters).forEach(function (k) {
    var v = filters[k];
    if (v !== undefined && v !== null && String(v).trim() !== '') out[k] = v;
  });
  return out;
}

function writeAudit_(session, action, entity, entityId, detail) {
  try {
    var sheet = getSheet_(CONFIG.SHEETS.AUDIT_LOG);
    appendRow_(sheet, CONFIG.HEADERS.AuditLog, {
      Timestamp: nowStr_(), User: session ? session.username : '', Action: action,
      Entity: entity, EntityID: entityId, Detail: detail || ''
    });
  } catch (e) { /* audit failures must never block the primary operation */ }
}

/* ======================================================================
   PATIENTS — ข้อมูลคนไข้
   ====================================================================== */

function listPatients(token, opts) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    opts = opts || {};
    var filters = compactFilters_(opts.filters);
    var sheet = getSheet_(CONFIG.SHEETS.PATIENTS);
    var rows = getRows_(sheet);
    if (filters.q) rows = rows.filter(patientMatcher_(filters.q));
    rows.sort(function (a, b) { return String(b.CreatedAt).localeCompare(String(a.CreatedAt)); });
    var page = paginate_(rows, opts.page, opts.pageSize);
    page.items = page.items.map(mapPatientOut_);
    return { ok: true, data: page };
  });
}

/** Patients-row filter for a search box: name, phone digits or HN. */
function patientMatcher_(q) {
  q = String(q || '').trim().toLowerCase();
  var qDigits = q.replace(/[^\d]/g, '');
  return function (p) {
    var fullName = (p.FirstName + ' ' + p.LastName).toLowerCase();
    return fullName.indexOf(q) > -1 || (qDigits && String(p.Phone).indexOf(qDigits) > -1) ||
      (p.HN && String(p.HN).toLowerCase().indexOf(q) > -1);
  };
}

function mapPatientOut_(p) {
  return {
    id: p.ID, hn: p.HN || '', firstName: p.FirstName, lastName: p.LastName, nickname: p.Nickname || '', phone: p.Phone, dob: dateStr_(p.DOB),
    gender: p.Gender, email: p.Email, photoFileId: p.PhotoFileId, joinedDate: dateStr_(p.JoinedDate), row: p._row
  };
}

/**
 * Read-only preview of the next auto-generated patient ID, shown in the
 * "new patient" modal before the record is actually saved. This does NOT
 * reserve/increment the counter (savePatient's nextSeq_('PATIENT',5) call
 * still does that at save time) — it's a cosmetic preview only, so on the
 * rare case of two staff opening the modal at the same moment the shown ID
 * could shift by the time either one actually saves. That's an acceptable
 * trade-off since the ID is never user-editable either way.
 */
function getNextPatientId(token) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    return { ok: true, data: 'P' + peekNextSeq_('PATIENT', 5) };
  });
}
function peekNextSeq_(counterKey, pad) {
  var rows = getRows_(getSheet_(CONFIG.SHEETS.COUNTERS));
  var found = rows.filter(function (r) { return r.Key === counterKey; })[0];
  var next = found ? Number(found.LastSeq) + 1 : 1;
  return String(next).padStart(pad || 4, '0');
}

/**
 * Patient profile bundle for the right-side slide-out panel: the patient
 * record plus computed stats (visit count, cumulative spend excluding
 * cancelled visits) and recent treatment history.
 */
function getPatientProfile(token, id) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.PATIENTS));
    var p = rows.filter(function (r) { return r.ID === id; })[0];
    if (!p) throw ValidationError_('ไม่พบข้อมูลคนไข้');
    var records = getRows_(getSheet_(CONFIG.SHEETS.RECORDS)).filter(function (r) { return r.PatientID === id; });
    // Same date-sort fix as listRecords (round 12) — compare normalized date
    // strings, not raw Date objects.
    records.sort(function (a, b) { return dateStr_(b.Date).localeCompare(dateStr_(a.Date)) || String(b.CreatedAt).localeCompare(String(a.CreatedAt)); });
    var visitCount = records.length;
    var totalSpent = records.reduce(function (s, r) {
      if (r.Status === 'cancelled') return s;
      var useCanula = String(r.UseCanula) === 'TRUE' || r.UseCanula === true;
      return s + (Number(r.Amount) || 0) + (Number(r.PromoAmount) || 0) + (useCanula ? (Number(r.CanulaAmount) || 0) : 0) + (Number(r.MedicineAmount) || 0) + (Number(r.OralMedAmount) || 0) + (Number(r.OtherAmount) || 0);
    }, 0);
    return {
      ok: true,
      data: {
        patient: mapPatientOut_(p),
        visitCount: visitCount,
        totalSpent: totalSpent,
        records: records.map(mapRecordOut_), // the panel pages these 15 at a time
        deposits: patientDeposits_(id)
      }
    };
  });
}

/** Lightweight suggest list for search-as-you-type widgets (used by Records/Receipt patient search too). */
function searchPatients(token, q, limit) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    if (!String(q || '').trim()) return { ok: true, data: [] };
    var rows = getRows_(getSheet_(CONFIG.SHEETS.PATIENTS));
    var matches = rows.filter(patientMatcher_(q)).slice(0, limit || 8);
    return { ok: true, data: matches.map(mapPatientOut_) };
  });
}

function getPatient(token, id) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.PATIENTS));
    var p = rows.filter(function (r) { return r.ID === id; })[0];
    if (!p) throw ValidationError_('ไม่พบข้อมูลคนไข้');
    return { ok: true, data: mapPatientOut_(p) };
  });
}

/** A patient made on the spot while dispensing (name only, no phone yet): the typed name followed by this tag, until someone edits the history. */
var PENDING_NAME_TAG_ = '(รออัพเดท)';
function patientFullName_(p) { return (String(p.FirstName || '') + ' ' + String(p.LastName || '')).trim(); }
function isPendingPatientName_(name) { return String(name || '').indexOf(PENDING_NAME_TAG_) > -1; }
/** Adds the placeholder patient for a typed name (inside the caller's lock); returns its Patients row object. */
function createPendingPatient_(session, typedName) {
  var name = String(typedName || '').replace(/\s+/g, ' ').trim();
  if (!name) throw ValidationError_('กรุณาเลือกคนไข้หรือพิมพ์ชื่อคนไข้');
  if (name.length > 120) throw ValidationError_('ชื่อคนไข้ยาวเกินไป');
  var obj = {
    ID: 'P' + nextSeq_('PATIENT', 5), HN: '', FirstName: isPendingPatientName_(name) ? name : name + ' ' + PENDING_NAME_TAG_, LastName: '', Nickname: '', Phone: '',
    DOB: '', Gender: '', Email: '', PhotoFileId: '', JoinedDate: todayStr_(), CreatedAt: nowStr_(), UpdatedAt: nowStr_()
  };
  appendRow_(getSheet_(CONFIG.SHEETS.PATIENTS), CONFIG.HEADERS.Patients, obj);
  writeAudit_(session, 'CREATE', 'Patient', obj.ID, obj.FirstName + ' (จากจัดยา-เบิกยา)');
  invalidatePatientsLiteCache_();
  return Object.assign({ _row: 0 }, obj);
}
/** Carries a patient's new name/phone onto the rows that copied them (Records, MedWithdrawals, MedDeposits). */
function renamePatientRefs_(patientId, name, phone) {
  [[CONFIG.SHEETS.RECORDS, CONFIG.HEADERS.Records, true], [CONFIG.SHEETS.MED_WITHDRAWALS, CONFIG.HEADERS.MedWithdrawals, true], [CONFIG.SHEETS.MED_DEPOSITS, CONFIG.HEADERS.MedDeposits, false]].forEach(function (t) {
    var sheet = getSheet_(t[0]);
    getRows_(sheet).filter(function (r) { return r.PatientID === patientId; }).forEach(function (r) {
      var next = Object.assign({}, r, { PatientName: name });
      if (t[2]) next.Phone = phone;
      updateRowByIndex_(sheet, t[1], r._row, next);
    });
  });
}

function savePatient(token, patient) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    requireFields_(patient, { firstName: 'ชื่อ', lastName: 'นามสกุล', phone: 'เบอร์โทร' });
    var phone = normalizePhone_(patient.phone);
    if (phone.length < 9 || phone.length > 10) throw ValidationError_('เบอร์โทรไม่ถูกต้อง (9-10 หลัก)');
    if (patient.dob) requireDateStr_(patient.dob, 'วันเกิด');

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.PATIENTS);
      var isNew = !patient.id;
      var hn = String(patient.hn || '').trim();
      if (hn) {
        var taken = getRows_(sheet).filter(function (p) { return String(p.HN || '').trim().toLowerCase() === hn.toLowerCase() && p.ID !== patient.id; })[0];
        if (taken) throw ValidationError_('เลข HN ' + hn + ' ซ้ำกับคนไข้ ' + taken.FirstName + ' ' + taken.LastName);
      }
      var obj = {
        ID: isNew ? ('P' + nextSeq_('PATIENT', 5)) : patient.id, HN: hn,
        FirstName: patient.firstName, LastName: patient.lastName, Nickname: patient.nickname || '', Phone: phone,
        DOB: patient.dob || '', Gender: patient.gender || '', Email: patient.email || '',
        PhotoFileId: patient.photoFileId || '', JoinedDate: patient.joinedDate || todayStr_(),
        CreatedAt: isNew ? nowStr_() : patient.createdAt || nowStr_(), UpdatedAt: nowStr_()
      };
      if (isNew) {
        appendRow_(sheet, CONFIG.HEADERS.Patients, obj);
      } else {
        var rowIndex = findRowIndexById_(sheet, 'ID', patient.id);
        if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลคนไข้ที่จะแก้ไข');
        var before = getRows_(sheet).filter(function (p) { return p.ID === patient.id; })[0];
        updateRowByIndex_(sheet, CONFIG.HEADERS.Patients, rowIndex, obj);
        // A patient made while dispensing (รออัพเดท) has its name on records / withdrawals / deposits already: bring them up to date.
        if (before && isPendingPatientName_(patientFullName_(before))) renamePatientRefs_(obj.ID, patientFullName_(obj), obj.Phone);
      }
      writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Patient', obj.ID, obj.FirstName + ' ' + obj.LastName);
      invalidatePatientsLiteCache_();
      return { ok: true, data: mapPatientOut_(Object.assign({ _row: 0 }, obj)) };
    } finally {
      lock.releaseLock();
    }
  });
}

function deletePatient(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.PATIENTS);
    var rowIndex = findRowIndexById_(sheet, 'ID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลคนไข้');
    deleteRowByIndex_(sheet, rowIndex);
    writeAudit_(session, 'DELETE', 'Patient', id, '');
    invalidatePatientsLiteCache_();
    return { ok: true };
  });
}

/* ======================================================================
   ตั้งค่าคลีนิค — Doctors / Sales / Categories / Staff / ClinicSettings
   All writes here are admin-only and invalidate the master-data cache.
   ====================================================================== */

function listDoctors(token) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.DOCTORS));
    return { ok: true, data: rows.map(function (d) {
      return { id: d.DoctorID, name: d.Name, status: d.Status || 'active', minAmount: d.MinAmount || 0, commissionPct: d.CommissionPct || 0, row: d._row };
    }) };
  });
}

function saveDoctor(token, doctor) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    requireFields_(doctor, { name: 'ชื่อแพทย์' });
    var sheet = getSheet_(CONFIG.SHEETS.DOCTORS);
    var isNew = !doctor.id;
    var obj = {
      DoctorID: isNew ? ('D' + nextSeq_('DOCTOR', 3)) : doctor.id,
      Name: doctor.name, Status: doctor.status || 'active', MinAmount: requireNumber_(doctor.minAmount || 0, 'ยอดขั้นต่ำ', { min: 0 }),
      CommissionPct: requireNumber_(doctor.commissionPct || 0, '% Commission', { min: 0 }),
      CreatedAt: isNew ? nowStr_() : (doctor.createdAt || nowStr_())
    };
    if (isNew) appendRow_(sheet, CONFIG.HEADERS.Doctors, obj);
    else {
      var rowIndex = findRowIndexById_(sheet, 'DoctorID', doctor.id);
      if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลแพทย์');
      updateRowByIndex_(sheet, CONFIG.HEADERS.Doctors, rowIndex, obj);
    }
    invalidateMasterCache_();
    writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Doctor', obj.DoctorID, obj.Name);
    return { ok: true, data: obj };
  });
}

function deleteDoctor(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.DOCTORS);
    var rowIndex = findRowIndexById_(sheet, 'DoctorID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลแพทย์');
    deleteRowByIndex_(sheet, rowIndex);
    invalidateMasterCache_();
    writeAudit_(session, 'DELETE', 'Doctor', id, '');
    return { ok: true };
  });
}

function listSales(token) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.SALES));
    return { ok: true, data: rows.map(function (s) {
      return { id: s.SalesID, name: s.Name, status: s.Status || 'active', commissionRate: s.CommissionRate || 0, minAmount: s.MinAmount || 0, row: s._row };
    }) };
  });
}

function saveSales(token, sales) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    requireFields_(sales, { name: 'ชื่อเซลล์' });
    var sheet = getSheet_(CONFIG.SHEETS.SALES);
    var isNew = !sales.id;
    var obj = {
      SalesID: isNew ? ('SL' + nextSeq_('SALES', 3)) : sales.id,
      Name: sales.name, Status: sales.status || 'active',
      CommissionRate: requireNumber_(sales.commissionRate || 0, 'อัตราค่าคอมมิชชั่น', { min: 0 }),
      MinAmount: requireNumber_(sales.minAmount || 0, 'ยอดขั้นต่ำ', { min: 0 }),
      CreatedAt: isNew ? nowStr_() : (sales.createdAt || nowStr_())
    };
    if (isNew) appendRow_(sheet, CONFIG.HEADERS.Sales, obj);
    else {
      var rowIndex = findRowIndexById_(sheet, 'SalesID', sales.id);
      if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลเซลล์');
      updateRowByIndex_(sheet, CONFIG.HEADERS.Sales, rowIndex, obj);
    }
    invalidateMasterCache_();
    writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Sales', obj.SalesID, obj.Name);
    return { ok: true, data: obj };
  });
}

function deleteSales(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.SALES);
    var rowIndex = findRowIndexById_(sheet, 'SalesID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลเซลล์');
    deleteRowByIndex_(sheet, rowIndex);
    invalidateMasterCache_();
    writeAudit_(session, 'DELETE', 'Sales', id, '');
    return { ok: true };
  });
}

/* ---------------------------------------------------------------- */
/* PROMOTIONS — จัดการโปรโมชันหน้าคลินิก. Since round 13 this list is also    */
/* consumed live by the treatment record modal's "รายการโปร" picker (via     */
/* buildMasterData_) and its DoctorSharePct feeds the revenue-split engine — */
/* see the Promotions header comment above. Every write here must           */
/* invalidateMasterCache_() so record-modal dropdowns/pricing don't go       */
/* stale against the (up to MASTER_DATA_TTL-seconds-old) cached master data. */
/* ---------------------------------------------------------------- */
function listPromotions(token) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.PROMOTIONS));
    return { ok: true, data: rows.map(function (p) {
      var doctorPct = Number(p.DoctorSharePct) || 0;
      return {
        id: p.PromoID, name: p.Name, price: Number(p.Price) || 0,
        doctorSharePct: doctorPct, clinicSharePct: 100 - doctorPct,
        status: p.Status || 'active'
      };
    }) };
  });
}

function savePromotion(token, promo) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    requireFields_(promo, { name: 'ชื่อโปรโมชัน' });
    var sheet = getSheet_(CONFIG.SHEETS.PROMOTIONS);
    var isNew = !promo.id;
    var doctorPct = requireNumber_(promo.doctorSharePct || 0, '% ส่วนแบ่งแพทย์', { min: 0 });
    if (doctorPct > 100) throw ValidationError_('% ส่วนแบ่งแพทย์ ต้องไม่เกิน 100');
    var obj = {
      PromoID: isNew ? ('PM' + nextSeq_('PROMO', 3)) : promo.id,
      Name: promo.name,
      Price: requireNumber_(promo.price || 0, 'ราคา', { min: 0 }),
      DoctorSharePct: doctorPct,
      Status: promo.status || 'active',
      CreatedAt: isNew ? nowStr_() : (promo.createdAt || nowStr_()),
      UpdatedAt: nowStr_()
    };
    if (isNew) appendRow_(sheet, CONFIG.HEADERS.Promotions, obj);
    else {
      var rowIndex = findRowIndexById_(sheet, 'PromoID', promo.id);
      if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลโปรโมชัน');
      updateRowByIndex_(sheet, CONFIG.HEADERS.Promotions, rowIndex, obj);
    }
    invalidateMasterCache_();
    writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Promotion', obj.PromoID, obj.Name);
    return { ok: true, data: obj };
  });
}

/** Quick active/inactive flip from the table's toggle switch — avoids making
 * the client resend the full promotion payload just to change one field. */
function togglePromotionStatus(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.PROMOTIONS);
    var rowIndex = findRowIndexById_(sheet, 'PromoID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลโปรโมชัน');
    var row = getRows_(sheet).filter(function (r) { return r.PromoID === id; })[0];
    var newStatus = row.Status === 'active' ? 'inactive' : 'active';
    // updateRowByIndex_ rewrites the WHOLE row (any header missing from the
    // object it's given is written as blank) — merge onto the existing row
    // rather than passing a partial {Status, UpdatedAt} obj, or every other
    // column (name/price/%) would be wiped out.
    var obj = {
      PromoID: row.PromoID, Name: row.Name, Price: row.Price, DoctorSharePct: row.DoctorSharePct,
      Status: newStatus, CreatedAt: row.CreatedAt, UpdatedAt: nowStr_()
    };
    updateRowByIndex_(sheet, CONFIG.HEADERS.Promotions, rowIndex, obj);
    invalidateMasterCache_();
    writeAudit_(session, 'UPDATE', 'Promotion', id, 'status -> ' + newStatus);
    return { ok: true, data: { status: newStatus } };
  });
}

function deletePromotion(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.PROMOTIONS);
    var rowIndex = findRowIndexById_(sheet, 'PromoID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลโปรโมชัน');
    deleteRowByIndex_(sheet, rowIndex);
    invalidateMasterCache_();
    writeAudit_(session, 'DELETE', 'Promotion', id, '');
    return { ok: true };
  });
}

/* ---------------------------------------------------------------- */
/* รายการหัตถการ (จัดการสินค้า/บริการ) — the record modal's หัตถการ   */
/* picker reads the active ones from master data, so every write here   */
/* invalidates it, same as Promotions above.                             */
/* ---------------------------------------------------------------- */
function mapProcedureOut_(p) {
  return { id: p.ProcID, name: p.Name, category: p.Category || '', price: Number(p.Price) || 0, status: p.Status || 'active' };
}

function listProcedures(token) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.PROCEDURES));
    rows.sort(function (a, b) { return String(a.Category).localeCompare(String(b.Category), 'th') || String(a.Name).localeCompare(String(b.Name), 'th'); });
    return { ok: true, data: rows.map(mapProcedureOut_) };
  });
}

function saveProcedure(token, proc) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    requireFields_(proc, { name: 'ชื่อหัตถการ' });
    var sheet = getSheet_(CONFIG.SHEETS.PROCEDURES);
    var isNew = !proc.id;
    var existing = isNew ? null : getRows_(sheet).filter(function (r) { return r.ProcID === proc.id; })[0];
    if (!isNew && !existing) throw ValidationError_('ไม่พบข้อมูลหัตถการ');
    var obj = {
      ProcID: isNew ? ('PR' + nextSeq_('PROCEDURE', 4)) : proc.id,
      Name: String(proc.name).trim(), Category: proc.category || '',
      Price: requireNumber_(proc.price || 0, 'ราคา', { min: 0 }),
      Status: proc.status === 'inactive' ? 'inactive' : 'active',
      CreatedAt: isNew ? nowStr_() : existing.CreatedAt, UpdatedAt: nowStr_()
    };
    if (isNew) appendRow_(sheet, CONFIG.HEADERS.Procedures, obj);
    else updateRowByIndex_(sheet, CONFIG.HEADERS.Procedures, existing._row, obj);
    invalidateMasterCache_();
    writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Procedure', obj.ProcID, obj.Name);
    return { ok: true, data: mapProcedureOut_(obj) };
  });
}

function toggleProcedureStatus(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.PROCEDURES);
    var row = getRows_(sheet).filter(function (r) { return r.ProcID === id; })[0];
    if (!row) throw ValidationError_('ไม่พบข้อมูลหัตถการ');
    var newStatus = row.Status === 'inactive' ? 'active' : 'inactive';
    updateRowByIndex_(sheet, CONFIG.HEADERS.Procedures, row._row, Object.assign({}, row, { Status: newStatus, UpdatedAt: nowStr_() }));
    invalidateMasterCache_();
    writeAudit_(session, 'UPDATE', 'Procedure', id, 'status -> ' + newStatus);
    return { ok: true, data: { status: newStatus } };
  });
}

function deleteProcedure(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.PROCEDURES);
    var rowIndex = findRowIndexById_(sheet, 'ProcID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบข้อมูลหัตถการ');
    deleteRowByIndex_(sheet, rowIndex);
    invalidateMasterCache_();
    writeAudit_(session, 'DELETE', 'Procedure', id, '');
    return { ok: true };
  });
}

/** type: 'treatment' | 'stock' | 'expense' */
function listCategories(token, type) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.CATEGORIES));
    if (type) rows = rows.filter(function (c) { return c.Type === type; });
    rows.sort(function (a, b) { return (Number(a.SortOrder) || 0) - (Number(b.SortOrder) || 0); });
    return { ok: true, data: rows.map(function (c) {
      return { id: c.CategoryID, type: c.Type, name: c.Name, sortOrder: c.SortOrder || 0, row: c._row };
    }) };
  });
}

function saveCategory(token, cat) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    requireFields_(cat, { name: 'ชื่อหมวดหมู่', type: 'ประเภท' });
    if (['treatment', 'stock', 'expense'].indexOf(cat.type) === -1) throw ValidationError_('ประเภทหมวดหมู่ไม่ถูกต้อง');
    var sheet = getSheet_(CONFIG.SHEETS.CATEGORIES);
    var isNew = !cat.id;
    var obj = {
      CategoryID: isNew ? ('C' + nextSeq_('CATEGORY', 3)) : cat.id,
      Type: cat.type, Name: cat.name, SortOrder: cat.sortOrder || 0
    };
    if (isNew) appendRow_(sheet, CONFIG.HEADERS.Categories, obj);
    else {
      var rowIndex = findRowIndexById_(sheet, 'CategoryID', cat.id);
      if (rowIndex < 0) throw ValidationError_('ไม่พบหมวดหมู่');
      updateRowByIndex_(sheet, CONFIG.HEADERS.Categories, rowIndex, obj);
    }
    invalidateMasterCache_();
    writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Category', obj.CategoryID, obj.Name);
    return { ok: true, data: obj };
  });
}

function deleteCategory(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.CATEGORIES);
    var rowIndex = findRowIndexById_(sheet, 'CategoryID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบหมวดหมู่');
    deleteRowByIndex_(sheet, rowIndex);
    invalidateMasterCache_();
    writeAudit_(session, 'DELETE', 'Category', id, '');
    return { ok: true };
  });
}

/** Admin-only staff/user list & management (create/edit/deactivate; password reset via resetStaffPassword). */
function listStaff(token) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.STAFF));
    return { ok: true, data: rows.map(function (s) {
      return { id: s.StaffID, name: s.Name, role: s.Role, username: s.Username, lineId: s.LineID, lineNotify: staffLineNotify_(s), level: s.Level, active: !isFalse_(s.Active), row: s._row };
    }) };
  });
}

function saveStaff(token, staff) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    requireFields_(staff, { name: 'ชื่อ', username: 'ชื่อผู้ใช้', level: 'สิทธิ์การเข้าถึง' });
    if (['admin', 'staff'].indexOf(staff.level) === -1) throw ValidationError_('สิทธิ์การเข้าถึงไม่ถูกต้อง');
    var sheet = getSheet_(CONFIG.SHEETS.STAFF);
    var rows = getRows_(sheet);
    var usernameTaken = rows.some(function (s) {
      return String(s.Username).toLowerCase() === String(staff.username).toLowerCase() && s.StaffID !== staff.id;
    });
    if (usernameTaken) throw ValidationError_('ชื่อผู้ใช้นี้ถูกใช้แล้ว');

    var isNew = !staff.id;
    var lineId = String(staff.lineId || '').trim();
    var existingRow = isNew ? null : findStaffRow_(rows, staff.id, { row: staff.row });
    var notify = staff.lineNotify === undefined ? (existingRow ? staffLineNotify_(existingRow) : false) : (staff.lineNotify === true || String(staff.lineNotify).toUpperCase() === 'TRUE');
    if (notify && !lineId) throw ValidationError_('กรอก LINE ID ก่อน จึงจะเลือก "รับข้อมูลผ่าน LINE" ได้');
    if (isNew) {
      var salt = Utilities.getUuid();
      // Skip IDs already in the sheet, in case the STAFF counter is behind hand-added rows.
      var staffId;
      do { staffId = 'S' + nextSeq_('STAFF', 4); } while (rows.some(function (s) { return String(s.StaffID) === staffId; }));
      var obj = {
        StaffID: staffId, Name: staff.name, Role: staff.role || '', Username: staff.username,
        PasswordHash: hashPassword_('12345', salt), PasswordSalt: salt, LineID: lineId,
        Level: staff.level, Active: 'TRUE', CreatedAt: nowStr_(), LineNotify: notify ? 'TRUE' : 'FALSE'
      };
      appendRow_(sheet, CONFIG.HEADERS.Staff, obj);
      invalidateMasterCache_();
      writeAudit_(session, 'CREATE', 'Staff', obj.StaffID, obj.Name);
      return { ok: true, data: obj, message: 'สร้างผู้ใช้ใหม่แล้ว รหัสผ่านเริ่มต้นคือ 12345' };
    } else {
      var existing = existingRow;
      var rowIndex = existing._row;
      var updated = Object.assign({}, existing, {
        Name: staff.name, Role: staff.role || '', Username: staff.username,
        LineID: lineId, Level: staff.level, Active: staff.active === false ? 'FALSE' : 'TRUE', LineNotify: notify ? 'TRUE' : 'FALSE'
      });
      updateRowByIndex_(sheet, CONFIG.HEADERS.Staff, rowIndex, updated);
      invalidateMasterCache_();
      writeAudit_(session, 'UPDATE', 'Staff', staff.id, staff.name);
      return { ok: true, data: updated };
    }
  });
}

function deleteStaff(token, id, row) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.STAFF);
    var user = findStaffRow_(getRows_(sheet), id, { row: row });
    if (String(user.Username).toLowerCase() === String(session.username).toLowerCase()) throw ValidationError_('ไม่สามารถลบบัญชีของตัวเองได้');
    deleteRowByIndex_(sheet, user._row);
    invalidateMasterCache_();
    writeAudit_(session, 'DELETE', 'Staff', id, user.Username);
    return { ok: true };
  });
}

/** ข้อมูลบริษัท (clinic info for receipts) — stored as ClinicSettings key/value rows. */
function getClinicSettings(token) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS));
    var out = {};
    rows.forEach(function (r) { out[r.Key] = r.Value; });
    return { ok: true, data: out };
  });
}

/** settings: plain object of key->value, e.g. {name, address, phone, taxId, logoFileId} */
function saveClinicSettings(token, settings) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS);
    var rows = getRows_(sheet);
    Object.keys(settings || {}).forEach(function (key) {
      var existing = rows.filter(function (r) { return r.Key === key; })[0];
      if (existing) {
        updateRowByIndex_(sheet, CONFIG.HEADERS.ClinicSettings, existing._row, { Key: key, Value: settings[key] });
      } else {
        appendRow_(sheet, CONFIG.HEADERS.ClinicSettings, { Key: key, Value: settings[key] });
      }
    });
    invalidateMasterCache_();
    writeAudit_(session, 'UPDATE', 'ClinicSettings', '', JSON.stringify(settings));
    return { ok: true };
  });
}

/* ======================================================================
   จัดการสต๊อกสินค้า/อุปกรณ์ — Stock
   ====================================================================== */

// ราคาขาย quantity tiers — one Stock column per tier (Price1, Price3, ...).
var STOCK_PRICE_TIERS = [1, 3, 5, 10, 20, 50];

/** An item's pack: {size, unit} for "1 unit = size x Unit" (e.g. 1 กล่อง = 5 ขวด; size 1 is allowed and splits nothing), {size: 1, unit: ''} when it has none. */
function stockPack_(s) {
  var size = Number(numOrNull_(s && s.PackSize)), unit = String((s && s.PackUnit) || '').trim();
  return size > 0 && unit ? { size: size, unit: unit } : { size: 1, unit: '' };
}
/** ราคาทุน per หน่วยย่อย: CostPrice is entered per PackUnit when the item has one, so it is divided by PackSize (no pack: as typed). */
function stockUnitCost_(s) { return Math.round((Number(s && s.CostPrice) || 0) / stockPack_(s).size * 10000) / 10000; }
/**
 * A ราคาทุน snapshot (record line / จัดยา-เบิกยา) per หน่วยย่อย. One taken before CostPrice became per PackUnit holds CostPrice as it
 * was (the whole pack's cost now): when it equals the item's CostPrice and the item has a pack, it is divided by PackSize.
 */
function snapUnitCost_(cost, s) {
  var c = Number(cost) || 0;
  return stockPack_(s).size > 1 && c > 0 && c === (Number(s && s.CostPrice) || 0) ? stockUnitCost_(s) : c;
}
/**
 * What `qty` small units cost: the whole packs at the pack price `packPrice`, the rest at `smallPrice` per small unit (blank / null =
 * the pack price ÷ size). No pack (size 1) is plain qty x price. E.g. size 5, 850 / 200: 12 -> 2 x 850 + 2 x 200 = 2100.
 */
function packAmount_(qty, size, packPrice, smallPrice) {
  if (!(size > 1)) return round2_(qty * packPrice);
  var whole = Math.floor(qty / size + 1e-9), rest = qty - whole * size;
  var each = smallPrice === '' || smallPrice == null ? packPrice / size : smallPrice;
  return round2_(whole * packPrice + rest * each);
}
/**
 * The pack a charged line is priced by: the one the client saved/picked with the line (a snapshot, so a record from before the item
 * got a pack keeps pricing per small unit), else the item's own. A line of q small units is charged q / size x unitPrice.
 */
function linePack_(it, item) {
  var cur = stockPack_(item);
  var size = it.packSize == null || it.packSize === '' ? cur.size : Number(it.packSize);
  if (!isFinite(size) || size < 1) size = 1;
  return { size: size, unit: size > 1 ? (size === cur.size ? cur.unit : String(it.packUnit || '').trim().slice(0, 30)) : '' };
}
// StockLog.Kind values. '' (rows written before Kind existed) reads as 'update'.
var STOCK_LOG_KINDS = { update: 1, in: 1, out: 1, set: 1, import: 1, opening: 1, record: 1, withdraw: 1, purchase: 1 };

function listStock(token, opts) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    opts = opts || {};
    var filters = compactFilters_(opts.filters);
    var rows = getRows_(getSheet_(CONFIG.SHEETS.STOCK));
    if (filters.type) rows = rows.filter(function (r) { return stockTypeOf_(r) === filters.type; });
    // Stat cards count the whole tab (before search/category filters). ใกล้หมด
    // uses the item's MinQty when set, else the old fixed threshold of 10 —
    // same rule as the row badge on the client.
    var summary = { total: rows.length, low: 0, out: 0 };
    rows.forEach(function (r) {
      var qty = Number(r.Qty) || 0, min = numOrNull_(r.MinQty);
      if (qty <= 0) summary.out++;
      else if (min != null ? qty <= min : qty <= 10) summary.low++;
    });
    if (filters.q) {
      var q = String(filters.q).trim().toLowerCase();
      rows = rows.filter(function (r) { return String(r.Name).toLowerCase().indexOf(q) > -1; });
    }
    if (filters.category) rows = rows.filter(function (r) { return r.Category === filters.category; });

    // Round 25 item 1: "เรียงตาม update ล่าสุด" — sort by each item's latest
    // StockLog entry's Date (items with no log entries yet sink to the
    // bottom, then alphabetical as a tiebreaker/fallback). Join once here
    // rather than per-item, and hand the same latest-entry object to
    // mapStockOut_ so the row can show the latest จำนวนคงเหลือ without a
    // second round-trip per item.
    var latestByItem = latestStockLogByItem_();
    rows.sort(function (a, b) {
      var la = latestByItem[a.ItemID], lb = latestByItem[b.ItemID];
      var da = la ? dateStr_(la.Date) : '';
      var db = lb ? dateStr_(lb.Date) : '';
      if (da !== db) return db.localeCompare(da);
      return String(a.Name).localeCompare(String(b.Name), 'th');
    });
    var showCost = session.level === 'admin';
    var page = paginate_(rows, opts.page, opts.pageSize);
    // จำนวนฝาก = ยาฝาก still held for patients (MedDeposits). Dispensing already
    // took those units out of Stock.Qty, so Qty is what's พร้อมใช้ and the two
    // together are what's physically at the clinic.
    var depositByItem = {};
    if (filters.type !== 'supply' && filters.type !== 'oral') {
      getRows_(getSheet_(CONFIG.SHEETS.MED_DEPOSITS)).forEach(function (d) {
        var q = Number(d.QtyRemaining) || 0;
        if (q > 0) depositByItem[d.ItemID] = round2_((depositByItem[d.ItemID] || 0) + q);
      });
    }
    page.items = page.items.map(function (r) {
      var o = mapStockOut_(r, latestByItem[r.ItemID], showCost);
      o.depositQty = depositByItem[r.ItemID] || 0;
      return o;
    });
    page.summary = summary;
    return { ok: true, data: page };
  });
}

/** Returns {ItemID: latestStockLogRow} — the most recent (by Date, then CreatedAt as a same-day tiebreaker) StockLog row per item. Shared by listStock's sort/display and by every StockLog write's Stock.Qty re-sync so "latest wins" is defined in exactly one place. */
function latestStockLogByItem_() {
  var logRows = getRows_(getSheet_(CONFIG.SHEETS.STOCK_LOG));
  var latestByItem = {};
  logRows.forEach(function (l) {
    var cur = latestByItem[l.ItemID];
    if (!cur || dateStr_(l.Date) > dateStr_(cur.Date) ||
      (dateStr_(l.Date) === dateStr_(cur.Date) && String(l.CreatedAt) > String(cur.CreatedAt))) {
      latestByItem[l.ItemID] = l;
    }
  });
  return latestByItem;
}

/** Re-syncs Stock.Qty for one item to its TRUE latest StockLog entry (by date, not necessarily whichever entry was just saved/edited — a backdated entry may not be the latest). Called after every StockLog write so Stock.Qty stays a correct denormalized cache by construction. */
function resyncStockQtyFromLog_(itemId) {
  var stockSheet = getSheet_(CONFIG.SHEETS.STOCK);
  var latest = latestStockLogByItem_()[itemId];
  if (!latest) return;
  var stockRowIndex = findRowIndexById_(stockSheet, 'ItemID', itemId);
  if (stockRowIndex < 0) return;
  var stockRow = getRows_(stockSheet).filter(function (r) { return r._row === stockRowIndex; })[0];
  updateRowByIndex_(stockSheet, CONFIG.HEADERS.Stock, stockRowIndex, Object.assign({}, stockRow, { Qty: Number(latest.QtyRemaining) || 0, UpdatedAt: nowStr_() }));
}

/** 'medicine' (ยา), 'oral' (ยาทาน) or 'supply' (เวชภัณฑ์) — rows saved before StockType existed are blank and count as 'supply'. */
function stockTypeOf_(s) {
  return stockTypeFrom_(s.StockType);
}
function stockTypeFrom_(t) {
  return t === 'medicine' ? 'medicine' : (t === 'oral' ? 'oral' : 'supply');
}

/** Blank cell -> null (so the client can show "-"), anything else -> Number. */
function numOrNull_(v) {
  if (v === '' || v === null || v === undefined) return null;
  // A number written into a date-formatted cell is stored as a date serial
  // (10 -> 1900-01-09) and read back as a Date — recover the number (days
  // since 1899-12-30), snapping tiny old-timezone offsets to whole numbers.
  if (isDate_(v)) {
    var days = (v.getTime() - new Date(1899, 11, 30).getTime()) / 864e5;
    return Math.abs(days - Math.round(days)) < 0.05 ? Math.round(days) : round2_(days);
  }
  return Number(v) || 0;
}

/** Optional numeric input (blank allowed, else must be >= 0) -> value to store ('' for blank). */
function optionalNumber_(v, label) {
  if (v === '' || v === null || v === undefined) return '';
  return requireNumber_(v, label, { min: 0 });
}

/** `showCost` must only be true for admins — ราคาทุน never leaves the server otherwise. */
function mapStockOut_(s, latestLog, showCost) {
  var out = {
    id: s.ItemID, name: s.Name, category: s.Category, unit: s.Unit, qty: Number(s.Qty) || 0, row: s._row,
    packUnit: stockPack_(s).unit, packSize: stockPack_(s).size, smallPrice: stockPack_(s).size > 1 ? numOrNull_(s.SmallPrice) : null,
    type: stockTypeOf_(s),
    minQty: numOrNull_(s.MinQty),
    prices: STOCK_PRICE_TIERS.map(function (t) { return numOrNull_(s['Price' + t]); }),
    latestDate: latestLog ? dateStr_(latestLog.Date) : null,
    latestQtyRemaining: latestLog ? (Number(latestLog.QtyRemaining) || 0) : null
  };
  if (showCost) out.costPrice = numOrNull_(s.CostPrice);
  return out;
}

function searchStock(token, q, limit) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    q = String(q || '').trim().toLowerCase();
    if (!q) return { ok: true, data: [] };
    var rows = getRows_(getSheet_(CONFIG.SHEETS.STOCK));
    var matches = rows.filter(function (r) { return String(r.Name).toLowerCase().indexOf(q) > -1; }).slice(0, limit || 8);
    return { ok: true, data: matches.map(function (r) { return mapStockOut_(r, null, session.level === 'admin'); }) };
  });
}

/** Builds one StockLog row object. qtyIn/qtyOut/qtyRemaining are already-validated numbers. */
function stockLogRow_(session, logId, date, item, kind, qtyIn, qtyOut, qtyRemaining, note) {
  return {
    LogID: logId, Date: date, ItemID: item.ItemID, ItemName: item.Name,
    QtyIn: qtyIn, QtyRemaining: qtyRemaining, Note: note || '',
    CreatedBy: session.username, CreatedAt: nowStr_(), QtyOut: qtyOut, Kind: kind
  };
}

/**
 * item: {id?, type, name, category, unit, packUnit?, packSize?, minQty, costPrice, prices:[6], qty}.
 * `qty` is only used when creating an item (written as a ยอดยกมา StockLog
 * entry); an existing item's quantity only changes through StockLog writes
 * (adjustStock / saveStockUpdate / importStockCsv), never through this form.
 */
function saveStockItem(token, item) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    requireFields_(item, { name: 'ชื่อสินค้า', category: 'หมวดหมู่', unit: 'หน่วยนับ' });
    var isAdmin = session.level === 'admin';
    var prices = Array.isArray(item.prices) ? item.prices : [];

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.STOCK);
      var isNew = !item.id;
      var existing = null;
      if (!isNew) {
        existing = getRows_(sheet).filter(function (r) { return r.ItemID === item.id; })[0];
        if (!existing) throw ValidationError_('ไม่พบสินค้า');
      }
      var initialQty = isNew ? requireNumber_(item.qty || 0, 'จำนวนคงเหลือ', { min: 0 }) : 0;
      // The optional bigger unit: both the name and "how many Unit in one" or neither.
      var packUnit = String(item.packUnit || '').trim(), packSize = '', smallPrice = '';
      if (packUnit || (item.packSize !== '' && item.packSize != null)) {
        if (!packUnit) throw ValidationError_('กรุณากรอกชื่อหน่วยใหญ่ (เช่น กล่อง)');
        packSize = requireNumber_(item.packSize, '1 ' + packUnit + ' เท่ากับกี่ ' + item.unit, { min: 0 });
        if (!(packSize > 0)) throw ValidationError_('1 ' + packUnit + ' เท่ากับกี่ ' + item.unit + ' ต้องมากกว่า 0'); // blank/0 would divide by zero; 1 : 1 is fine
        if (packSize !== 1 && packUnit === String(item.unit).trim()) throw ValidationError_('หน่วยใหญ่ต้องไม่ซ้ำกับหน่วยย่อย');
        smallPrice = optionalNumber_(item.smallPrice, 'ราคาขายต่อ' + item.unit);
      }
      var obj = Object.assign({}, existing || {}, {
        PackUnit: packUnit, PackSize: packSize, SmallPrice: smallPrice,
        ItemID: isNew ? ('ST' + nextSeq_('STOCK', 4)) : item.id,
        Name: String(item.name).trim(), Category: item.category, Unit: item.unit,
        Qty: isNew ? initialQty : (Number(existing.Qty) || 0),
        CreatedAt: isNew ? nowStr_() : existing.CreatedAt, UpdatedAt: nowStr_(),
        StockType: stockTypeFrom_(item.type),
        MinQty: optionalNumber_(item.minQty, 'จำนวนสต๊อกขั้นต่ำ'),
        CostPrice: isAdmin ? optionalNumber_(item.costPrice, 'ราคาทุน') : (existing ? existing.CostPrice : '')
      });
      STOCK_PRICE_TIERS.forEach(function (t, i) { obj['Price' + t] = optionalNumber_(prices[i], 'ราคาขาย ' + t + ' ' + (packUnit || 'ชิ้น')); });
      delete obj._row;

      if (isNew) {
        appendRow_(sheet, CONFIG.HEADERS.Stock, obj);
        if (initialQty > 0) {
          appendRow_(getSheet_(CONFIG.SHEETS.STOCK_LOG), CONFIG.HEADERS.StockLog,
            stockLogRow_(session, 'SL' + nextSeq_('STOCKLOG', 5), todayStr_(), obj, 'opening', initialQty, 0, initialQty, 'ยอดยกมา'));
        }
      } else {
        updateRowByIndex_(sheet, CONFIG.HEADERS.Stock, existing._row, obj);
      }
      writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Stock', obj.ItemID, obj.Name);
      invalidateStockLiteCache_();
      return { ok: true, data: mapStockOut_(Object.assign({ _row: 0 }, obj), null, isAdmin) };
    } finally {
      lock.releaseLock();
    }
  });
}

/**
 * Adjusts stock quantity by a signed delta. Previously called automatically
 * from saveRecord/deleteRecord to deduct/restore supplies used on a
 * treatment record; Round 14 item 1.2 removed that automatic linkage.
 * Left in place, currently unused (manual adjustments go through
 * adjustStock below, which also writes the StockLog history).
 */
function adjustStockQty_(itemId, delta) {
  var sheet = getSheet_(CONFIG.SHEETS.STOCK);
  var rowIndex = findRowIndexById_(sheet, 'ItemID', itemId);
  if (rowIndex < 0) return;
  var rows = getRows_(sheet);
  var row = rows.filter(function (r) { return r._row === rowIndex; })[0];
  var newQty = Math.max(0, (Number(row.Qty) || 0) + delta);
  updateRowByIndex_(sheet, CONFIG.HEADERS.Stock, rowIndex, Object.assign({}, row, { Qty: newQty, UpdatedAt: nowStr_() }));
}

function deleteStockItem(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.STOCK);
    var rowIndex = findRowIndexById_(sheet, 'ItemID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบสินค้า');
    deleteRowByIndex_(sheet, rowIndex);
    writeAudit_(session, 'DELETE', 'Stock', id, '');
    invalidateStockLiteCache_();
    return { ok: true };
  });
}

/**
 * Adjust one item's stock. payload: {itemId, date, kind, qty, note} where
 * kind is 'in' (รับเข้า: +qty), 'out' (เบิกออก: -qty) or 'set' (ปรับยอด:
 * the counted remaining becomes qty). The starting point is the item's
 * current Stock.Qty (= its latest StockLog QtyRemaining).
 */
function adjustStock(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    payload = payload || {};
    requireFields_(payload, { itemId: 'สินค้า', date: 'วันที่', kind: 'ประเภทการปรับ' });
    requireDateStr_(payload.date, 'วันที่');
    if (['in', 'out', 'set'].indexOf(payload.kind) === -1) throw ValidationError_('ประเภทการปรับไม่ถูกต้อง');
    var qty = requireNumber_(payload.qty, 'จำนวน', { min: 0 });

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var item = getRows_(getSheet_(CONFIG.SHEETS.STOCK)).filter(function (r) { return r.ItemID === payload.itemId; })[0];
      if (!item) throw ValidationError_('ไม่พบสินค้า');
      var current = Number(item.Qty) || 0;
      var qtyIn = 0, qtyOut = 0, remaining;
      if (payload.kind === 'in') { qtyIn = qty; remaining = current + qty; }
      else if (payload.kind === 'out') { qtyOut = qty; remaining = current - qty; } // may go negative, same as treatment records
      else {
        remaining = qty;
        if (qty > current) qtyIn = qty - current; else qtyOut = current - qty;
      }
      var logId = 'SL' + nextSeq_('STOCKLOG', 5);
      appendRow_(getSheet_(CONFIG.SHEETS.STOCK_LOG), CONFIG.HEADERS.StockLog,
        stockLogRow_(session, logId, payload.date, item, payload.kind, qtyIn, qtyOut, remaining, payload.note));
      resyncStockQtyFromLog_(item.ItemID);
      writeAudit_(session, 'ADJUST', 'StockLog', logId, item.Name + ' ' + payload.kind + ' ' + qty);
      invalidateStockLiteCache_();
      return { ok: true, data: { logId: logId, qtyRemaining: remaining } };
    } finally {
      lock.releaseLock();
    }
  });
}

/** Reserves `n` consecutive sequence numbers in one Counters read/write (bulk imports). */
function nextSeqBlock_(counterKey, n, pad) {
  if (n <= 0) return [];
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getSheet_(CONFIG.SHEETS.COUNTERS);
    var found = getRows_(sheet).filter(function (r) { return r.Key === counterKey; })[0];
    var last = found ? Number(found.LastSeq) || 0 : 0;
    if (found) updateRowByIndex_(sheet, CONFIG.HEADERS.Counters, found._row, { Key: counterKey, LastSeq: last + n });
    else appendRow_(sheet, CONFIG.HEADERS.Counters, { Key: counterKey, LastSeq: n });
    var out = [];
    for (var i = 1; i <= n; i++) out.push(String(last + i).padStart(pad || 4, '0'));
    return out;
  } finally {
    lock.releaseLock();
  }
}

/**
 * CSV upload. payload: {type, rows:[{name, category, unit, minQty, qty,
 * costPrice, prices:[6]}]} — already parsed client-side. Rows are matched to
 * existing items of the same type by name (trimmed, case-insensitive):
 * matches are updated, the rest created. A blank cell leaves that field as
 * it was; a non-blank จำนวนคงเหลือ that differs from the current quantity is
 * written as an 'import' StockLog entry dated today. ราคาทุน is ignored for
 * non-admins. Unknown หมวดหมู่ names are added as stock categories.
 * Writes are batched (one setValues per sheet) so a few hundred rows fit
 * comfortably inside the Apps Script time limit.
 */
function importStockCsv(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    payload = payload || {};
    var type = stockTypeFrom_(payload.type);
    var input = Array.isArray(payload.rows) ? payload.rows : [];
    if (!input.length) throw ValidationError_('ไม่พบรายการในไฟล์ CSV');
    var isAdmin = session.level === 'admin';

    // Validate everything before writing anything.
    var clean = input.map(function (r, i) {
      var line = ' (แถวที่ ' + (i + 1) + ')';
      var name = String(r.name || '').trim();
      if (!name) throw ValidationError_('ไม่มีชื่อรายการ' + line);
      var prices = Array.isArray(r.prices) ? r.prices : [];
      return {
        name: name, category: String(r.category || '').trim(), unit: String(r.unit || '').trim(),
        minQty: optionalNumber_(r.minQty, 'จำนวนสต๊อกขั้นต่ำ' + line),
        qty: optionalNumber_(r.qty, 'จำนวนคงเหลือ' + line),
        costPrice: isAdmin ? optionalNumber_(r.costPrice, 'ราคาทุน' + line) : '',
        prices: STOCK_PRICE_TIERS.map(function (t, k) { return optionalNumber_(prices[k], 'ราคาขาย ' + t + ' ชิ้น' + line); })
      };
    });

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var stockSheet = getSheet_(CONFIG.SHEETS.STOCK);
      var headers = CONFIG.HEADERS.Stock;
      var allRows = getRows_(stockSheet);
      var byName = {};
      allRows.forEach(function (r) { if (stockTypeOf_(r) === type) byName[String(r.Name).trim().toLowerCase()] = r; });

      var newCount = clean.filter(function (r, i) {
        var key = r.name.toLowerCase();
        // a name repeated inside the file only creates one item
        return !byName[key] && clean.map(function (x) { return x.name.toLowerCase(); }).indexOf(key) === i;
      }).length;
      var newIds = nextSeqBlock_('STOCK', newCount, 4);
      var created = [], updated = 0, logs = [], now = nowStr_(), today = todayStr_();

      clean.forEach(function (r) {
        var key = r.name.toLowerCase();
        var row = byName[key];
        var isNew = !row;
        if (isNew) {
          row = { ItemID: 'ST' + newIds.shift(), Name: r.name, Category: '', Unit: '', Qty: 0, CreatedAt: now, StockType: type };
          byName[key] = row;
          created.push(row);
        } else if (created.indexOf(row) === -1) {
          updated++;
        }
        if (r.category) row.Category = r.category;
        if (r.unit) row.Unit = r.unit;
        if (r.minQty !== '') row.MinQty = r.minQty;
        if (r.costPrice !== '') row.CostPrice = r.costPrice;
        STOCK_PRICE_TIERS.forEach(function (t, k) { if (r.prices[k] !== '') row['Price' + t] = r.prices[k]; });
        row.UpdatedAt = now;
        if (r.qty !== '') {
          var current = Number(row.Qty) || 0;
          if (isNew || r.qty !== current) {
            logs.push({ row: row, qtyIn: Math.max(0, r.qty - current), qtyOut: Math.max(0, current - r.qty), remaining: r.qty });
            row.Qty = r.qty;
          }
        }
      });

      // One rewrite of the existing block (blank rows kept as they are) + one append block for new rows.
      // Numeric cells that were read back as dates (see numOrNull_) are written back as numbers.
      var numCols = CONFIG.NUMBER_COLUMNS.Stock;
      var toValues = function (obj) { return headers.map(function (h) { var v = obj[h] !== undefined ? obj[h] : ''; return isDate_(v) && numCols.indexOf(h) > -1 ? numOrNull_(v) : v; }); };
      if (allRows.length) {
        var lastRow = stockSheet.getLastRow();
        var block = stockSheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
        allRows.forEach(function (r) { block[r._row - 2] = toValues(r); });
        resetNumberFormats_(stockSheet, headers, 2, lastRow - 1);
        stockSheet.getRange(2, 1, lastRow - 1, headers.length).setValues(block);
      }
      if (created.length) {
        var firstNew = stockSheet.getLastRow() + 1;
        resetNumberFormats_(stockSheet, headers, firstNew, created.length);
        stockSheet.getRange(firstNew, 1, created.length, headers.length).setValues(created.map(toValues));
      }
      if (logs.length) {
        var logIds = nextSeqBlock_('STOCKLOG', logs.length, 5);
        var logSheet = getSheet_(CONFIG.SHEETS.STOCK_LOG);
        var logValues = logs.map(function (l, i) {
          var obj = stockLogRow_(session, 'SL' + logIds[i], today, l.row, 'import', l.qtyIn, l.qtyOut, l.remaining, 'นำเข้า CSV');
          return CONFIG.HEADERS.StockLog.map(function (h) { return obj[h] !== undefined ? obj[h] : ''; });
        });
        var firstLog = logSheet.getLastRow() + 1;
        resetNumberFormats_(logSheet, CONFIG.HEADERS.StockLog, firstLog, logValues.length);
        logSheet.getRange(firstLog, 1, logValues.length, CONFIG.HEADERS.StockLog.length).setValues(logValues);
      }

      // Add any หมวดหมู่ the file used that isn't a stock category yet.
      var catSheet = getSheet_(CONFIG.SHEETS.CATEGORIES);
      var knownCats = {};
      getRows_(catSheet).forEach(function (c) { if (c.Type === 'stock') knownCats[c.Name] = true; });
      var newCats = [];
      clean.forEach(function (r) { if (r.category && !knownCats[r.category]) { knownCats[r.category] = true; newCats.push(r.category); } });
      newCats.forEach(function (name) {
        appendRow_(catSheet, CONFIG.HEADERS.Categories, { CategoryID: 'C' + nextSeq_('CATEGORY', 3), Type: 'stock', Name: name, SortOrder: 0 });
      });
      if (newCats.length) invalidateMasterCache_();

      writeAudit_(session, 'IMPORT', 'Stock', '', type + ': +' + created.length + ' / ~' + updated + ' / log ' + logs.length);
      invalidateStockLiteCache_();
      return { ok: true, data: { created: created.length, updated: updated, logged: logs.length, newCategories: newCats } };
    } finally {
      lock.releaseLock();
    }
  });
}

/* ---- อัพเดตสต๊อก (round 25): StockLog — repeatable per-item movement
   history, batch-saved (one Date + one Note shared across N item lines per
   save), modeled directly on the Orders/OrderLines header+lines pattern
   above. See the StockLog HEADERS comment near the top of this file for the
   full schema rationale, and latestStockLogByItem_/resyncStockQtyFromLog_
   above for how Stock.Qty is kept in sync as a denormalized cache. ---- */

/**
 * อัพเดตสต๊อก: the user only types each item's จำนวนปัจจุบัน (what is really there). What changed since the system's count is
 * written to the history as a ปรับสต๊อก movement (kind 'set': จำนวนเข้า when more, จำนวนออก when less). An item whose count did
 * not change makes no movement. payload: {date, note, items:[{itemId, qtyRemaining}]}; one StockLog row per changed item
 * (all sharing date/note), then Stock.Qty is re-synced for every touched item.
 */
function saveStockUpdate(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    payload = payload || {};
    requireFields_(payload, { date: 'วันที่' });
    requireDateStr_(payload.date, 'วันที่');
    var items = Array.isArray(payload.items) ? payload.items : [];
    if (!items.length) throw ValidationError_('กรุณาเพิ่มรายการสินค้าอย่างน้อย 1 รายการ');

    var stockSheet = getSheet_(CONFIG.SHEETS.STOCK);
    var stockById = {};
    getRows_(stockSheet).forEach(function (r) { stockById[r.ItemID] = r; });
    items.forEach(function (it, i) {
      requireFields_(it, { itemId: 'ชื่อสินค้า (บรรทัดที่ ' + (i + 1) + ')' });
      if (!stockById[it.itemId]) throw ValidationError_('ไม่พบสินค้า (บรรทัดที่ ' + (i + 1) + ')');
      if (it.qtyRemaining === undefined || it.qtyRemaining === null || it.qtyRemaining === '') throw ValidationError_('กรุณากรอกจำนวนปัจจุบัน (บรรทัดที่ ' + (i + 1) + ')');
      requireNumber_(it.qtyRemaining, 'จำนวนปัจจุบัน (บรรทัดที่ ' + (i + 1) + ')', { min: 0 });
    });

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var logSheet = getSheet_(CONFIG.SHEETS.STOCK_LOG);
      var createdIds = [], before = {}, order = [], note = ['ปรับสต๊อก (นับจริง)', String(payload.note || '').trim()].filter(Boolean).join(' · ');
      items.forEach(function (it) {
        var item = stockById[it.itemId], current = Number(item.Qty) || 0, counted = Number(it.qtyRemaining);
        var delta = round2_(counted - current);
        if (!delta) return; // same as the system's count: nothing moved
        if (!(it.itemId in before)) { before[it.itemId] = current; order.push(it.itemId); }
        var logId = 'SL' + nextSeq_('STOCKLOG', 5);
        appendRow_(logSheet, CONFIG.HEADERS.StockLog, stockLogRow_(session, logId, payload.date, item, 'set', delta > 0 ? delta : 0, delta < 0 ? -delta : 0, counted, note));
        item.Qty = counted; // the same item twice in one batch chains off the first line
        createdIds.push(logId);
      });
      if (!createdIds.length) throw ValidationError_('จำนวนปัจจุบันตรงกับในระบบทุกรายการ — ไม่มีอะไรต้องปรับ');
      Object.keys(before).forEach(resyncStockQtyFromLog_);
      writeAudit_(session, 'ADJUST', 'StockLog', createdIds.join(','), payload.date + ' x' + createdIds.length + ' รายการ');
      invalidateStockLiteCache_();
      return { ok: true, data: { logIds: createdIds } };
    } finally {
      lock.releaseLock();
    }
  });
}

/** Full movement history for one item, newest first — shown in the Stock page's history side panel. Rows from before QtyOut existed get it derived from the previous row's remaining (prev + in - remaining). */
function getStockLog(token, itemId) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.STOCK_LOG)).filter(function (l) { return l.ItemID === itemId; });
    rows.sort(function (a, b) {
      var d = dateStr_(a.Date).localeCompare(dateStr_(b.Date));
      if (d !== 0) return d;
      return String(a.CreatedAt).localeCompare(String(b.CreatedAt));
    });
    var prev = 0;
    var out = rows.map(function (l) {
      var m = mapStockLogOut_(l);
      if (l.QtyOut === '' || l.QtyOut === null || l.QtyOut === undefined) m.qtyOut = Math.max(0, prev + m.qtyIn - m.qtyRemaining);
      prev = m.qtyRemaining;
      return m;
    });
    return { ok: true, data: out.reverse() };
  });
}

function mapStockLogOut_(l) {
  return {
    id: l.LogID, date: dateStr_(l.Date), itemId: l.ItemID, itemName: l.ItemName,
    qtyIn: Number(l.QtyIn) || 0, qtyOut: Number(l.QtyOut) || 0, qtyRemaining: Number(l.QtyRemaining) || 0,
    note: l.Note, kind: STOCK_LOG_KINDS[l.Kind] ? l.Kind : 'update', createdBy: l.CreatedBy || '', row: l._row
  };
}

/** ประวัติการเคลื่อนไหวแก้ไขไม่ได้ (read-only): a wrong count is corrected with a new ปรับสต๊อก, which adds its own movement. */
function editStockLogEntry(token, entry) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    throw ValidationError_('ประวัติการเคลื่อนไหวแก้ไขไม่ได้ — ใช้ ปรับสต๊อก / อัพเดตสต๊อก เพื่อแก้จำนวน (ระบบจะบันทึกเป็นรายการใหม่)');
  });
}
function deleteStockLogEntry(token, id) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    throw ValidationError_('ประวัติการเคลื่อนไหวลบไม่ได้ — ใช้ ปรับสต๊อก / อัพเดตสต๊อก เพื่อแก้จำนวน (ระบบจะบันทึกเป็นรายการใหม่)');
  });
}

/* ======================================================================
   บันทึกข้อมูลการรักษา + นัดหมาย + ออกใบเสร็จ — Records
   Status enum: 'unpaid' | 'paid' | 'cancelled'
   SuppliesJSON: JSON array of {itemId,name,qty,unit} — "รายการเวชภัณฑ์ที่ใช้",
     gated by UseSupplies; names are suggested from เวชภัณฑ์-type Stock items
     and lines with an itemId are taken out of Stock (see recordEffects_).
   PromoJSON: JSON array of {promoId,name,price,doctorSharePct,amount} — round
     13 "รายการโปร"; doctorSharePct is snapshotted server-side from the
     Promotions sheet at save time (never trust the client's copy).
   MedicineJSON: "รายการยา" — JSON array of {withdrawId?, itemId, name,
     qtyDispensed, qtyUsed, qtyDeposit, expiry, unitPrice, amount,
     unitCost?}: a line with withdrawId charges that จัดยา-เบิกยา line (its
     qty already left Stock); any other line is เบิกเพิ่ม and its
     qtyDispensed is taken out of Stock here. qtyDeposit (= dispensed -
     used) becomes a ยาฝาก lot expiring on `expiry`, amount = qtyDispensed *
     unitPrice is charged. Lines saved before this shape existed are
     {name, amount}.
   OwnMedJSON {name,qty} "รายการถือยาเข้า", DepositUseJSON {itemId,name,qty,
     lots} "รายการใช้ยาฝาก" (taken out of MedDeposits lots, see
     planDeposits_), MessengerJSON {name,qty,note} "รายการ Messenger/พัสดุ"
     — none of these three are charged.
   ProcedureJSON: "รายการหัตถการ" — {procId,name,price,amount}; Amount is
     their sum.
   StockApplied: 'TRUE' on records created since stock/deposit effects
     existed — only those records' lines move Stock/MedDeposits (see
     recordEffects_), so editing an older record never re-deducts it.
   OtherItemsJSON: JSON array of {label,amount} — round 13 itemized
     "รายการอื่นๆ" (OtherAmount column keeps the denormalized sum).
   ====================================================================== */

function parseSupplies_(json) {
  if (!json) return [];
  try { var arr = JSON.parse(json); return Array.isArray(arr) ? arr : []; } catch (e) { return []; }
}
// Round 13: PromoJSON/MedicineJSON/OtherItemsJSON share the same "JSON array
// or blank" shape as SuppliesJSON — reuse the same lenient parser.
var parseLineItems_ = parseSupplies_;

function stripCost_(l) { var o = Object.assign({}, l); delete o.unitCost; return o; }
/** The record's Canula lines: CanulaJSON, or (rows from before it) the one CanulaAmount as a single line. */
function canulaItemsOf_(r) {
  var list = parseLineItems_(r.CanulaJSON);
  if (list.length || !isTrue_(r.UseCanula)) return list;
  return Number(r.CanulaAmount) > 0 ? [{ name: '', qty: 1, amount: Number(r.CanulaAmount) }] : [];
}

function mapRecordOut_(r) {
  var useCanula = String(r.UseCanula) === 'TRUE' || r.UseCanula === true;
  var canulaAmount = Number(r.CanulaAmount) || 0;
  var amount = Number(r.Amount) || 0;
  var otherAmount = Number(r.OtherAmount) || 0;
  var promoAmount = Number(r.PromoAmount) || 0;
  var medicineAmount = Number(r.MedicineAmount) || 0;
  var doctorShareRaw = Number(r.DoctorShareRaw) || 0;
  var salesShare = Number(r.SalesShare) || 0;
  // grossBase = procedure + promo + canula (what the sales/doctor % apply
  // to); collected adds ยาเบิกเพิ่ม + รายการอื่นๆ, and ส่วนแบ่งคลีนิค is all of
  // it minus the sales and doctor shares (see recordClinicShare_).
  var grossBase = round2_(amount + promoAmount + (useCanula ? canulaAmount : 0));
  var collected = recordCollected_(r);
  var medicineSplit = splitMedicineLines_(r);
  return {
    id: r.RID, date: dateStr_(r.Date), patientId: r.PatientID, patientName: r.PatientName, phone: r.Phone,
    serviceCategory: r.ServiceCategory, detail: r.Detail, doctorId: r.DoctorID, doctorName: r.DoctorName,
    salesId: r.SalesID, salesName: r.SalesName, paymentMethod: r.PaymentMethod, payments: recordPayments_(r, collected),
    supplies: parseSupplies_(r.SuppliesJSON), useCanula: useCanula,
    // Records saved before UseSupplies existed have a blank flag — treat any
    // supplies they already carry as checked so editing them keeps the list.
    useSupplies: String(r.UseSupplies) === 'TRUE' || r.UseSupplies === true ||
      (r.UseSupplies === '' && parseSupplies_(r.SuppliesJSON).length > 0),
    canulaAmount: canulaAmount, amount: amount, status: r.Status || 'unpaid',
    receiptNo: r.ReceiptNo || '', note: r.Note || '', createdBy: r.CreatedBy, row: r._row,
    // Revenue-split fields (see buildDoctorShares_/recomputeDoctorDayShares_).
    // doctorShareRaw/clinicShareRaw are the plain per-record commission split
    // BEFORE the doctor's daily-minimum-guarantee top-up is applied — the
    // per-record detail panel shows these (not doctorShare/clinicShare, which
    // are the topped-up, actually-paid-out amounts) since the guarantee only
    // makes sense aggregated across a whole day; see computeDailySummaryDetail_.
    otherAmount: otherAmount,
    salesCommissionPct: r.SalesCommissionPct === '' || r.SalesCommissionPct == null ? null : Number(r.SalesCommissionPct) || 0,
    salesShare: salesShare,
    doctorCommissionPct: Number(r.DoctorCommissionPct) || 0,
    doctorShare: Number(r.DoctorShare) || 0,
    doctorShareRaw: doctorShareRaw,
    doctorShareNote: r.DoctorShareNote || '',
    doctorShares: recordDoctorShares_(r),
    clinicShare: recordClinicShare_(r),
    clinicShareRaw: round2_(collected - salesShare - doctorShareRaw),
    // Round 13 line-item groups.
    usePromo: String(r.UsePromo) === 'TRUE' || r.UsePromo === true,
    promoItems: parseLineItems_(r.PromoJSON), promoAmount: promoAmount,
    // The two ยา groups of the form (see splitMedicineLines_): ไม่คิดค่ายา = medicineItems, คิดค่ายา = chargedMedItems.
    // unitCost (ราคาทุน) stays on the server — only รายงานรายเซลล์ reads it.
    useMedicine: medicineSplit.uncharged.length > 0, medicineItems: medicineSplit.uncharged.map(stripCost_),
    useChargedMed: medicineSplit.charged.length > 0, chargedMedItems: medicineSplit.charged.map(stripCost_),
    medicineAmount: medicineAmount,
    canulaItems: canulaItemsOf_(r),
    useOralMed: isTrue_(r.UseOralMed), oralMedItems: parseLineItems_(r.OralMedJSON), oralMedAmount: Number(r.OralMedAmount) || 0,
    useProcedure: isTrue_(r.UseProcedure), procedureItems: parseLineItems_(r.ProcedureJSON),
    useOther: String(r.UseOther) === 'TRUE' || r.UseOther === true,
    otherItems: parseLineItems_(r.OtherItemsJSON),
    useOwnMed: isTrue_(r.UseOwnMed), ownMedItems: parseLineItems_(r.OwnMedJSON),
    useDepositUse: isTrue_(r.UseDepositUse), depositUseItems: parseLineItems_(r.DepositUseJSON),
    useMessenger: isTrue_(r.UseMessenger), messengerItems: parseLineItems_(r.MessengerJSON),
    stockApplied: isTrue_(r.StockApplied),
    withdrawItems: parseLineItems_(r.WithdrawJSON),
    estimatedRevenue: grossBase,
    totalCollected: collected,
    visitStatus: visitStatusOf_(r), // see visitStatusOf_: older ''/'scheduled' read as จัดยาแล้ว
    queueDate: r.QueueDate ? dateStr_(r.QueueDate) : '', queueDoctor: Number(r.QueueDoctor) || null, queuePay: null,
    visitDoctorId: r.VisitDoctorID || '', visitDoctorName: r.VisitDoctorName || '',
    // Round 14 item 1.7 — OPD photo attachment (Drive fileId; fetch its
    // viewable data URI via getPhotoUrl, same as patient/login/logo photos).
    opdImageFileId: r.OpdImageFileId || ''
  };
}

/* ======================================================================
   REVENUE SPLIT ENGINE — see the spec's formulas (ยอดชำระจากลูกค้า /
   ส่วนแบ่งเซลล์ / ส่วนแบ่งแพทย์ / ส่วนแบ่งคลินิก) and the confirmed
   clarifications: (1) "สถานะ" (payment: ชำระแล้ว/รอชำระ/ยกเลิก) stays as-is
   and still gates revenue inclusion; VisitStatus (จัดยาแล้ว/เสร็จสิ้น) is a separate, independent workflow marker. (2)
   OtherAmount/MedicineAmount ("จำนวนเงินอื่นๆ"/"ค่ายาเบิกเพิ่ม") are not in the
   sales/doctor % base; they now go to the clinic (there is no supplier share).
   ------------------------------------------------------------------------
   ROUND 13 UPDATE — ส่วนแบ่งโปรโมชัน. Per the client's explicit spec this
   round REVERSES round 12's "Promotions is standalone" decision: each
   รายการโปร line's own DoctorSharePct (from the Promotions sheet, snapshotted
   server-side) is now used — NOT the doctor's own CommissionPct — to compute
   that line's contribution to ส่วนแบ่งแพทย์. Concretely, for a record with
   procedure amount A, promo lines summing to P (with a blended
   promo-doctor-share PD = sum(line.amount * line.doctorSharePct/100)), doctor
   commission % Cd, sales commission % Cs, and canula amount K (only if
   useCanula):
     salesShare      = round(A * Cs / 100)                     -- (2) sales never sees promo money
     doctorShareRaw  = round(A * Cd / 100) + PD                -- (1)
     collected       = A + P + K + M + O                        -- M ยาเบิกเพิ่ม, O รายการอื่นๆ
     clinicShareRaw  = collected - salesShare - doctorShareRaw  -- (3) everything left over
   Since multi-doctor records, A and P are per line: each หัตถการ line pays
   its own doctor A_line * Cd_line, each โปร line pays its doctor
   P_line * promo%, and the daily minimum is per doctor (buildDoctorShares_ /
   recomputeDoctorDayShares_).
   ====================================================================== */

/** Checkbox-style flags are written as 'TRUE'/'FALSE', but Sheets stores them as real booleans — accept both. */
function isTrue_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE';
}

/** Explicitly FALSE (a blank cell is not): Staff.Active treats blank as active. */
function isFalse_(v) {
  return v === false || String(v).toUpperCase() === 'FALSE';
}

function round2_(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

/** What the patient pays for one Records row: หัตถการ + โปร + canula + ซื้อยาเพิ่ม (คิดค่ายา) + จ่ายยาทาน + รายการอื่นๆ. */
// PaymentJSON: a bill paid with more than one method, [{method, amount}] (PaymentMethod then reads e.g. "เงินสด 4,000 + โอนเงิน 500").
// Blank when paid with one method: the whole bill is on PaymentMethod.
var PAY_METHODS_ = ['เงินสด', 'บัตรเครดิต', 'โอนเงิน'];
/** The bill split by payment method, [{method, amount}]; if the bill changed after paying, the last method takes the difference. */
function recordPayments_(r, collected) {
  var list = parseLineItems_(r.PaymentJSON).filter(function (p) { return p && p.method; });
  if (list.length < 2) return r.PaymentMethod ? [{ method: String(r.PaymentMethod), amount: collected }] : [];
  var out = list.map(function (p) { return { method: String(p.method), amount: round2_(Number(p.amount) || 0) }; });
  var others = out.slice(0, -1).reduce(function (sum, p) { return sum + p.amount; }, 0);
  out[out.length - 1].amount = round2_(collected - others);
  return out;
}
function payLabel_(list) {
  return list.map(function (p) { return p.method + ' ' + Number(p.amount).toLocaleString('en-US', { maximumFractionDigits: 2 }); }).join(' + ');
}

function recordCollected_(r) {
  var canula = isTrue_(r.UseCanula) ? (Number(r.CanulaAmount) || 0) : 0;
  return round2_((Number(r.Amount) || 0) + (Number(r.PromoAmount) || 0) + canula + (Number(r.MedicineAmount) || 0) + (Number(r.OralMedAmount) || 0) + (Number(r.OtherAmount) || 0));
}

/* ---------------------------------------------------------------------
   สถานะการรักษา: จัดยาแล้ว → รอพบแพทย์ → พบแพทย์ → รอชำระเงิน → เสร็จสิ้น.
   Front moves จัดยาแล้ว → รอพบแพทย์ → พบแพทย์ (choosing the doctor) and takes payment;
   the doctor moves พบแพทย์ → รอชำระเงิน by saving the treatment record. Back
   while unpaid; เสร็จสิ้น is only ever reached by payment. Arriving (รอพบแพทย์)
   takes the day's next queue number, which the customer keeps to the end.
   --------------------------------------------------------------------- */
var VISIT_FLOW_ = ['dispensed', 'waiting_doctor', 'with_doctor', 'waiting_payment', 'completed'];

/** The record's step, whatever older rows stored: paid = เสร็จสิ้น; a stored 'completed' that isn't paid is รอชำระเงิน; ''/'scheduled' = จัดยาแล้ว. */
function visitStatusOf_(r) {
  if (r.Status === 'paid') return 'completed';
  var v = String(r.VisitStatus || '');
  if (v === 'waiting_doctor' || v === 'with_doctor' || v === 'waiting_payment') return v;
  if (v === 'completed') return r.Status === 'cancelled' ? 'completed' : 'waiting_payment';
  return 'dispensed';
}

/** The next queue number of `date` for kind 'D' (พบแพทย์) or 'P' (ชำระเงิน); starts at 1 each day. */
function nextQueueNo_(kind, date) { return Number(nextSeq_('QUEUE_' + kind + '_' + date, 1)); }

/**
 * Moves a Records row object (not yet written) to step `to`, assigning the queue number of `day` on arrival.
 * doctor ({id, name}): who the customer sees, required when going to พบแพทย์ unless the record already has one.
 * shiftDate: a record dispensed on an earlier day takes `day` as its treatment date when the customer arrives.
 * Refused once paid, and เสร็จสิ้น itself is never a target (payment does that).
 */
function applyVisitStatus_(r, to, day, shiftDate, doctor) {
  var from = visitStatusOf_(r);
  if (from === to) return;
  if (VISIT_FLOW_.indexOf(to) < 0) throw ValidationError_('สถานะการรักษาไม่ถูกต้อง');
  if (r.Status === 'paid') throw ValidationError_('ชำระเงินแล้ว — เปลี่ยนสถานะไม่ได้ (ยกเลิกการชำระเงินก่อน)');
  if (to === 'completed') throw ValidationError_('สถานะเสร็จสิ้นเกิดจากการชำระเงินเท่านั้น');
  if (to === 'with_doctor') {
    if (doctor) { r.VisitDoctorID = doctor.id; r.VisitDoctorName = doctor.name; }
    else if (!r.VisitDoctorID) throw ValidationError_('กรุณาเลือกแพทย์ที่จะเข้าพบ');
  } else if (to === 'dispensed' || to === 'waiting_doctor') {
    r.VisitDoctorID = ''; r.VisitDoctorName = '';
  }
  if (to === 'dispensed') {
    r.QueueDate = ''; r.QueueDoctor = ''; r.QueuePay = '';
  } else {
    // First arrival: the customer takes today as their queue day (and treatment date, when asked) and a doctor-queue number.
    if (!r.QueueDate) {
      if (shiftDate && dateStr_(r.Date) !== day) r.Date = day;
      r.QueueDate = day;
    }
    if (!r.QueueDoctor) r.QueueDoctor = nextQueueNo_('D', dateStr_(r.QueueDate));
    r.QueuePay = '';
  }
  r.VisitStatus = to;
}

/** ส่วนแบ่งคลีนิค = everything collected − ส่วนแบ่งเซลล์ − ส่วนแบ่งแพทย์ (final, after the daily minimum). Read this rather than the ClinicShare column, which older rows wrote without ยา/รายการอื่นๆ. */
function recordClinicShare_(r) {
  return round2_(recordCollected_(r) - (Number(r.SalesShare) || 0) - (Number(r.DoctorShare) || 0));
}

/** The record's per-doctor shares ({doctorId, name, pct, raw, share, note}); rows from before DoctorSharesJSON have their one doctor in the plain columns. */
function recordDoctorShares_(r) {
  var list = parseLineItems_(r.DoctorSharesJSON);
  if (list.length || r.DoctorSharesJSON) return list;
  return r.DoctorID ? [{
    doctorId: r.DoctorID, name: r.DoctorName || '', pct: Number(r.DoctorCommissionPct) || 0,
    raw: Number(r.DoctorShareRaw) || 0, share: Number(r.DoctorShare) || 0, note: r.DoctorShareNote || ''
  }] : [];
}

/** Writes a per-doctor share list onto a Records row object (in place) and derives the summary columns from it. */
function applyDoctorShares_(r, list) {
  r.DoctorSharesJSON = JSON.stringify(list);
  r.DoctorID = list.length ? list[0].doctorId : '';
  r.DoctorName = list.map(function (d) { return d.name; }).join(', ');
  r.DoctorCommissionPct = list.length ? list[0].pct : '';
  r.DoctorShareRaw = round2_(list.reduce(function (s, d) { return s + (Number(d.raw) || 0); }, 0));
  r.DoctorShare = round2_(list.reduce(function (s, d) { return s + (Number(d.share) || 0); }, 0));
  r.DoctorShareNote = list.map(function (d) { return d.note; }).filter(Boolean).join(' · ');
  r.ClinicShare = recordClinicShare_(r);
  return r;
}

/**
 * Raw (pre-daily-minimum) ส่วนแบ่งแพทย์ per doctor. entries: one per
 * หัตถการ line {doctorId, base: amount} (the doctor's own CommissionPct
 * applies) and one per โปร line {doctorId, extra: amount * promo
 * DoctorSharePct / 100}. Returns [{doctorId, name, pct, raw, share, note}]
 * in first-appearance order; share = raw until recomputeDoctorDayShares_
 * applies the minimum.
 */
function buildDoctorShares_(entries, doctorById) {
  var byId = {}, order = [];
  entries.forEach(function (e) {
    if (!e.doctorId) return;
    var g = byId[e.doctorId];
    if (!g) {
      var d = doctorById[e.doctorId];
      g = byId[e.doctorId] = { doctorId: e.doctorId, name: d ? d.Name : '', pct: d ? Number(d.CommissionPct) || 0 : 0, raw: 0, share: 0, note: '' };
      order.push(g);
    }
    g.raw += (Number(e.base) || 0) * g.pct / 100 + (Number(e.extra) || 0);
  });
  order.forEach(function (g) { g.raw = round2_(g.raw); g.share = g.raw; });
  return order;
}

/**
 * Enforces one doctor's daily minimum guarantee across every (non-cancelled)
 * record on one date that pays that doctor: if the doctor's raw shares for
 * the day add up to less than their MinAmount, the shortfall is topped up
 * onto their entry in the most recently saved record (with a note), and
 * their entries in the day's other records go back to plain raw. The
 * record's totals and ClinicShare are re-derived (applyDoctorShares_).
 * Must run inside the caller's script lock.
 *
 * `allRows` is an optional Records getRows_() snapshot taken after the
 * caller's own write; rows this rewrites are updated in it in place, so the
 * caller can run this for several doctors on one snapshot (see saveRecord).
 * Returns the day's group for that doctor.
 */
function recomputeDoctorDayShares_(doctorId, date, allRows) {
  if (!doctorId || !date) return [];
  var doctorRows = getRows_(getSheet_(CONFIG.SHEETS.DOCTORS));
  var doctor = doctorRows.filter(function (d) { return d.DoctorID === doctorId; })[0];
  var minAmount = doctor ? (Number(doctor.MinAmount) || 0) : 0;

  var sheet = getSheet_(CONFIG.SHEETS.RECORDS);
  var rows = allRows || getRows_(sheet);
  var entryOf = function (list) { return list.filter(function (d) { return d.doctorId === doctorId; })[0]; };
  var group = rows.filter(function (r) {
    return dateStr_(r.Date) === date && r.Status !== 'cancelled' && entryOf(recordDoctorShares_(r));
  });
  if (!group.length) return [];
  group.sort(function (a, b) { return String(a.CreatedAt).localeCompare(String(b.CreatedAt)); });

  var rawTotal = 0;
  group.forEach(function (r) { rawTotal += Number(entryOf(recordDoctorShares_(r)).raw) || 0; });
  var shortfall = minAmount > rawTotal ? round2_(minAmount - rawTotal) : 0;
  var lastIdx = group.length - 1;

  group.forEach(function (r, i) {
    var list = recordDoctorShares_(r).map(function (d) { return Object.assign({}, d); });
    var e = entryOf(list);
    e.share = Number(e.raw) || 0;
    e.note = '';
    if (shortfall > 0 && i === lastIdx) {
      e.share = round2_(e.share + shortfall);
      e.note = 'ปรับเพิ่มให้ครบยอดขั้นต่ำต่อวัน (' + minAmount.toLocaleString('en-US') + ' บาท) ของ ' + (doctor ? doctor.Name : doctorId);
    }
    var before = [r.DoctorSharesJSON, Number(r.DoctorShare), String(r.DoctorShareNote || ''), Number(r.ClinicShare)].join('|');
    applyDoctorShares_(r, list);
    if ([r.DoctorSharesJSON, Number(r.DoctorShare), String(r.DoctorShareNote || ''), Number(r.ClinicShare)].join('|') !== before) {
      updateRowByIndex_(sheet, CONFIG.HEADERS.Records, r._row, r);
    }
  });
  return group;
}

/** Re-applies the daily minimum for every doctor a record pays (before and after a change) on its date(s). */
function recomputeRecordDoctors_(oldRow, newRow, allRows) {
  var seen = {};
  [oldRow, newRow].forEach(function (r) {
    if (!r) return;
    var date = dateStr_(r.Date);
    recordDoctorShares_(r).forEach(function (d) {
      var key = d.doctorId + '|' + date;
      if (seen[key]) return;
      seen[key] = true;
      recomputeDoctorDayShares_(d.doctorId, date, allRows);
    });
  });
}

function listRecords(token, opts) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    opts = opts || {};
    var filters = compactFilters_(opts.filters);
    var rows = getRows_(getSheet_(CONFIG.SHEETS.RECORDS));
    var hnById = patientHnById_();
    if (filters.q) {
      var q = String(filters.q).trim().toLowerCase();
      var qDigits = q.replace(/[^\d]/g, '');
      rows = rows.filter(function (r) {
        return String(r.PatientName).toLowerCase().indexOf(q) > -1 || (qDigits && String(r.Phone).indexOf(qDigits) > -1) ||
          String(hnById[r.PatientID] || '').toLowerCase().indexOf(q) > -1;
      });
    }
    if (filters.doctorId) rows = rows.filter(function (r) { return recordDoctorShares_(r).some(function (d) { return d.doctorId === filters.doctorId; }); });
    if (filters.status) rows = rows.filter(function (r) { return r.Status === filters.status; });
    if (filters.visitStatus) rows = rows.filter(function (r) { return visitStatusOf_(r) === filters.visitStatus; });
    if (filters.excludeVisitStatus) rows = rows.filter(function (r) { return visitStatusOf_(r) !== filters.excludeVisitStatus; });
    if (filters.dateFrom) rows = rows.filter(function (r) { return dateStr_(r.Date) >= filters.dateFrom; });
    if (filters.dateTo) rows = rows.filter(function (r) { return dateStr_(r.Date) <= filters.dateTo; });
    // Sort by date descending (latest first) — compare normalized 'yyyy-MM-dd'
    // strings, not the raw Date objects: String(dateObj) starts with the
    // weekday name ("Sat Aug 16 2026..."), which sorts alphabetically and NOT
    // chronologically, silently scrambling the order (round 12 fix, item 1.1.1).
    rows.sort(function (a, b) {
      return dateStr_(b.Date).localeCompare(dateStr_(a.Date)) || String(b.CreatedAt).localeCompare(String(a.CreatedAt));
    });
    var page = paginate_(rows, opts.page, opts.pageSize);
    page.items = page.items.map(function (r) { var o = mapRecordOut_(r); o.hn = hnById[r.PatientID] || ''; return o; });
    return { ok: true, data: page };
  });
}

/** {PatientID: HN} for list screens (HN column and search). */
function patientHnById_() {
  var map = {};
  getRows_(getSheet_(CONFIG.SHEETS.PATIENTS)).forEach(function (p) { map[p.ID] = p.HN || ''; });
  return map;
}

/** Records grouped by day for a given year/month, for the calendar view toggle. */
function listRecordsForCalendar(token, year, month) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var prefix = year + '-' + ('0' + month).slice(-2);
    var rows = getRows_(getSheet_(CONFIG.SHEETS.RECORDS)).filter(function (r) { return dateStr_(r.Date).indexOf(prefix) === 0; });
    var byDay = {};
    rows.forEach(function (r) {
      var d = dateStr_(r.Date);
      if (!byDay[d]) byDay[d] = [];
      byDay[d].push(mapRecordOut_(r));
    });
    return { ok: true, data: byDay };
  });
}

/**
 * Aggregated daily reconciliation summary for the Records calendar's
 * day-detail side panel, also reused verbatim by the LINE daily push (see
 * sendLineDailySummary) so both surfaces always agree. Only counts records
 * with Status === 'paid' for the given date — unpaid isn't collected yet
 * and cancelled isn't real revenue.
 *
 * Pure aggregation, no auth check — shared by getDailySummaryDetail (the
 * Records-calendar day panel) and sendLineDailySummary (the LINE push),
 * so both surfaces show exactly the same numbers in exactly the same
 * shape. Doctor/sales shares are grouped by person using each record's
 * FINAL post-minimum-guarantee DoctorShare/SalesShare (not itemized per
 * treatment, and not the raw pre-top-up amount) per the clinic's spec.
 */
function computeDailySummaryDetail_(dateStr) {
  var records = getRows_(getSheet_(CONFIG.SHEETS.RECORDS)).filter(function (r) {
    return dateStr_(r.Date) === dateStr && r.Status === 'paid';
  });

  var totalCollected = 0, cashAmount = 0, transferAmount = 0, cardAmount = 0, otherAmountTotal = 0, canulaTotal = 0, clinicNet = 0;
  // Round 13: promoAmountTotal/medicineAmountTotal/supplierPayTotal are new,
  // additive stats — promo money IS included in totalCollected (it's money
  // actually paid by the patient, see mapRecordOut_.totalCollected), while
  // medicine (like OtherAmount before it) is tracked but excluded from
  // clinicNet since it's a supplier cost pass-through, not clinic revenue.
  var promoAmountTotal = 0, medicineAmountTotal = 0;
  var doctorMap = {}, salesMap = {}, otherItems = [], medicineItems = [], promoMap = {};
  records.forEach(function (r) {
    var useCanula = isTrue_(r.UseCanula);
    var canula = useCanula ? (Number(r.CanulaAmount) || 0) : 0;
    var other = Number(r.OtherAmount) || 0;
    var promo = Number(r.PromoAmount) || 0;
    var medicine = (Number(r.MedicineAmount) || 0) + (Number(r.OralMedAmount) || 0); // ซื้อยาเพิ่ม (คิดค่ายา) + จ่ายยาทาน
    var amount = Number(r.Amount) || 0;
    var collected = round2_(amount + promo + canula + medicine + other);
    totalCollected += collected;
    canulaTotal += canula;
    otherAmountTotal += other;
    promoAmountTotal += promo;
    medicineAmountTotal += medicine;
    clinicNet += recordClinicShare_(r);
    recordPayments_(r, collected).forEach(function (p) {
      if (p.method === 'เงินสด') cashAmount += p.amount;
      else if (p.method === 'โอนเงิน') transferAmount += p.amount;
      else if (p.method === 'บัตรเครดิต') cardAmount += p.amount;
    });
    recordDoctorShares_(r).forEach(function (d) {
      if (!doctorMap[d.doctorId]) doctorMap[d.doctorId] = { name: d.name, amount: 0, topped: false };
      doctorMap[d.doctorId].amount += Number(d.share) || 0;
      // DoctorShareNote is only ever set by recomputeDoctorDayShares_ when a
      // record's share was topped up to meet the doctor's daily minimum —
      // surfacing that here lets the summary mark the doctor with a footnote
      // instead of silently showing an inflated number with no explanation.
      if (d.note) doctorMap[d.doctorId].topped = true;
    });
    if (r.SalesID) {
      if (!salesMap[r.SalesID]) salesMap[r.SalesID] = { name: r.SalesName, amount: 0 };
      salesMap[r.SalesID].amount += Number(r.SalesShare) || 0;
    }
    // Round 15 item 3: itemize down to each individual line item (its own
    // "ชื่อรายการ" name/label), not one aggregate row per record — the day
    // panel's "จ่าย supplier" list previously only showed the record's
    // patient name with no way to tell which product/medicine was bought.
    if (medicine > 0) {
      parseLineItems_(r.OralMedJSON).forEach(function (line) {
        var amt = Number(line.amount) || 0;
        if (amt > 0) medicineItems.push({ recordId: r.RID, patientName: r.PatientName, name: 'ยาทาน ' + (line.name || ''), amount: round2_(amt) });
      });
      parseLineItems_(r.MedicineJSON).forEach(function (line) {
        var amt = Number(line.amount) || 0;
        if (amt > 0) medicineItems.push({ recordId: r.RID, patientName: r.PatientName, name: line.name || 'ยา', amount: round2_(amt) });
      });
    }
    if (other > 0) {
      parseLineItems_(r.OtherItemsJSON).forEach(function (line) {
        var amt = Number(line.amount) || 0;
        if (amt > 0) otherItems.push({ recordId: r.RID, patientName: r.PatientName, name: line.label || 'อื่นๆ', amount: round2_(amt) });
      });
    }
    // Round 18 item 1: itemized per-promotion breakdown ("Pro A (x1)") for
    // the day panel/LINE push, grouped by promo name across all of today's
    // records — same "group + count" shape the dashboard's byPromotion
    // aggregation (getDashboardData) already uses, just also tracking a
    // per-name occurrence count here since the day panel wants "(xN)".
    if (promo > 0) {
      parseLineItems_(r.PromoJSON).forEach(function (line) {
        var amt = Number(line.amount) || 0;
        if (amt <= 0) return;
        var key = line.name || 'ไม่ระบุ';
        if (!promoMap[key]) promoMap[key] = { name: key, qty: 0, amount: 0 };
        promoMap[key].qty += 1;
        promoMap[key].amount += amt;
      });
    }
  });

  var doctorShares = Object.keys(doctorMap).map(function (k) { return { name: doctorMap[k].name, amount: round2_(doctorMap[k].amount), topped: doctorMap[k].topped }; })
    .sort(function (a, b) { return b.amount - a.amount; });
  var salesShares = Object.keys(salesMap).map(function (k) { return { name: salesMap[k].name, amount: round2_(salesMap[k].amount) }; })
    .sort(function (a, b) { return b.amount - a.amount; });
  var doctorTotal = round2_(doctorShares.reduce(function (s, d) { return s + d.amount; }, 0));
  var salesTotal = round2_(salesShares.reduce(function (s, d) { return s + d.amount; }, 0));
  var promoItems = Object.keys(promoMap).map(function (k) { return { name: promoMap[k].name, qty: promoMap[k].qty, amount: round2_(promoMap[k].amount) }; })
    .sort(function (a, b) { return b.amount - a.amount; });

  return {
    date: dateStr, patientCount: records.length,
    totalCollected: round2_(totalCollected), cashAmount: round2_(cashAmount), transferAmount: round2_(transferAmount), cardAmount: round2_(cardAmount),
    canulaTotal: round2_(canulaTotal), otherAmountTotal: round2_(otherAmountTotal), clinicNet: round2_(clinicNet),
    doctorShares: doctorShares, doctorTotal: doctorTotal, hasToppedDoctor: doctorShares.some(function (d) { return d.topped; }),
    salesShares: salesShares, salesTotal: salesTotal, otherItems: otherItems,
    promoAmountTotal: round2_(promoAmountTotal), medicineAmountTotal: round2_(medicineAmountTotal), medicineItems: medicineItems,
    // Round 18 item 1: itemized promo breakdown (name + occurrence count +
    // summed amount) — promoAmountTotal above is kept unchanged for backward
    // compat (it already equals the sum of these).
    promoItems: promoItems,
    supplierPayTotal: round2_(medicineAmountTotal + otherAmountTotal)
  };
}

function getDailySummaryDetail(token, dateStr) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    requireDateStr_(dateStr, 'วันที่');
    return { ok: true, data: computeDailySummaryDetail_(dateStr) };
  });
}

function getRecord(token, id) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.RECORDS));
    var r = rows.filter(function (x) { return x.RID === id; })[0];
    if (!r) throw ValidationError_('ไม่พบข้อมูลการรักษา');
    var out = mapRecordOut_(r);
    // Nickname isn't denormalized onto Records (only Name/Phone are) — look it
    // up from Patients for display in the record modal/panel ("ชื่อเล่น").
    var patient = getRows_(getSheet_(CONFIG.SHEETS.PATIENTS)).filter(function (p) { return p.ID === r.PatientID; })[0];
    out.patientNickname = patient ? (patient.Nickname || '') : '';
    out.hn = patient ? (patient.HN || '') : '';
    return { ok: true, data: out };
  });
}

/**
 * Validates+sums a repeatable line-item group's `amount` fields (round-13
 * รายการโปร/ยา/รายการอื่นๆ). Returns { items, total } where `items` is the
 * sanitized array actually persisted (only {..., amount} survive, coerced to
 * numbers) and `total` is their round2_'d sum. `useFlag` false (checkbox off)
 * always yields an empty group regardless of what the client sent, so a
 * stale/leftover draft never sneaks money in while its section is collapsed.
 */
function sumLineItems_(items, useFlag, fieldLabel) {
  if (!useFlag || !Array.isArray(items)) return { items: [], total: 0 };
  var total = 0;
  var out = items.map(function (it) {
    var amt = requireNumber_(it && it.amount || 0, fieldLabel, { min: 0 });
    total += amt;
    return Object.assign({}, it, { amount: amt });
  });
  return { items: out, total: round2_(total) };
}

/** A MedicineJSON line of รายการซื้อยาเพิ่มหน้าคลีนิค (คิดค่ายา): flagged charged, or (rows from before the flag) carrying an amount. */
function isChargedMedLine_(l) { return !!l && (l.charged === true || Number(l.amount) > 0); }

/** MedicineJSON lines -> {uncharged, charged}, the two groups of the record form (ไม่คิดค่ายา / คิดค่ายา). */
function splitMedicineLines_(r) {
  var all = parseLineItems_(r.MedicineJSON), out = { uncharged: [], charged: [] };
  all.forEach(function (l) { (isChargedMedLine_(l) ? out.charged : out.uncharged).push(l); });
  return out;
}

/**
 * รายการซื้อยาเพิ่มหน้าคลีนิค lines -> {items, total}; see the MedicineJSON note above. Both groups of the form come
 * through here and are stored together: (ไม่คิดค่ายา) lines — record.useMedicine / medicineItems — are taken out of Stock and
 * NOT charged (unitPrice/amount 0); (คิดค่ายา) lines — record.useChargedMed / chargedMedItems — are taken out of Stock too and
 * charged at qtyDispensed × unitPrice (flagged charged:true). Each keeps a unitCost snapshot (ราคาทุน, for รายงานรายเซลล์ —
 * never sent to the client, see mapRecordOut_). A line saved before the dispense table existed ({name, amount}) keeps what it
 * had if charged and is 0 otherwise. ctx: {stockById, oldLines}.
 */
function medicineLines_(record, ctx) {
  var out = { items: [], total: 0 };
  [
    { use: record.useMedicine, items: record.medicineItems, charged: false, label: 'ซื้อยาเพิ่ม ไม่คิดค่ายา' },
    { use: record.useChargedMed, items: record.chargedMedItems, charged: true, label: 'ซื้อยาเพิ่ม คิดค่ายา' }
  ].forEach(function (g) {
    if (!g.use || !Array.isArray(g.items)) return;
    g.items.forEach(function (it, i) {
      if (!it || (!String(it.name || '').trim() && !it.itemId)) return;
      var line = ' (' + g.label + ' บรรทัดที่ ' + (i + 1) + ')';
      if (!('qtyDispensed' in it)) { // pre-dispense-table line: name + amount only
        var legacy = g.charged ? requireNumber_(it.amount || 0, 'จำนวนเงิน' + line, { min: 0 }) : 0;
        out.items.push(g.charged ? { name: it.name || '', amount: legacy, charged: true } : { name: it.name || '', amount: 0 });
        out.total += legacy;
        return;
      }
      if (!it.itemId || !ctx.stockById[it.itemId]) throw ValidationError_('กรุณาเลือกยาจากรายการสต๊อกยา' + line);
      var old = (ctx.oldLines || []).filter(function (l) { return l.itemId === it.itemId && l.unitCost != null; })[0];
      var o = {
        itemId: it.itemId, name: String(it.name || '').trim(),
        qtyDispensed: requireNumber_(it.qtyDispensed || 0, 'จำนวนที่เบิก' + line, { min: 0 }),
        unitCost: old ? snapUnitCost_(old.unitCost, ctx.stockById[it.itemId]) : stockUnitCost_(ctx.stockById[it.itemId])
      };
      depositSplit_(o, it, line);
      if (g.charged) {
        // qtyDispensed is in the stock's smallest unit; unitPrice is per pack when the line has one (1 กล่อง = 5 ขวด -> 5 ขวด = 1 กล่อง).
        var pk = linePack_(it, ctx.stockById[it.itemId]);
        o.charged = true;
        // ราคาขายต่อหน่วย is typed by hand (not taken from Stock), so a line without one is refused: it would charge nothing.
        if (it.unitPrice === '' || it.unitPrice == null || !(Number(it.unitPrice) > 0)) throw ValidationError_('กรุณากรอกราคาขายต่อหน่วย' + line);
        o.unitPrice = requireNumber_(it.unitPrice, 'ราคาขายต่อหน่วย' + line, { min: 0 });
        if (pk.size > 1) {
          o.packSize = pk.size; o.packUnit = pk.unit;
          o.smallPrice = optionalNumber_(it.smallPrice, 'ราคาต่อหน่วยย่อย' + line); // '' = pro rata
        }
        o.amount = packAmount_(o.qtyDispensed, pk.size, o.unitPrice, o.smallPrice);
      } else {
        o.unitPrice = 0;
        o.amount = 0;
      }
      out.items.push(o);
      out.total += o.amount;
    });
  });
  out.total = round2_(out.total);
  return out;
}

/**
 * รายการจ่ายยาทาน lines -> {items, total}: each is picked from the รายการยาทาน stock (itemId; name and unit come from the stock,
 * not the client), qty × ราคา/หน่วย is charged and qty leaves Stock (see recordStockEffects_). ctx: {stockById}.
 */
function oralMedLines_(record, ctx) {
  var out = { items: [], total: 0 };
  if (!record.useOralMed || !Array.isArray(record.oralMedItems)) return out;
  record.oralMedItems.forEach(function (it, i) {
    if (!it || (!String(it.name || '').trim() && !it.itemId)) return;
    var line = ' (จ่ายยาทาน บรรทัดที่ ' + (i + 1) + ')';
    var item = it.itemId ? ctx.stockById[it.itemId] : null;
    if (!item || stockTypeOf_(item) !== 'oral') throw ValidationError_('กรุณาเลือกยาจากรายการยาทาน' + line);
    var qty = requireNumber_(it.qty || 0, 'จำนวน' + line, { min: 0 });
    if (!qty) throw ValidationError_('จำนวนต้องมากกว่า 0' + line);
    var unitPrice = requireNumber_(it.unitPrice || 0, 'ราคา/หน่วย' + line, { min: 0 });
    var pk = linePack_(it, item); // qty is in the smallest unit, unitPrice per pack (see medicineLines_)
    var o = { itemId: item.ItemID, name: item.Name, qty: qty, unit: item.Unit || '', unitPrice: unitPrice };
    if (pk.size > 1) {
      o.packSize = pk.size; o.packUnit = pk.unit;
      o.smallPrice = optionalNumber_(it.smallPrice, 'ราคาต่อหน่วยย่อย' + line);
    }
    o.amount = packAmount_(qty, pk.size, unitPrice, o.smallPrice);
    out.items.push(o);
    out.total += o.amount;
  });
  out.total = round2_(out.total);
  return out;
}

/**
 * รายการ Canula (เข็มทู่) lines {name, qty, unitPrice, amount, doctorId} -> {items, total}. A line with a ราคา/หน่วย is charged
 * qty × unitPrice (the client's amount is ignored); an older line without one keeps its amount. A client without the lines
 * sends only canulaAmount (one line). doctorId is filled in by saveRecord (Canula is paid out like a หัตถการ).
 */
function canulaLines_(record) {
  if (!record.useCanula) return { items: [], total: 0 };
  var src = Array.isArray(record.canulaItems) ? record.canulaItems.filter(function (it) { return it && (String(it.name || '').trim() || Number(it.amount) > 0); }) : null;
  if (!src) src = Number(record.canulaAmount) > 0 ? [{ name: '', qty: 1, amount: record.canulaAmount }] : [];
  var total = 0;
  var items = src.map(function (it, i) {
    var line = ' (Canula บรรทัดที่ ' + (i + 1) + ')';
    var qty = requireNumber_(it.qty == null || it.qty === '' ? 1 : it.qty, 'จำนวนที่ใช้' + line, { min: 0 });
    var hasPrice = it.unitPrice != null && it.unitPrice !== '';
    var unitPrice = hasPrice ? requireNumber_(it.unitPrice, 'ราคา/หน่วย' + line, { min: 0 }) : null;
    var amount = hasPrice ? round2_(qty * unitPrice) : requireNumber_(it.amount || 0, 'จำนวนเงิน' + line, { min: 0 });
    total += amount;
    var out = { name: String(it.name || '').trim(), qty: qty, amount: amount, doctorId: String(it.doctorId || '') };
    if (hasPrice) out.unitPrice = unitPrice;
    return out;
  });
  return { items: items, total: round2_(total) };
}

/**
 * รายการยาจากใบเบิก -> the WithdrawJSON lines. Each names a จัดยา-เบิกยา line
 * (withdrawId) that must be this patient's and not taken in by another
 * record; its item and qtyDispensed come from that row (it already left
 * Stock). Not charged — only the used / ยาฝาก split is the client's.
 * ctx: {rid, patientId, wdById}.
 */
function withdrawLines_(record, ctx) {
  var seen = {};
  if (record.useWithdraw === false) return []; // unticked: the lines go back to waiting
  return (Array.isArray(record.withdrawItems) ? record.withdrawItems : []).filter(function (it) { return it && it.withdrawId; }).map(function (it, i) {
    var line = ' (ยาจากใบเบิก บรรทัดที่ ' + (i + 1) + ')';
    var wd = ctx.wdById[it.withdrawId];
    if (!wd || wd.PatientID !== ctx.patientId) throw ValidationError_('ไม่พบรายการเบิกยาของคนไข้รายนี้ (อาจถูกลบไปแล้ว)' + line);
    if (wd.RecordID && wd.RecordID !== ctx.rid) throw ValidationError_('รายการเบิกยา ' + wd.ItemName + ' ถูกบันทึกในการรักษา ' + wd.RecordID + ' แล้ว' + line);
    if (seen[it.withdrawId]) throw ValidationError_('รายการเบิกยา ' + wd.ItemName + ' ซ้ำ' + line);
    seen[it.withdrawId] = true;
    var o = { withdrawId: wd.WithdrawID, itemId: wd.ItemID, name: wd.ItemName, qtyDispensed: Number(wd.Qty) || 0 };
    return depositSplit_(o, it, line);
  });
}

/** Sets qtyUsed / qtyDeposit (= dispensed − used, becomes a ยาฝาก lot) / its expiry on line o from client line it. */
function depositSplit_(o, it, line) {
  var qu = requireNumber_(it.qtyUsed || 0, 'จำนวนที่ใช้' + line, { min: 0 });
  if (qu > o.qtyDispensed) throw ValidationError_('จำนวนที่ใช้มากกว่าจำนวนที่เบิก' + line);
  o.qtyUsed = qu;
  o.qtyDeposit = round2_(o.qtyDispensed - qu);
  o.expiry = o.qtyDeposit > 0 && it.expiry ? String(it.expiry) : '';
  if (o.expiry) requireDateStr_(o.expiry, 'วันหมดอายุยาฝาก' + line);
  return o;
}

/** Uncharged quantity lines (ถือยาเข้า / ใช้ยาฝาก / Messenger): blank names dropped, qty validated, only `fields` kept. */
function qtyLines_(items, use, label, fields, requireItem) {
  if (!use || !Array.isArray(items)) return [];
  return items.filter(function (it) { return it && (String(it.name || '').trim() || it.itemId); }).map(function (it, i) {
    var line = ' (' + label + ' บรรทัดที่ ' + (i + 1) + ')';
    if (requireItem && !it.itemId) throw ValidationError_('กรุณาเลือกรายการ' + line);
    var o = { name: String(it.name || '').trim(), qty: requireNumber_(it.qty || 0, 'จำนวน' + line, { min: 0 }) };
    fields.forEach(function (f) { o[f] = it[f] || ''; });
    return o;
  });
}

/**
 * What a saved Records row takes out of Stock: {itemId: qty}. Its ยาจากใบเบิก
 * (WithdrawJSON) took nothing — the withdrawal already did. Rows without StockApplied=TRUE (saved before this existed)
 * take nothing.
 */
function recordStockEffects_(r) {
  var eff = {};
  if (!isTrue_(r.StockApplied)) return eff;
  var add = function (key, n) { if (key && n) eff[key] = round2_((eff[key] || 0) + n); };
  if (isTrue_(r.UseSupplies)) {
    parseLineItems_(r.SuppliesJSON).forEach(function (l) { add(l.itemId, Number(l.qty) || 0); });
  }
  if (isTrue_(r.UseMedicine)) {
    parseLineItems_(r.MedicineJSON).forEach(function (l) { add(l.itemId, Number(l.qtyDispensed) || 0); });
  }
  if (isTrue_(r.UseOralMed)) {
    parseLineItems_(r.OralMedJSON).forEach(function (l) { add(l.itemId, Number(l.qty) || 0); });
  }
  return eff;
}

/**
 * Moves Stock by (newEff - oldEff) — so a new record applies its lines, an
 * edit applies only what changed, and a delete (newEff empty) puts
 * everything back. Stock may go negative; only a missing item throws (before
 * anything is written). Moves are StockLog rows of kind `logKind` (default
 * 'record'; จัดยา-เบิกยา passes 'withdraw') dated today — not the record's
 * date, so they are always the item's latest entry and Stock.Qty follows
 * them. Must run inside the caller's script lock.
 */
function applyStockEffects_(session, oldEff, newEff, label, logKind) {
  var stockDelta = {}; // + = more taken out of stock
  Object.keys(oldEff).concat(Object.keys(newEff)).forEach(function (k) { var d = round2_((newEff[k] || 0) - (oldEff[k] || 0)); if (d) stockDelta[k] = d; });
  if (!Object.keys(stockDelta).length) return [];
  var stockById = {};
  getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (r) { stockById[r.ItemID] = r; });
  Object.keys(stockDelta).forEach(function (id) {
    if (!stockById[id] && stockDelta[id] > 0) throw ValidationError_('ไม่พบรายการในสต๊อก (อาจถูกลบไปแล้ว)');
  });
  var logSheet = getSheet_(CONFIG.SHEETS.STOCK_LOG);
  var movedIds = Object.keys(stockDelta).filter(function (id) { return stockById[id]; });
  var moves = []; // returned: what changed (one stockMove_ per item)
  movedIds.forEach(function (id) {
    var item = stockById[id], d = stockDelta[id], cur = Number(item.Qty) || 0;
    var left = round2_(cur - d);
    moves.push(stockMove_(item, cur, left));
    appendRow_(logSheet, CONFIG.HEADERS.StockLog,
      stockLogRow_(session, 'SL' + nextSeq_('STOCKLOG', 5), todayStr_(), item, logKind || 'record', d < 0 ? -d : 0, d > 0 ? d : 0, left, label));
    // The log row just written IS the latest balance, so set Stock.Qty from it (resyncStockQtyFromLog_ would read the
    // whole, ever-growing StockLog again for every item).
    updateRowByIndex_(getSheet_(CONFIG.SHEETS.STOCK), CONFIG.HEADERS.Stock, item._row, Object.assign({}, item, { Qty: left, UpdatedAt: nowStr_() }));
    stockById[id] = Object.assign({}, item, { Qty: left });
  });
  if (movedIds.length) invalidateStockLiteCache_();
  return moves;
}

/* ---------------------------------------------------------------------
   ยาฝาก lots (MedDeposits). A record's deposit side is:
     deposits: {'itemId|expiry': qty} — its รายการยา lines' จำนวนฝาก, kept
       as lots with RecordID = the record (see recordDepositSide_);
     uses: its รายการใช้ยาฝาก lines {itemId, name, qty, lots:[{depositId,
       qty}]} — `lots` says which lots each line was taken from, so an edit
       or delete can put it back exactly (older lines have none and go back
       to the patient's lot of that item without a record).
   --------------------------------------------------------------------- */
function recordDepositSide_(r) {
  var side = { deposits: {}, uses: [] };
  if (!isTrue_(r.StockApplied)) return side;
  (isTrue_(r.UseMedicine) ? parseLineItems_(r.MedicineJSON) : []).concat(parseLineItems_(r.WithdrawJSON)).forEach(function (l) {
    var q = Number(l.qtyDeposit) || 0;
    if (l.itemId && q > 0) { var k = l.itemId + '|' + (l.expiry || ''); side.deposits[k] = round2_((side.deposits[k] || 0) + q); }
  });
  if (isTrue_(r.UseDepositUse)) side.uses = parseLineItems_(r.DepositUseJSON).filter(function (l) { return l.itemId; });
  return side;
}

/** A lot is expired once its ExpiryDate is before today; blank never expires. */
function depositExpired_(lot) {
  var e = dateStr_(lot.ExpiryDate);
  return !!e && e < todayStr_();
}

/**
 * Works out every MedDeposits change for moving one record's deposit side
 * from `oldSide` to `newSide`, in memory only — throws (nothing written yet)
 * if a lot would go below zero or the patient lacks enough unexpired ยาฝาก.
 * Order: put back what the old version used, adjust the lots it deposited,
 * then take the new uses from the earliest-expiring unexpired lots (blank
 * expiry last). Returns {uses, commit}: `uses` are newSide.uses with their
 * `lots` filled in (store them on the record); commit() writes the rows.
 * ctx: {rid, date, patientId, patientName}. Must run inside the script lock.
 */
function planDeposits_(session, ctx, oldSide, newSide) {
  var sheet = getSheet_(CONFIG.SHEETS.MED_DEPOSITS);
  var lots = getRows_(sheet).filter(function (r) { return r.PatientID === ctx.patientId; });
  var byId = {}, changed = {}, added = [];
  lots.forEach(function (l) { byId[l.DepositID] = l; });
  var itemNames = null;
  var itemName = function (itemId) {
    if (!itemNames) { itemNames = {}; getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (s) { itemNames[s.ItemID] = s.Name; }); }
    return itemNames[itemId] || '';
  };
  var newLot = function (itemId, expiry, recordId, qty) {
    var l = {
      DepositID: 'DP' + nextSeq_('DEPOSIT', 5), Date: ctx.date || todayStr_(), PatientID: ctx.patientId, PatientName: ctx.patientName || '',
      ItemName: itemName(itemId), QtyRemaining: 0, CreatedBy: session.username, ItemID: itemId, UpdatedAt: nowStr_(),
      ExpiryDate: expiry || '', RecordID: recordId || '', QtyDeposited: 0
    };
    lots.push(l); byId[l.DepositID] = l; added.push(l);
    return l;
  };
  var move = function (l, qty) { l.QtyRemaining = round2_((Number(l.QtyRemaining) || 0) + qty); changed[l.DepositID] = l; };
  // The patient's lot of an item that isn't tied to a record (the pre-lot balance rows).
  var looseLot = function (itemId) {
    return lots.filter(function (l) { return l.ItemID === itemId && !l.RecordID; })[0] ||
      lots.filter(function (l) { return l.ItemID === itemId; })[0] || newLot(itemId, '', '', 0);
  };

  // 1. Put back what the old version used.
  oldSide.uses.forEach(function (u) {
    if (Array.isArray(u.lots) && u.lots.length) {
      u.lots.forEach(function (p) { move(byId[p.depositId] || looseLot(u.itemId), Number(p.qty) || 0); });
    } else {
      move(looseLot(u.itemId), Number(u.qty) || 0);
    }
  });

  // 2. Lots this record deposited: change each by (new - old).
  Object.keys(oldSide.deposits).concat(Object.keys(newSide.deposits)).forEach(function (k, i, all) {
    if (all.indexOf(k) !== i) return;
    var d = round2_((newSide.deposits[k] || 0) - (oldSide.deposits[k] || 0));
    if (!d) return;
    var parts = k.split('|'), itemId = parts[0], expiry = parts[1];
    var lot = lots.filter(function (l) { return l.RecordID === ctx.rid && l.ItemID === itemId && dateStr_(l.ExpiryDate) === expiry; })[0];
    if (!lot && oldSide.deposits[k]) lot = looseLot(itemId); // deposited before lots existed
    if (!lot) lot = newLot(itemId, expiry, ctx.rid, 0);
    move(lot, d);
    if (lot.RecordID === ctx.rid) lot.QtyDeposited = round2_((Number(lot.QtyDeposited) || 0) + d);
    if (lot.QtyRemaining < 0) throw ValidationError_('ยาฝาก ' + (lot.ItemName || itemName(itemId)) + ' จากรายการนี้ถูกใช้ไปแล้ว ลดจำนวนฝากไม่ได้');
  });

  // 3. Take the new uses, earliest expiry first.
  var uses = newSide.uses.map(function (u) {
    var need = Number(u.qty) || 0, taken = [];
    var avail = lots.filter(function (l) { return l.ItemID === u.itemId && (Number(l.QtyRemaining) || 0) > 0 && !depositExpired_(l); })
      .sort(function (a, b) {
        var ea = dateStr_(a.ExpiryDate) || '9999', eb = dateStr_(b.ExpiryDate) || '9999';
        return ea.localeCompare(eb) || dateStr_(a.Date).localeCompare(dateStr_(b.Date));
      });
    avail.forEach(function (l) {
      if (need <= 0) return;
      var q = Math.min(need, Number(l.QtyRemaining) || 0);
      move(l, -q);
      taken.push({ depositId: l.DepositID, qty: round2_(q) });
      need = round2_(need - q);
    });
    if (need > 0) {
      var left = round2_((Number(u.qty) || 0) - need);
      throw ValidationError_('ยาฝาก ' + (u.name || itemName(u.itemId)) + ' ไม่พอ (คงเหลือที่ยังไม่หมดอายุ ' + left + ')');
    }
    return Object.assign({}, u, { lots: taken });
  });

  // Every touched lot must still be >= 0 (step 1/2 can only add, except a reduced deposit, checked above).
  Object.keys(changed).forEach(function (id) {
    if ((Number(changed[id].QtyRemaining) || 0) < 0) throw ValidationError_('ยาฝาก ' + changed[id].ItemName + ' ไม่พอ');
  });

  return {
    uses: uses,
    commit: function () {
      Object.keys(changed).forEach(function (id) {
        var l = changed[id];
        l.CreatedBy = session.username; l.UpdatedAt = nowStr_();
        if (added.indexOf(l) > -1) appendRow_(sheet, CONFIG.HEADERS.MedDeposits, l);
        else updateRowByIndex_(sheet, CONFIG.HEADERS.MedDeposits, l._row, l);
      });
    }
  };
}

function mapDepositOut_(r) {
  return {
    id: r.DepositID, itemId: r.ItemID, name: r.ItemName, qty: Number(r.QtyRemaining) || 0,
    qtyDeposited: numOrNull_(r.QtyDeposited), date: dateStr_(r.Date), expiry: dateStr_(r.ExpiryDate),
    expired: depositExpired_(r), recordId: r.RecordID || '', createdBy: r.CreatedBy
  };
}

/** ยาฝาก lots the patient still has (balance > 0) — record modal and patient panel. */
function patientDeposits_(patientId) {
  return getRows_(getSheet_(CONFIG.SHEETS.MED_DEPOSITS)).filter(function (r) { return r.PatientID === patientId && (Number(r.QtyRemaining) || 0) > 0; })
    .map(mapDepositOut_)
    .sort(function (a, b) { return (a.expiry || '9999').localeCompare(b.expiry || '9999') || a.date.localeCompare(b.date); });
}
function listPatientDeposits(token, patientId) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    return { ok: true, data: patientDeposits_(patientId) };
  });
}

/** เมนู "รายการยาฝาก": every lot still holding ยา (balance > 0), with the patient's HN and the item's unit; the page filters/pages it. */
function listDeposits(token) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var hnById = {}, unitById = {};
    getRows_(getSheet_(CONFIG.SHEETS.PATIENTS)).forEach(function (p) { hnById[p.ID] = p.HN || ''; });
    getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (s) { unitById[s.ItemID] = s.Unit || ''; });
    var rows = getRows_(getSheet_(CONFIG.SHEETS.MED_DEPOSITS)).filter(function (r) { return (Number(r.QtyRemaining) || 0) > 0; });
    var out = rows.map(function (r) {
      return Object.assign(mapDepositOut_(r), { patientId: r.PatientID, patientName: r.PatientName, hn: hnById[r.PatientID] || '', unit: unitById[r.ItemID] || '' });
    });
    out.sort(function (a, b) { return (a.expiry || '9999').localeCompare(b.expiry || '9999') || a.patientName.localeCompare(b.patientName, 'th'); });
    return { ok: true, data: out };
  });
}

/**
 * The movement of one ยาฝาก lot for the side panel: a summary and the lines
 * {date, label, recordId, delta, balance} — the deposit (+), each use by a
 * บันทึกการรักษา (−, from the lots its DepositUseJSON names) and, if the
 * balance was corrected by an admin, a ปรับยอด line for the difference.
 */
function getDepositMovements(token, id) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var lot = getRows_(getSheet_(CONFIG.SHEETS.MED_DEPOSITS)).filter(function (r) { return r.DepositID === id; })[0];
    if (!lot) throw ValidationError_('ไม่พบรายการยาฝาก');
    var patient = getRows_(getSheet_(CONFIG.SHEETS.PATIENTS)).filter(function (p) { return p.ID === lot.PatientID; })[0];
    var stockRow = getRows_(getSheet_(CONFIG.SHEETS.STOCK)).filter(function (s) { return s.ItemID === lot.ItemID; })[0];
    var moves = [], used = 0;
    getRows_(getSheet_(CONFIG.SHEETS.RECORDS)).forEach(function (r) {
      parseLineItems_(r.DepositUseJSON).forEach(function (u) {
        (u.lots || []).forEach(function (p) {
          var q = Number(p.qty) || 0;
          if (p.depositId === id && q) { used = round2_(used + q); moves.push({ date: dateStr_(r.Date), sort: '1' + String(r.CreatedAt), label: 'ใช้ยาฝาก', recordId: r.RID, delta: -q }); }
        });
      });
    });
    var remaining = Number(lot.QtyRemaining) || 0;
    var deposited = numOrNull_(lot.QtyDeposited);
    if (deposited == null) deposited = round2_(remaining + used); // lot from before QtyDeposited was kept
    moves.push({ date: dateStr_(lot.Date), sort: '0', label: 'ฝากยา', recordId: lot.RecordID || '', delta: deposited });
    var adjust = round2_(remaining - (deposited - used));
    if (adjust) moves.push({ date: dateStr_(lot.UpdatedAt) || dateStr_(lot.Date), sort: '2', label: 'ปรับยอดโดยผู้ดูแล', recordId: '', delta: adjust });
    moves.sort(function (a, b) { return a.date.localeCompare(b.date) || a.sort.localeCompare(b.sort); });
    var bal = 0;
    moves.forEach(function (m) { bal = round2_(bal + m.delta); m.balance = bal; delete m.sort; });
    var summary = Object.assign(mapDepositOut_(lot), {
      patientId: lot.PatientID, patientName: lot.PatientName, hn: patient ? (patient.HN || '') : '', unit: stockRow ? (stockRow.Unit || '') : '',
      deposited: deposited, used: used
    });
    return { ok: true, data: { lot: summary, movements: moves } };
  });
}

/**
 * Edits one ยาฝาก lot: {id, expiry, qty}. Anyone may set the วันหมดอายุ;
 * changing the จำนวนคงเหลือ (a correction after a count, or writing off an
 * expired lot by setting 0) is admin-only.
 */
function saveDeposit(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    payload = payload || {};
    if (payload.expiry) requireDateStr_(payload.expiry, 'วันหมดอายุ');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.MED_DEPOSITS);
      var row = getRows_(sheet).filter(function (r) { return r.DepositID === payload.id; })[0];
      if (!row) throw ValidationError_('ไม่พบรายการยาฝาก');
      var upd = { ExpiryDate: payload.expiry || '', UpdatedAt: nowStr_(), CreatedBy: session.username };
      var oldQty = Number(row.QtyRemaining) || 0, detail = 'expiry ' + (payload.expiry || '-');
      if (payload.qty !== undefined && payload.qty !== '' && Number(payload.qty) !== oldQty) {
        if (session.level !== 'admin') throw ValidationError_('การแก้ไขจำนวนยาฝากต้องใช้สิทธิ์ผู้ดูแลระบบ');
        upd.QtyRemaining = requireNumber_(payload.qty, 'จำนวนคงเหลือ', { min: 0 });
        detail += ' · qty ' + oldQty + ' -> ' + upd.QtyRemaining;
      }
      updateRowByIndex_(sheet, CONFIG.HEADERS.MedDeposits, row._row, Object.assign({}, row, upd));
      writeAudit_(session, 'UPDATE', 'MedDeposit', row.DepositID, row.PatientName + ' ' + row.ItemName + ' · ' + detail);
      return { ok: true };
    } finally {
      lock.releaseLock();
    }
  });
}

function saveRecord(token, record) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    // Round 14 item 1.1: หมวดหมู่การรักษา field removed from the modal UI —
    // no longer a required field. ServiceCategory column stays in the
    // schema (append-only discipline) and still stores whatever the client
    // sends (now always '' going forward); old records keep their value.
    // วิธีชำระเงิน/สถานะการชำระ are set afterwards by payRecord (ขั้นตอนชำระเงิน).
    // แพทย์ is chosen per หัตถการ/โปร line (one visit may pay several doctors).
    requireFields_(record, { date: 'วันที่', patientId: 'คนไข้' });
    requireDateStr_(record.date, 'วันที่');
    // "amount" here is จำนวนเงินหัตถการ — the base procedure price that
    // sales/doctor commission % are computed against: the sum of the
    // รายการหัตถการ lines (a client without them still sends a plain amount).
    // Canula/promo/medicine/other money are tracked separately (see header
    // schema comment) — amount, canula (like a หัตถการ) and promo (round 13) feed the
    // commissionable base.
    var procedureItems = (record.useProcedure && Array.isArray(record.procedureItems) ? record.procedureItems : [])
      .filter(function (it) { return it && (it.procId || String(it.name || '').trim()); });
    var amount = Array.isArray(record.procedureItems)
      ? round2_(procedureItems.reduce(function (s, it, i) { return s + requireNumber_(it.amount || 0, 'จำนวนเงินหัตถการ (บรรทัดที่ ' + (i + 1) + ')', { min: 0 }); }, 0))
      : requireNumber_(record.amount || 0, 'จำนวนเงินหัตถการ', { min: 0 });
    var canulaGroup = canulaLines_(record);
    var canulaAmount = canulaGroup.total;
    // รายการเวชภัณฑ์ที่ใช้ — quantity only (no money); blank-name lines dropped;
    // lines picked from stock (itemId) are deducted via applyStockEffects_.
    var supplies = (record.useSupplies && Array.isArray(record.supplies) ? record.supplies : [])
      .filter(function (it) { return it && String(it.name || '').trim(); })
      .map(function (it) {
        return {
          itemId: it.itemId || '', name: String(it.name).trim(),
          qty: requireNumber_(it.qty || 0, 'จำนวนเวชภัณฑ์', { min: 0 }), unit: it.unit || ''
        };
      });

    // Round 13 repeatable line-item groups — sums are ALWAYS recomputed
    // server-side from the line arrays (never trust a client-sent aggregate).
    // รายการยา (medicineLines_) needs the sheets, so it is built inside the lock.
    var ownMedItems = qtyLines_(record.ownMedItems, !!record.useOwnMed, 'ถือยาเข้า', [], false);
    var depositUseItems = qtyLines_(record.depositUseItems, !!record.useDepositUse, 'ใช้ยาฝาก', ['itemId'], true);
    var messengerItems = qtyLines_(record.messengerItems, !!record.useMessenger, 'Messenger/พัสดุ', ['note'], false);
    var otherGroup = sumLineItems_(record.otherItems, !!record.useOther, 'จำนวนเงินอื่นๆ');
    var otherAmount = otherGroup.total;

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    beginWriteScope_();
    try {
      var seen = seenSave_(CONFIG.CACHE.RECORD_KEY_PREFIX, record.clientKey);
      if (seen) return seen;
      var sheet = getSheet_(CONFIG.SHEETS.RECORDS);
      var isNew = !record.id;
      var patientRows = getRows_(getSheet_(CONFIG.SHEETS.PATIENTS));
      var patient = patientRows.filter(function (p) { return p.ID === record.patientId; })[0];
      if (!patient) throw ValidationError_('ไม่พบข้อมูลคนไข้ที่เลือก');

      var doctorById = {};
      getRows_(getSheet_(CONFIG.SHEETS.DOCTORS)).forEach(function (d) { doctorById[d.DoctorID] = d; });
      // Every หัตถการ/โปร line names its doctor (legacy clients send one record-level doctorId).
      var lineDoctor = function (line, label) {
        var id = line.doctorId || record.doctorId;
        if (!id) throw ValidationError_('กรุณาเลือกแพทย์ (' + label + ')');
        if (!doctorById[id]) throw ValidationError_('ไม่พบข้อมูลแพทย์ที่เลือก (' + label + ')');
        return id;
      };
      var doctorEntries = [];

      var salesName = '', sales = null;
      if (record.salesId) {
        var salesRows = getRows_(getSheet_(CONFIG.SHEETS.SALES));
        sales = salesRows.filter(function (s) { return s.SalesID === record.salesId; })[0];
        salesName = sales ? sales.Name : '';
      }

      // รายการโปร — each line's price/name/% is re-resolved from the
      // Promotions sheet by promoId (not trusted from the client) so a
      // tampered or stale `doctorSharePct` in the browser can never change
      // the doctor's commission; only the line's `amount` (จำนวนเงินโปร,
      // pre-filled from the promo's price but editable) is taken as-is, same
      // trust level as the treatment amount itself.
      var promoAmount = 0, promoOut = [];
      if (record.usePromo && Array.isArray(record.promoItems) && record.promoItems.length) {
        var allPromos = getRows_(getSheet_(CONFIG.SHEETS.PROMOTIONS));
        record.promoItems.forEach(function (line, i) {
          var promo = allPromos.filter(function (p) { return p.PromoID === line.promoId; })[0];
          if (!promo) throw ValidationError_('ไม่พบโปรโมชันที่เลือก (อาจถูกลบไปแล้ว)');
          var lineAmount = requireNumber_(line.amount || 0, 'จำนวนเงินโปร', { min: 0 });
          var doctorPct = Number(promo.DoctorSharePct) || 0;
          var doctorId = lineDoctor(line, 'โปร บรรทัดที่ ' + (i + 1));
          promoAmount += lineAmount;
          doctorEntries.push({ doctorId: doctorId, extra: lineAmount * doctorPct / 100 });
          promoOut.push({ promoId: promo.PromoID, name: promo.Name, price: Number(promo.Price) || 0, doctorSharePct: doctorPct, amount: lineAmount, doctorId: doctorId });
        });
      }
      promoAmount = round2_(promoAmount);

      if (!isNew) {
        var existingRows = getRows_(sheet);
        var existing = existingRows.filter(function (r) { return r.RID === record.id; })[0];
        if (!existing) throw ValidationError_('ไม่พบข้อมูลการรักษาที่จะแก้ไข');
        // Editing a record keeps the sales % it was saved with; only picking a
        // different sales person takes that person's current rate.
        if (sales && existing.SalesID === sales.SalesID && existing.SalesCommissionPct !== '' && existing.SalesCommissionPct != null) {
          sales = Object.assign({}, sales, { CommissionRate: Number(existing.SalesCommissionPct) || 0 });
        }
      }
      var rid = isNew ? ('R' + nextSeq_('RECORD', 6)) : record.id;

      // รายการหัตถการ — name/price re-read from the Procedures sheet; only the
      // line's amount (pre-filled from the price, editable) is the client's.
      // A line whose procedure was since deleted keeps its saved name.
      var procById = {};
      getRows_(getSheet_(CONFIG.SHEETS.PROCEDURES)).forEach(function (p) { procById[p.ProcID] = p; });
      var procedureOut = procedureItems.map(function (it, i) {
        var p = procById[it.procId];
        if (!p && !String(it.name || '').trim()) throw ValidationError_('ไม่พบหัตถการที่เลือก (อาจถูกลบไปแล้ว)');
        var doctorId = lineDoctor(it, 'หัตถการ บรรทัดที่ ' + (i + 1));
        doctorEntries.push({ doctorId: doctorId, base: Number(it.amount) || 0 });
        return { procId: p ? p.ProcID : (it.procId || ''), name: p ? p.Name : String(it.name).trim(), price: p ? Number(p.Price) || 0 : Number(it.price) || 0, amount: Number(it.amount) || 0, doctorId: doctorId, detail: String(it.detail || '').trim().slice(0, 500) };
      });

      // Canula is paid out like a หัตถการ: each line names its doctor (a line without one takes the first
      // หัตถการ/โปร line's doctor, else the record's), and its amount is part of the sales/doctor commission base.
      var canulaFallbackDoctor = doctorEntries.length ? doctorEntries[0].doctorId : '';
      var canulaItemsOut = canulaGroup.items.map(function (c, i) {
        var o = Object.assign({}, c);
        var cd = c.doctorId || canulaFallbackDoctor || record.doctorId || '';
        if (!cd && !isNew) { o.doctorId = ''; return o; } // an older record that never had a doctor keeps saving; a new one must name one
        o.doctorId = lineDoctor({ doctorId: cd }, 'Canula บรรทัดที่ ' + (i + 1));
        doctorEntries.push({ doctorId: o.doctorId, base: Number(o.amount) || 0 });
        return o;
      });

      var wdSheet = getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS);
      var wdRows = getRows_(wdSheet), wdById = {}, stockById = {};
      wdRows.forEach(function (w) { wdById[w.WithdrawID] = w; });
      getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (s) { stockById[s.ItemID] = s; });
      var medicineGroup = medicineLines_(record, { stockById: stockById, oldLines: isNew ? [] : parseLineItems_(existing.MedicineJSON) });
      var withdrawItems = withdrawLines_(record, { rid: rid, patientId: patient.ID, wdById: wdById });
      var oralGroup = oralMedLines_(record, { stockById: stockById });

      var salesPct = sales ? (Number(sales.CommissionRate) || 0) : 0;
      var doctorShares = buildDoctorShares_(doctorEntries, doctorById);
      // สถานะการรักษา: a save keeps the record's step; "บันทึกการรักษา" (record.complete) moves it on to
      // รอชำระเงิน; a record made by hand (no จัดยา-เบิกยา first) starts at พบแพทย์. Paying makes it เสร็จสิ้น.
      var visitFields = isNew
        ? { VisitStatus: 'dispensed', QueueDate: '', QueueDoctor: '', QueuePay: '', VisitDoctorID: '', VisitDoctorName: '' }
        : { VisitStatus: visitStatusOf_(existing), QueueDate: existing.QueueDate || '', QueueDoctor: existing.QueueDoctor || '', QueuePay: existing.QueuePay || '', VisitDoctorID: existing.VisitDoctorID || '', VisitDoctorName: existing.VisitDoctorName || '' };

      var obj = {
        RID: rid,
        Date: record.date, PatientID: patient.ID, PatientName: patientFullName_(patient),
        Phone: patient.Phone, ServiceCategory: record.serviceCategory || '', Detail: record.detail || '',
        SalesID: record.salesId || '', SalesName: salesName,
        // Payment fields only change through payRecord.
        PaymentMethod: isNew ? '' : existing.PaymentMethod, SuppliesJSON: JSON.stringify(supplies),
        UseCanula: record.useCanula ? 'TRUE' : 'FALSE', CanulaAmount: record.useCanula ? canulaAmount : 0, CanulaJSON: JSON.stringify(canulaItemsOut),
        Amount: amount, Status: isNew ? 'unpaid' : (existing.Status || 'unpaid'), ReceiptNo: isNew ? '' : (existing.ReceiptNo || ''),
        Note: record.note || '', CreatedBy: isNew ? session.username : (existing.CreatedBy || session.username),
        CreatedAt: isNew ? nowStr_() : (existing.CreatedAt || nowStr_()), UpdatedAt: nowStr_(),
        OtherAmount: otherAmount,
        SalesCommissionPct: salesPct, SalesShare: round2_((amount + (record.useCanula ? canulaAmount : 0)) * salesPct / 100),
        VisitStatus: visitFields.VisitStatus, QueueDate: visitFields.QueueDate, QueueDoctor: visitFields.QueueDoctor, QueuePay: visitFields.QueuePay, VisitDoctorID: visitFields.VisitDoctorID, VisitDoctorName: visitFields.VisitDoctorName,
        UsePromo: record.usePromo ? 'TRUE' : 'FALSE', PromoJSON: JSON.stringify(promoOut), PromoAmount: promoAmount,
        UseMedicine: medicineGroup.items.length ? 'TRUE' : 'FALSE', MedicineJSON: JSON.stringify(medicineGroup.items), MedicineAmount: medicineGroup.total,
        UseOralMed: oralGroup.items.length ? 'TRUE' : 'FALSE', OralMedJSON: JSON.stringify(oralGroup.items), OralMedAmount: oralGroup.total,
        UseOther: record.useOther ? 'TRUE' : 'FALSE', OtherItemsJSON: JSON.stringify(otherGroup.items),
        SupplierPayAmount: round2_(medicineGroup.total + otherAmount),
        // Round 14 item 1.7 — OPD photo attachment (Drive fileId, uploaded
        // client-side via the shared resumable-chunk-upload flow before
        // save; see startResumableUpload's 'opd-photo' kind).
        OpdImageFileId: record.opdImageFileId || '',
        UseSupplies: supplies.length ? 'TRUE' : 'FALSE',
        UseOwnMed: ownMedItems.length ? 'TRUE' : 'FALSE', OwnMedJSON: JSON.stringify(ownMedItems),
        UseDepositUse: depositUseItems.length ? 'TRUE' : 'FALSE', DepositUseJSON: JSON.stringify(depositUseItems),
        UseMessenger: messengerItems.length ? 'TRUE' : 'FALSE', MessengerJSON: JSON.stringify(messengerItems),
        StockApplied: isNew ? 'TRUE' : (existing.StockApplied || ''),
        UseProcedure: procedureOut.length ? 'TRUE' : 'FALSE', ProcedureJSON: JSON.stringify(procedureOut),
        WithdrawJSON: JSON.stringify(withdrawItems)
      };
      applyDoctorShares_(obj, doctorShares); // DoctorID/DoctorName/shares/ClinicShare
      // Made by hand: the customer is already with the doctor of its first หัตถการ/โปร line (if any).
      var firstDoctor = doctorEntries.length ? doctorById[doctorEntries[0].doctorId] : null;
      var firstDoctorRef = firstDoctor ? { id: firstDoctor.DoctorID, name: firstDoctor.Name } : null;
      if (isNew) applyVisitStatus_(obj, 'with_doctor', record.date, false, firstDoctorRef || { id: '', name: '' });
      // สถานะหลังบันทึก = the form's dropdown (saveStatus); an older client's complete means รอชำระเงิน. A paid record stays เสร็จสิ้น.
      // พบแพทย์ without a doctor on the record takes the first หัตถการ/โปร line's doctor.
      var saveStatus = record.saveStatus ? String(record.saveStatus) : (record.complete ? 'waiting_payment' : '');
      if (saveStatus === 'with_doctor' && !obj.VisitDoctorID && !firstDoctorRef && visitStatusOf_(obj) !== 'with_doctor') throw ValidationError_('เลือก "พบแพทย์" ได้เมื่อมีรายการหัตถการ/โปรที่ระบุแพทย์ — หรือเปลี่ยนสถานะจากเมนูจัดการที่หน้าบันทึกการรักษา');
      if (saveStatus && visitStatusOf_(obj) !== 'completed') applyVisitStatus_(obj, saveStatus, todayStr_(), false, saveStatus === 'with_doctor' && !obj.VisitDoctorID ? firstDoctorRef : null);
      obj.VisitStatus = visitStatusOf_(obj);

      // ยาฝาก + Stock before the record itself: both throw before writing
      // anything if a deposit lot would go negative / an item is missing.
      // The planned uses carry the lots they came from (see planDeposits_).
      var label = 'บันทึกการรักษา ' + obj.RID + ' · ' + obj.PatientName;
      var depositPlan = planDeposits_(session, { rid: rid, date: record.date, patientId: patient.ID, patientName: obj.PatientName },
        isNew ? { deposits: {}, uses: [] } : recordDepositSide_(existing), recordDepositSide_(obj));
      if (isTrue_(obj.StockApplied)) obj.DepositUseJSON = JSON.stringify(depositPlan.uses);
      applyStockEffects_(session, isNew ? {} : recordStockEffects_(existing), recordStockEffects_(obj), label);
      depositPlan.commit();
      linkWithdrawals_(wdSheet, wdRows, rid, withdrawItems);

      if (isNew) {
        appendRow_(sheet, CONFIG.HEADERS.Records, obj);
      } else {
        // Round 19 item 4: `existing` (fetched once above via `existingRows`)
        // already carries `_row` — every getRows_() row is stamped with its
        // 1-based sheet row number — so reuse it directly instead of a
        // second full-sheet findRowIndexById_() read+linear-scan for the
        // exact same RID we already looked up a few lines earlier. At
        // 5000+ Records this alone removes one full-sheet read per edit.
        updateRowByIndex_(sheet, CONFIG.HEADERS.Records, existing._row, obj);
      }

      // Round 17 item 2: if this edit replaced or removed the OPD photo
      // (the new opdImageFileId differs from what was stored before), trash
      // the OLD Drive file now that the new value is safely written — "ถ้ามี
      // การแก้ไขรูปให้ลบรูปเดิมก่อน แล้วบันทึกรูปใหม่". Done AFTER the sheet
      // write (not before) so a Drive failure here never blocks the save
      // itself; wrapped defensively since the old file may already be gone
      // or inaccessible. Never trashes on a brand-new record (isNew || no
      // `existing`) since there's nothing old to clean up.
      if (!isNew && existing && existing.OpdImageFileId && existing.OpdImageFileId !== obj.OpdImageFileId) {
        try { DriveApp.getFileById(existing.OpdImageFileId).setTrashed(true); } catch (e) { /* already gone/inaccessible — nothing to clean up */ }
      }

      // Round 19 item 4: read the Records sheet ONCE now that the write
      // above is done, and hand that single snapshot to every
      // recomputeDoctorDayShares_ call — appendRow_/updateRowByIndex_ never
      // shift existing row indices (only a delete does), and each call
      // updates the rows it rewrites in the snapshot itself. Every doctor the
      // record pays now or paid before (on the old date too, if it moved)
      // gets their daily-minimum top-up re-derived.
      var postWriteRows = getRows_(sheet);
      recomputeRecordDoctors_(isNew ? null : existing, obj, postWriteRows);

      writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Record', obj.RID, obj.PatientName + ' ' + obj.Amount);
      bumpDashboardCacheVersion_(); // Round 19 item 4: treatment records feed dashboard totals
      // The snapshot carries whatever top-up was just written onto this record.
      var savedRow = postWriteRows.filter(function (r) { return r.RID === obj.RID; })[0];
      return keepSave_(CONFIG.CACHE.RECORD_KEY_PREFIX, record.clientKey, { ok: true, data: mapRecordOut_(savedRow || Object.assign({ _row: 0 }, obj)) });
    } finally {
      endWriteScope_();
      lock.releaseLock();
    }
  });
}

function deleteRecord(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.RECORDS);
      var rows = getRows_(sheet);
      var existing = rows.filter(function (r) { return r.RID === id; })[0];
      if (!existing) throw ValidationError_('ไม่พบข้อมูลการรักษา');
      // Put back whatever this record took out of Stock / moved in ยาฝาก
      // (throws, deleting nothing, if its deposited medicine was already used),
      // and its จัดยา-เบิกยา lines go back to waiting for a record.
      var depositPlan = planDeposits_(session, { rid: id, date: dateStr_(existing.Date), patientId: existing.PatientID, patientName: existing.PatientName },
        recordDepositSide_(existing), { deposits: {}, uses: [] });
      applyStockEffects_(session, recordStockEffects_(existing), {}, 'ลบบันทึกการรักษา ' + id + ' · ' + existing.PatientName);
      depositPlan.commit();
      var wdSheet = getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS);
      linkWithdrawals_(wdSheet, getRows_(wdSheet), id, []);
      deleteRowByIndex_(sheet, existing._row);
      // The deleted record's share of the daily minimum (if any) needs to
      // be re-distributed among whatever's left in each doctor's group.
      recomputeRecordDoctors_(existing, null);
      // Round 17 item 2 (natural extension of the same cleanup): deleting
      // the record entirely should also clean up its attached OPD photo in
      // Drive, same reasoning as the edit-time cleanup in saveRecord —
      // otherwise deleted records leave permanently orphaned files behind.
      if (existing.OpdImageFileId) {
        try { DriveApp.getFileById(existing.OpdImageFileId).setTrashed(true); } catch (e) { /* already gone/inaccessible */ }
      }
      writeAudit_(session, 'DELETE', 'Record', id, '');
      bumpDashboardCacheVersion_(); // Round 19 item 4: treatment records feed dashboard totals
      return { ok: true };
    } finally {
      lock.releaseLock();
    }
  });
}

/**
 * Issues (or re-issues) a printable receipt for a treatment record:
 * assigns a REC-YYYYMMDD-XXX number (once — reuses the existing number on
 * reprint), stores a short-lived one-time view ticket in CacheService, and
 * returns the receipt URL. Receipt.html's visual design was finalized in a
 * later round (the clinic supplied the exact layout/theme to use).
 */
/** The record's receipt number, assigning the next one the first time. */
function assignReceiptNo_(rid) {
  var sheet = getSheet_(CONFIG.SHEETS.RECORDS);
  var record = getRows_(sheet).filter(function (r) { return r.RID === rid; })[0];
  if (!record) throw ValidationError_('ไม่พบข้อมูลการรักษา');
  var receiptNo = record.ReceiptNo;
  if (!receiptNo) {
    receiptNo = generateReceiptNo_();
    updateRowByIndex_(sheet, CONFIG.HEADERS.Records, record._row, Object.assign({}, record, { ReceiptNo: receiptNo, UpdatedAt: nowStr_() }));
  }
  return receiptNo;
}

/**
 * The receipt as a complete HTML page (Receipt.html evaluated for this record)
 * for the in-app preview, which shows it in a frame with พิมพ์ / บันทึก PDF.
 * Assigns the receipt number on first use, like issueReceipt.
 */
function getReceiptHtml(token, rid) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    var receiptNo = assignReceiptNo_(rid);
    var tpl = HtmlService.createTemplateFromFile('Receipt');
    tpl.valid = true;
    tpl.data = buildReceiptData_(rid);
    writeAudit_(session, 'ISSUE_RECEIPT', 'Record', rid, receiptNo);
    return { ok: true, data: { receiptNo: receiptNo, html: tpl.evaluate().getContent() } };
  });
}

function issueReceipt(token, rid) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    var receiptNo = assignReceiptNo_(rid);

    var ticket = Utilities.getUuid();
    CacheService.getScriptCache().put(CONFIG.CACHE.RECEIPT_TICKET_PREFIX + ticket, JSON.stringify({ rid: rid }), CONFIG.CACHE.RECEIPT_TICKET_TTL);
    var url = ScriptApp.getService().getUrl() + '?page=receipt&ticket=' + ticket;
    writeAudit_(session, 'ISSUE_RECEIPT', 'Record', rid, receiptNo);
    return { ok: true, data: { receiptNo: receiptNo, url: url, ticket: ticket } };
  });
}

/**
 * ขั้นตอนชำระเงิน — the last step of a treatment record. payload:
 * {status: 'paid'|'unpaid'|'cancelled', paymentMethod, payments?: [{method, amount}] (2+ methods, adding up to the
 * bill)}. Only a payment marked paid changes the method. Moving into or out of
 * ยกเลิก changes the doctor's daily-minimum group, so that is recomputed.
 */
function payRecord(token, rid, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    payload = payload || {};
    var status = payload.status || 'paid';
    if (['paid', 'unpaid', 'cancelled'].indexOf(status) === -1) throw ValidationError_('สถานะการชำระเงินไม่ถูกต้อง');
    var split = (Array.isArray(payload.payments) ? payload.payments : []).filter(function (p) { return p && p.method; });
    if (status === 'paid' && split.length < 2) requireFields_(payload, { paymentMethod: 'วิธีชำระเงิน' });
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var seen = seenSave_(CONFIG.CACHE.PAY_KEY_PREFIX, payload.clientKey);
      if (seen) return seen;
      var sheet = getSheet_(CONFIG.SHEETS.RECORDS);
      var record = getRowById_(sheet, CONFIG.HEADERS.Records, rid);
      if (!record) throw ValidationError_('ไม่พบข้อมูลการรักษา');
      var oldStatus = record.Status || 'unpaid';
      var updated = Object.assign({}, record, { Status: status, UpdatedAt: nowStr_() });
      if (status === 'paid' && split.length > 1) {
        var collected = recordCollected_(record), seen = {};
        split = split.map(function (p, i) {
          var m = String(p.method);
          if (PAY_METHODS_.indexOf(m) === -1) throw ValidationError_('วิธีชำระเงินไม่ถูกต้อง: ' + m);
          if (seen[m]) throw ValidationError_('เลือกวิธีชำระเงินซ้ำ: ' + m);
          seen[m] = true;
          var label = 'ยอดชำระ' + m + ' (บรรทัดที่ ' + (i + 1) + ')', amt = round2_(requireNumber_(p.amount, label));
          if (!(amt > 0)) throw ValidationError_(label + ' ต้องมากกว่า 0');
          return { method: m, amount: amt };
        });
        var sum = round2_(split.reduce(function (s2, p) { return s2 + p.amount; }, 0));
        if (Math.round(sum * 100) !== Math.round(collected * 100)) throw ValidationError_('ยอดชำระรวม ' + moneyFmt_(sum) + ' บาท ไม่ตรงกับยอดที่ต้องชำระ ' + moneyFmt_(collected) + ' บาท');
        updated.PaymentJSON = JSON.stringify(split);
        updated.PaymentMethod = payLabel_(split);
      } else if (status === 'paid') {
        if (PAY_METHODS_.indexOf(String(payload.paymentMethod)) === -1) throw ValidationError_('วิธีชำระเงินไม่ถูกต้อง');
        updated.PaymentJSON = '';
        updated.PaymentMethod = String(payload.paymentMethod);
      }
      // Paid = เสร็จสิ้น; taking a payment back puts it at รอชำระเงิน again.
      if (status === 'paid') updated.VisitStatus = 'completed';
      else if (status === 'unpaid' && String(record.VisitStatus || '') === 'completed') updated.VisitStatus = 'waiting_payment';
      updateRowByIndex_(sheet, CONFIG.HEADERS.Records, record._row, updated);
      if ((oldStatus === 'cancelled') !== (status === 'cancelled')) recomputeRecordDoctors_(null, updated);
      writeAudit_(session, 'PAY', 'Record', rid, status + ' ' + (updated.PaymentMethod || ''));
      bumpDashboardCacheVersion_();
      return keepSave_(CONFIG.CACHE.PAY_KEY_PREFIX, payload.clientKey, { ok: true, data: mapRecordOut_(updated) });
    } finally {
      lock.releaseLock();
    }
  });
}

/** Builds the data object handed to Receipt.html for rendering / printing. */
function buildReceiptData_(rid) {
  var rows = getRows_(getSheet_(CONFIG.SHEETS.RECORDS));
  var r = rows.filter(function (x) { return x.RID === rid; })[0];
  if (!r) return null;
  var settingsRows = getRows_(getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS));
  var clinicInfo = {};
  settingsRows.forEach(function (row) { clinicInfo[row.Key] = row.Value; });
  // Inline the logo as base64 for the same reason as getPhotoUrl / getLoginImage
  // (Receipt.html is rendered server-side via doGet, so this is the one
  // spot that can fetch the blob before the page is ever sent to a browser).
  clinicInfo.logoUrl = '';
  if (clinicInfo.logoFileId) {
    try {
      var logoBlob = DriveApp.getFileById(clinicInfo.logoFileId).getBlob();
      clinicInfo.logoUrl = 'data:' + logoBlob.getContentType() + ';base64,' + Utilities.base64Encode(logoBlob.getBytes());
    } catch (e) { /* missing/inaccessible file — receipt still renders without a logo */ }
  }
  var supplies = parseSupplies_(r.SuppliesJSON);
  // Round 17 item 1: matches the canonical check used everywhere else in
  // this file (mapRecordOut_, recordTotalCollected_, computeDailySummaryDetail_,
  // buildRecordShares_'s save path, etc. — search UseCanula) — this was the
  // ONLY UseCanula check in the whole codebase that didn't also accept a raw
  // boolean `true` (only the string 'TRUE'). SpreadsheetApp can hand back a
  // real boolean for a cell depending on how it was written/formatted, so a
  // record with canula actually enabled could silently print with NO canula
  // line on the receipt while still showing correctly everywhere else in the
  // app (record panel, day panel, LINE push, dashboard) — very likely the
  // exact bug behind "เพิ่มยอด canula ด้วย".
  var useCanula = isTrue_(r.UseCanula);
  var canulaAmount = Number(r.CanulaAmount) || 0;
  var otherAmount = Number(r.OtherAmount) || 0;
  var amount = Number(r.Amount) || 0;
  var promoAmount = Number(r.PromoAmount) || 0;
  var medicineAmount = Number(r.MedicineAmount) || 0;
  var patient = getRows_(getSheet_(CONFIG.SHEETS.PATIENTS)).filter(function (p) { return p.ID === r.PatientID; })[0];
  return {
    receiptNo: r.ReceiptNo, date: dateStr_(r.Date), patientId: r.PatientID || '', hn: patient ? (patient.HN || '') : '', patientName: r.PatientName, phone: r.Phone,
    procedureItems: parseLineItems_(r.ProcedureJSON),
    serviceCategory: r.ServiceCategory, detail: r.Detail, doctorName: r.DoctorName, paymentMethod: r.PaymentMethod,
    note: r.Note || '',
    supplies: supplies, useCanula: useCanula, canulaAmount: canulaAmount, otherAmount: otherAmount,
    // Round 13 itemized groups — see Records.PromoJSON/MedicineJSON/
    // OtherItemsJSON schema comment. Printed as their own receipt lines
    // alongside the existing supplies/canula lines.
    promoItems: parseLineItems_(r.PromoJSON), promoAmount: promoAmount,
    medicineItems: splitMedicineLines_(r).charged.map(stripCost_), medicineAmount: medicineAmount, // only the charged ones print
    oralMedItems: parseLineItems_(r.OralMedJSON), oralMedAmount: Number(r.OralMedAmount) || 0,
    canulaItems: canulaItemsOf_(r),
    otherItems: parseLineItems_(r.OtherItemsJSON),
    // `amount` is จำนวนเงินหัตถการ (base procedure price, no longer includes
    // canula — see the revenue-split engine); `grandTotal` is what actually
    // gets printed as the amount due, matching totalCollected in mapRecordOut_.
    amount: amount, grandTotal: round2_(amount + promoAmount + (useCanula ? canulaAmount : 0) + medicineAmount + (Number(r.OralMedAmount) || 0) + otherAmount),
    clinic: clinicInfo
  };
}

/* ======================================================================
   บันทึกค่าใช้จ่ายคลีนิค — Expenses (tab: ค่าใช้จ่าย) + Orders/OrderLines (tab: จัดซื้อ)
   ====================================================================== */

/* ======================================================================
   จัดยา-เบิกยา — MedWithdrawals. Medicine taken out of clinic stock for a
   patient by a sales person (step 2 of the flow). Each line then waits for
   the patient's บันทึกการรักษา to charge it (RecordID). ราคาทุน is admin-only.
   ====================================================================== */

/** A JSON array of Drive file ids (รูปยาที่เบิก) -> a clean array. */
function parseIdList_(json) {
  try {
    var list = JSON.parse(json || '[]');
    return Array.isArray(list) ? cleanPhotoIds_(list) : [];
  } catch (e) { return []; }
}
/** Keeps well-formed, distinct Drive file ids only (at most 8). */
function cleanPhotoIds_(list) {
  var seen = {}, out = [];
  (Array.isArray(list) ? list : []).forEach(function (id) {
    id = String(id || '');
    if (/^[A-Za-z0-9_-]{10,}$/.test(id) && !seen[id] && out.length < 8) { seen[id] = true; out.push(id); }
  });
  return out;
}

/** `showCost` must only be true for admins. */
function mapWithdrawalOut_(w, showCost, stockById) {
  var out = {
    id: w.WithdrawID, date: dateStr_(w.Date), patientId: w.PatientID, patientName: w.PatientName, phone: w.Phone,
    salesId: w.SalesID, salesName: w.SalesName, itemId: w.ItemID, itemName: w.ItemName, qty: Number(w.Qty) || 0,
    recordId: w.RecordID || '', note: w.Note || '', createdBy: w.CreatedBy, photoIds: parseIdList_(w.PhotoFileIds)
  };
  if (showCost) {
    out.unitCost = snapUnitCost_(w.UnitCost, (stockById || {})[w.ItemID]);
    out.amount = out.unitCost === (Number(w.UnitCost) || 0) ? Number(w.Amount) || 0 : round2_(out.qty * out.unitCost);
  }
  return out;
}

/**
 * Points the withdrawals record `rid` took in (its WithdrawJSON lines) at it
 * (RecordID = rid); any that pointed at rid but no longer appear go back to
 * waiting (RecordID blank). Their ราคาขาย stays what was set at จัดยา-เบิกยา —
 * the record doesn't charge them. Must run inside the script lock.
 */
function linkWithdrawals_(sheet, rows, rid, withdrawItems) {
  var taken = {};
  (withdrawItems || []).forEach(function (l) { taken[l.withdrawId] = true; });
  rows.forEach(function (w) {
    var want = taken[w.WithdrawID] ? rid : (w.RecordID === rid ? '' : w.RecordID);
    if (want !== (w.RecordID || '')) updateRowByIndex_(sheet, CONFIG.HEADERS.MedWithdrawals, w._row, Object.assign({}, w, { RecordID: want }));
  });
}

/** The patient's จัดยา-เบิกยา lines no record has charged yet — the record modal pre-fills its รายการยา from these. */
function listPendingWithdrawals(token, patientId) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var stockById = {};
    getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (s) { stockById[s.ItemID] = s; });
    var rows = getRows_(getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS)).filter(function (w) { return w.PatientID === patientId && !w.RecordID; });
    rows.sort(function (a, b) { return String(a.CreatedAt).localeCompare(String(b.CreatedAt)); });
    return { ok: true, data: rows.map(function (w) { return mapWithdrawalOut_(w, false, stockById); }) };
  });
}

function listMedWithdrawals(token, opts) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    opts = opts || {};
    var filters = compactFilters_(opts.filters);
    var rows = getRows_(getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS));
    var hnById = patientHnById_();
    if (filters.q) {
      var q = String(filters.q).trim().toLowerCase(), qDigits = q.replace(/[^\d]/g, '');
      rows = rows.filter(function (r) {
        return String(r.PatientName).toLowerCase().indexOf(q) > -1 || (qDigits && String(r.Phone).replace(/[^\d]/g, '').indexOf(qDigits) > -1) ||
          String(hnById[r.PatientID] || '').toLowerCase().indexOf(q) > -1;
      });
    }
    if (filters.salesId) rows = rows.filter(function (r) { return r.SalesID === filters.salesId; });
    var showCost = session.level === 'admin';
    var stockById = {};
    getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (s) { stockById[s.ItemID] = s; });
    // One entry per save (BatchID; rows from before it share date + patient +
    // sales): the list shows the patient/sales/status once with a row per ยา,
    // and pages by these groups so a save never splits across pages.
    var groups = {}, order = [];
    var recStatus = {};
    getColumnRows_(getSheet_(CONFIG.SHEETS.RECORDS), ['Status', 'VisitStatus']).forEach(function (rr) { recStatus[rr.RID] = visitStatusOf_(rr); });
    rows.sort(function (a, b) { return String(a.CreatedAt).localeCompare(String(b.CreatedAt)) || String(a.WithdrawID).localeCompare(String(b.WithdrawID)); });
    rows.forEach(function (r) {
      var key = r.BatchID || (dateStr_(r.Date) + '|' + r.PatientID + '|' + r.SalesID);
      var g = groups[key];
      if (!g) {
        g = groups[key] = { id: key, date: dateStr_(r.Date), patientId: r.PatientID, hn: hnById[r.PatientID] || '', patientName: r.PatientName, phone: r.Phone, salesId: r.SalesID, salesName: r.SalesName, note: r.Note || '', createdAt: String(r.CreatedAt), lines: [] };
        order.push(g);
      }
      var out = mapWithdrawalOut_(r, showCost, stockById);
      out.recordStatus = recStatus[r.RecordID] || 'dispensed'; // same words as the record's สถานะการรักษา; no record yet = จัดยาแล้ว
      g.lines.push(out);
      g.createdAt = String(r.CreatedAt);
      if (!g.note && r.Note) g.note = r.Note;
      if (!g.photoIds && out.photoIds.length) g.photoIds = out.photoIds; // รูปยาที่เบิก, kept on every line of the save
    });
    order.forEach(function (g) { g.photoIds = g.photoIds || []; });
    // สถานะ (filter): the step of the group's record(s) — the earliest one if its lines sit on different records.
    order.forEach(function (g) {
      g.visitStatus = g.lines.reduce(function (min, l) { return VISIT_FLOW_.indexOf(l.recordStatus) < VISIT_FLOW_.indexOf(min) ? l.recordStatus : min; }, 'completed');
    });
    if (filters.visitStatus) order = order.filter(function (g) { return g.visitStatus === filters.visitStatus; });
    order.sort(function (a, b) { return b.date.localeCompare(a.date) || b.createdAt.localeCompare(a.createdAt); });
    return { ok: true, data: paginate_(order, opts.page, opts.pageSize) };
  });
}

/**
 * Moves a treatment record to another step: to = 'dispensed' | 'waiting_doctor' | 'with_doctor' | 'waiting_payment'.
 * Arriving (รอพบแพทย์) takes today's next queue number, and a record dispensed on an earlier day takes today as its
 * treatment date; พบแพทย์ needs the doctor (doctorId) the customer goes in to see.
 */
function setVisitStatus(token, rid, to, doctorId) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.RECORDS);
      var row = getRowById_(sheet, CONFIG.HEADERS.Records, rid);
      if (!row) throw ValidationError_('ไม่พบข้อมูลการรักษา');
      var obj = Object.assign({}, row);
      var doctor = null;
      if (doctorId) {
        var d = getRows_(getSheet_(CONFIG.SHEETS.DOCTORS)).filter(function (x) { return x.DoctorID === doctorId; })[0];
        if (!d) throw ValidationError_('ไม่พบข้อมูลแพทย์ที่เลือก');
        doctor = { id: d.DoctorID, name: d.Name };
      }
      applyVisitStatus_(obj, to, todayStr_(), true, doctor);
      obj.UpdatedAt = nowStr_();
      updateRowByIndex_(sheet, CONFIG.HEADERS.Records, row._row, obj);
      if (dateStr_(row.Date) !== dateStr_(obj.Date)) recomputeRecordDoctors_(row, obj);
      writeAudit_(session, 'STATUS', 'Record', rid, visitStatusOf_(row) + ' → ' + to);
      bumpDashboardCacheVersion_();
      return { ok: true, data: mapRecordOut_(obj) };
    } finally {
      lock.releaseLock();
    }
  });
}

/**
 * The customers waiting to pay right now ({id, queue, patientName}) — polled by every open screen so the board's menu can
 * flag a customer who has just moved from พบแพทย์ to รอชำระเงิน.
 */
function getQueueAlerts(token) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var list = [];
    getColumnRows_(getSheet_(CONFIG.SHEETS.RECORDS), ['Status', 'VisitStatus', 'QueueDoctor', 'PatientName']).forEach(function (r) {
      if (r.Status === 'cancelled' || visitStatusOf_(r) !== 'waiting_payment') return;
      list.push({ id: r.RID, queue: Number(r.QueueDoctor) || null, patientName: r.PatientName });
    });
    return { ok: true, data: { waitingPayment: list } };
  });
}

/**
 * The "ระหว่างดำเนินการ" board for one day (default today): five columns by สถานะการรักษา with counts.
 * จัดยาแล้ว lists everything still waiting for its customer (any date — dispensing is often the day before);
 * the other columns hold that day's queue (รอพบแพทย์ / พบแพทย์ / รอชำระเงิน carried over from earlier days show on today's board, flagged).
 */
function getQueueBoard(token, date) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var today = todayStr_(), day = date || today;
    requireDateStr_(day, 'วันที่');
    var hnById = patientHnById_();
    var cols = { dispensed: [], waiting_doctor: [], with_doctor: [], waiting_payment: [], completed: [] };
    getRows_(getSheet_(CONFIG.SHEETS.RECORDS)).forEach(function (r) {
      if (r.Status === 'cancelled') return;
      var st = visitStatusOf_(r), d = dateStr_(r.QueueDate || r.Date), carry = false;
      if (st !== 'dispensed' && d !== day) {
        if (st !== 'completed' && day === today && d < today) carry = true; else return;
      }
      var wd = parseLineItems_(r.WithdrawJSON);
      var docs = {};
      recordDoctorShares_(r).forEach(function (x) { if (x.name) docs[x.name] = true; });
      cols[st].push({
        id: r.RID, patientId: r.PatientID, patientName: r.PatientName, hn: hnById[r.PatientID] || '', phone: r.Phone,
        date: dateStr_(r.Date), queueDate: r.QueueDate ? dateStr_(r.QueueDate) : '', carryover: carry,
        queueDoctor: Number(r.QueueDoctor) || null,
        visitDoctorId: r.VisitDoctorID || '', visitDoctorName: r.VisitDoctorName || '',
        salesName: r.SalesName || '', doctors: st === 'dispensed' || st === 'waiting_doctor' ? [] : Object.keys(docs), // no treatment record before พบแพทย์
        items: wd.slice(0, 3).map(function (l) { return l.name + ' ×' + l.qtyDispensed; }), moreItems: Math.max(0, wd.length - 3),
        total: st === 'waiting_payment' || st === 'completed' ? recordCollected_(r) : null,
        paymentMethod: r.PaymentMethod || '', createdAt: String(r.CreatedAt)
      });
    });
    var num = function (v) { return v == null ? 1e9 : v; };
    cols.dispensed.sort(function (a, b) { return a.date.localeCompare(b.date) || a.createdAt.localeCompare(b.createdAt); });
    ['waiting_doctor', 'with_doctor'].forEach(function (k) {
      cols[k].sort(function (a, b) { return a.queueDate.localeCompare(b.queueDate) || num(a.queueDoctor) - num(b.queueDoctor) || a.createdAt.localeCompare(b.createdAt); });
    });
    cols.waiting_payment.sort(function (a, b) { return a.queueDate.localeCompare(b.queueDate) || num(a.queueDoctor) - num(b.queueDoctor) || a.createdAt.localeCompare(b.createdAt); });
    cols.completed.sort(function (a, b) { return num(a.queueDoctor) - num(b.queueDoctor) || a.createdAt.localeCompare(b.createdAt); });
    return { ok: true, data: { date: day, columns: cols, counts: { dispensed: cols.dispensed.length, waiting_doctor: cols.waiting_doctor.length, with_doctor: cols.with_doctor.length, waiting_payment: cols.waiting_payment.length, completed: cols.completed.length } } };
  });
}

/** payload: {date, patientId | patientName, salesId, note, photoFileIds?, lines:[{itemId, qty}]} (no patientId: the typed patientName becomes a new patient "name (รออัพเดท)") — one MedWithdrawals row per line (all sharing a BatchID), each taken out of Stock, plus the บันทึกการรักษา (จัดยาแล้ว) they belong to. Returns {ids, recordId}. */
function saveMedWithdrawal(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    payload = payload || {};
    requireFields_(payload, { date: 'วันที่', salesId: 'ชื่อเซลล์' });
    if (!payload.patientId && !String(payload.patientName || '').trim()) throw ValidationError_('กรุณาเลือกคนไข้หรือพิมพ์ชื่อคนไข้');
    requireDateStr_(payload.date, 'วันที่');
    var lines = (Array.isArray(payload.lines) ? payload.lines : []).filter(function (l) { return l && l.itemId; });
    if (!lines.length) throw ValidationError_('กรุณาเลือกยาอย่างน้อย 1 รายการ');

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    beginWriteScope_();
    try {
      var seen = seenSave_(CONFIG.CACHE.WITHDRAW_KEY_PREFIX, payload.clientKey);
      if (seen) return seen;
      var patient = payload.patientId ? getRows_(getSheet_(CONFIG.SHEETS.PATIENTS)).filter(function (p) { return p.ID === payload.patientId; })[0] : null;
      if (payload.patientId && !patient) throw ValidationError_('ไม่พบข้อมูลคนไข้ที่เลือก');
      var sales = getRows_(getSheet_(CONFIG.SHEETS.SALES)).filter(function (s) { return s.SalesID === payload.salesId; })[0];
      if (!sales) throw ValidationError_('ไม่พบข้อมูลเซลล์ที่เลือก');
      var stockById = {};
      getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (r) { stockById[r.ItemID] = r; });
      var newPatientId = '';
      if (!patient) { patient = createPendingPatient_(session, payload.patientName); newPatientId = patient.ID; } // name not in the list: opens its history, to fill in later
      var patientName = patientFullName_(patient);
      var take = {};
      var rows = lines.map(function (l, i) {
        var line = ' (บรรทัดที่ ' + (i + 1) + ')';
        var item = stockById[l.itemId];
        if (!item || stockTypeOf_(item) !== 'medicine') throw ValidationError_('กรุณาเลือกยาจากรายการสต๊อกยา' + line);
        var qty = requireNumber_(l.qty, 'จำนวน' + line, { min: 0 });
        if (!qty) throw ValidationError_('จำนวนต้องมากกว่า 0' + line);
        var cost = stockUnitCost_(item);
        take[item.ItemID] = round2_((take[item.ItemID] || 0) + qty);
        return {
          Date: payload.date, PatientID: patient.ID, PatientName: patientName, Phone: patient.Phone,
          SalesID: sales.SalesID, SalesName: sales.Name, ItemID: item.ItemID, ItemName: item.Name,
          Qty: qty, UnitCost: cost, Amount: round2_(qty * cost), Note: payload.note || '', CreatedBy: session.username, CreatedAt: nowStr_(),
          RecordID: '', PhotoFileIds: JSON.stringify(cleanPhotoIds_(payload.photoFileIds))
        };
      });
      applyStockEffects_(session, {}, take, 'จัดยา-เบิกยา · ' + patientName + ' · ' + sales.Name, 'withdraw');
      var sheet = getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS);
      var ids = nextSeqBlock_('WITHDRAW', rows.length, 5);
      var batchId = 'WB' + nextSeq_('WITHDRAW_BATCH', 5); // groups this save's lines
      // Every save also opens its บันทึกการรักษา (สถานะ จัดยาแล้ว), which the
      // lines belong to; staff add หัตถการ / รายการอื่นๆ there and finish it.
      var rid = 'R' + nextSeq_('RECORD', 6);
      rows.forEach(function (r, i) { r.WithdrawID = 'WD' + ids[i]; r.BatchID = batchId; r.RecordID = rid; });
      appendRows_(sheet, CONFIG.HEADERS.MedWithdrawals, rows); // all the lines in one write
      var rec = {
        RID: rid, Date: payload.date, PatientID: patient.ID, PatientName: patientName, Phone: patient.Phone,
        SalesID: sales.SalesID, SalesName: sales.Name, Status: 'unpaid', PaymentMethod: '', ReceiptNo: '', Note: '',
        CreatedBy: session.username, CreatedAt: nowStr_(), UpdatedAt: nowStr_(),
        SalesCommissionPct: Number(sales.CommissionRate) || 0, SalesShare: 0, VisitStatus: 'dispensed', StockApplied: 'TRUE',
        WithdrawJSON: JSON.stringify(rows.map(function (r) {
          return { withdrawId: r.WithdrawID, itemId: r.ItemID, name: r.ItemName, qtyDispensed: r.Qty, qtyUsed: r.Qty, qtyDeposit: 0, expiry: '' };
        }))
      };
      applyDoctorShares_(rec, []); // no doctor yet: หัตถการ lines name theirs
      appendRow_(getSheet_(CONFIG.SHEETS.RECORDS), CONFIG.HEADERS.Records, rec);
      writeAudit_(session, 'CREATE', 'MedWithdrawal', rows.map(function (r) { return r.WithdrawID; }).join(','), patientName + ' x' + rows.length + ' → ' + rid);
      bumpDashboardCacheVersion_();
      return keepSave_(CONFIG.CACHE.WITHDRAW_KEY_PREFIX, payload.clientKey, { ok: true, data: { ids: rows.map(function (r) { return r.WithdrawID; }), recordId: rid, newPatientId: newPatientId } });
    } finally {
      endWriteScope_();
      lock.releaseLock();
    }
  });
}

/**
 * จัดยา then บันทึกการรักษา in one request: the browser holds a จัดยา save for up to a minute (see holdWithdrawal) and,
 * when the record form opened from it is saved, sends both. `record` is the form as saveRecord takes it; its ยาจากใบเบิก
 * lines name the unsent lines as 'pending:<index in withdrawal.lines>'. The withdrawal is saved first (it opens the
 * record); if the record then fails, the withdrawal stays saved and the answer says so (recordError), so the form can be
 * corrected and saved as that record. Returns {withdrawal: {ids, recordId, newPatientId}, record, recordError}.
 */
function saveWithdrawalAndRecord(token, withdrawal, record) {
  withdrawal = Object.assign({}, withdrawal || {});
  record = Object.assign({}, record || {});
  if (record.patientId) withdrawal.patientId = record.patientId; // the patient picked again on the form wins
  var w = saveMedWithdrawal(token, withdrawal);
  if (!w || !w.ok) return w;
  var d = w.data;
  record.id = d.recordId;
  record.patientId = record.patientId || d.newPatientId || withdrawal.patientId;
  record.withdrawItems = (Array.isArray(record.withdrawItems) ? record.withdrawItems : []).map(function (l) {
    var m = /^pending:(\d+)$/.exec(String(l && l.withdrawId || ''));
    return m ? Object.assign({}, l, { withdrawId: d.ids[Number(m[1])] || '' }) : l;
  });
  var r = saveRecord(token, record);
  return { ok: true, data: { withdrawal: d, record: r && r.ok ? r.data : null, recordError: r && !r.ok ? String(r.message || 'บันทึกการรักษาไม่สำเร็จ') : '' } };
}

/**
 * Sets the รูปยาที่เบิก of one จัดยา-เบิกยา save: `ids` are its line ids (WithdrawID),
 * `fileIds` the Drive photos (all the lines carry the same list). Staff may do this.
 */
function setWithdrawalPhotos(token, ids, fileIds) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    var want = {};
    (Array.isArray(ids) ? ids : []).forEach(function (id) { want[String(id)] = true; });
    if (!Object.keys(want).length) throw ValidationError_('ไม่พบรายการเบิกยา');
    var photos = cleanPhotoIds_(fileIds);
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS);
      var rows = getRows_(sheet).filter(function (r) { return want[r.WithdrawID]; });
      if (!rows.length) throw ValidationError_('ไม่พบรายการเบิกยา');
      rows.forEach(function (r) { updateRowByIndex_(sheet, CONFIG.HEADERS.MedWithdrawals, r._row, Object.assign({}, r, { PhotoFileIds: JSON.stringify(photos) })); });
      writeAudit_(session, 'UPDATE', 'MedWithdrawal', rows.map(function (r) { return r.WithdrawID; }).join(','), 'รูปยา ' + photos.length + ' รูป');
      return { ok: true, data: { photoIds: photos } };
    } finally {
      lock.releaseLock();
    }
  });
}

/** True when a Records row has anything on it besides its จัดยา-เบิกยา lines (so it must be kept). */
function recordHasContent_(r) {
  var some = function (json) { return parseLineItems_(json).length > 0; };
  return some(r.SuppliesJSON) || some(r.ProcedureJSON) || some(r.PromoJSON) || some(r.MedicineJSON) || some(r.OwnMedJSON) ||
    some(r.DepositUseJSON) || some(r.MessengerJSON) || some(r.OtherItemsJSON) || some(r.OralMedJSON) || (isTrue_(r.UseCanula) && (Number(r.CanulaAmount) > 0 || some(r.CanulaJSON))) ||
    !!r.OpdImageFileId || !!String(r.Detail || '').trim() || !!String(r.Note || '').trim() || (r.Status && r.Status !== 'unpaid');
}

/** An older client deletes one line at a time. */
function deleteMedWithdrawal(token, id) { return deleteMedWithdrawals(token, [id]); }

/**
 * Admin-only; deletes จัดยา-เบิกยา lines (the จัดการ › ลบ menu sends a whole save): their qty goes back into Stock and
 * they come off their บันทึกการรักษา (which goes too if that was all it held). Refused once the record is รอชำระเงิน /
 * เสร็จสิ้น, or if part of a line was put into ยาฝาก. Nothing is written unless every line passes.
 */
function deleteMedWithdrawals(token, ids) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var want = {};
    (Array.isArray(ids) ? ids : []).forEach(function (id) { if (id) want[String(id)] = true; });
    if (!Object.keys(want).length) throw ValidationError_('ไม่พบรายการ');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS);
      var rows = getRows_(sheet).filter(function (r) { return want[r.WithdrawID]; });
      if (!rows.length) throw ValidationError_('ไม่พบรายการ (อาจถูกลบไปแล้ว)');
      var recSheet = getSheet_(CONFIG.SHEETS.RECORDS), recs = {};
      if (rows.some(function (r) { return r.RecordID; })) getRows_(recSheet).forEach(function (r) { recs[r.RID] = r; });
      var recUpdates = {}, give = {};
      rows.forEach(function (row) {
        give[row.ItemID] = round2_((give[row.ItemID] || 0) + (Number(row.Qty) || 0));
        var rec = row.RecordID && (recUpdates[row.RecordID] || recs[row.RecordID]);
        if (!rec) return;
        if (visitStatusOf_(rec) === 'waiting_payment' || visitStatusOf_(rec) === 'completed') throw ValidationError_('บันทึกการรักษา ' + rec.RID + ' อยู่ในขั้นรอชำระเงิน/เสร็จสิ้นแล้ว — ลบรายการยาออกจากบันทึกการรักษานั้นก่อน');
        var items = parseLineItems_(rec.WithdrawJSON);
        var mine = items.filter(function (l) { return l.withdrawId === row.WithdrawID; })[0];
        if (mine && Number(mine.qtyDeposit) > 0) throw ValidationError_(row.ItemName + ' มียาฝากในบันทึกการรักษา ' + rec.RID + ' — แก้ที่บันทึกการรักษาก่อน');
        recUpdates[rec.RID] = Object.assign({}, rec, { WithdrawJSON: JSON.stringify(items.filter(function (l) { return l.withdrawId !== row.WithdrawID; })), UpdatedAt: nowStr_() });
      });
      applyStockEffects_(session, give, {}, 'ลบรายการจัดยา-เบิกยา ' + rows.map(function (r) { return r.WithdrawID; }).join(',') + ' · ' + rows[0].PatientName, 'withdraw');
      // Bottom-up, so the row numbers still to delete stay right.
      rows.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (n) { deleteRowByIndex_(sheet, n); });
      var recDeletes = [];
      Object.keys(recUpdates).forEach(function (rid) {
        var u = recUpdates[rid];
        if (recordHasContent_(u) || parseLineItems_(u.WithdrawJSON).length) updateRowByIndex_(recSheet, CONFIG.HEADERS.Records, u._row, u);
        else recDeletes.push(u._row);
      });
      recDeletes.sort(function (a, b) { return b - a; }).forEach(function (n) { deleteRowByIndex_(recSheet, n); });
      if (Object.keys(recUpdates).length) bumpDashboardCacheVersion_();
      writeAudit_(session, 'DELETE', 'MedWithdrawal', rows.map(function (r) { return r.WithdrawID; }).join(','), rows[0].PatientName + ' ' + rows.map(function (r) { return r.ItemName + ' x' + r.Qty; }).join(', '));
      return { ok: true };
    } finally {
      lock.releaseLock();
    }
  });
}

/**
 * แก้ไข from the จัดยา-เบิกยา list (opens the จัดยา form): payload {ids (the save's line ids), date, salesId, note,
 * photoFileIds, lines:[{itemId, qty}]}. The patient stays. A line keeps its WithdrawID (and ราคาทุน) when its ยา is still
 * on the form; lines taken off are deleted, new ones added — Stock moves by the difference only. Its บันทึกการรักษา follows
 * (รายการยาจากใบเบิก, and date / sales while it is still จัดยาแล้ว). Refused once that record is รอชำระเงิน / เสร็จสิ้น or
 * has ยาฝาก from these lines (as ลบ is).
 */
function updateMedWithdrawal(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    payload = payload || {};
    requireFields_(payload, { date: 'วันที่', salesId: 'ชื่อเซลล์' });
    requireDateStr_(payload.date, 'วันที่');
    var want = {};
    (Array.isArray(payload.ids) ? payload.ids : []).forEach(function (id) { if (id) want[String(id)] = true; });
    if (!Object.keys(want).length) throw ValidationError_('ไม่พบรายการเบิกยา');
    var lines = (Array.isArray(payload.lines) ? payload.lines : []).filter(function (l) { return l && l.itemId; });
    if (!lines.length) throw ValidationError_('กรุณาเลือกยาอย่างน้อย 1 รายการ (ถ้าจะยกเลิกทั้งหมด ใช้เมนูลบ)');

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS);
      var old = getRows_(sheet).filter(function (w) { return want[w.WithdrawID]; });
      if (!old.length) throw ValidationError_('ไม่พบรายการเบิกยา (อาจถูกลบไปแล้ว)');
      var rid = old[0].RecordID || '';
      if (old.some(function (w) { return (w.RecordID || '') !== rid; })) throw ValidationError_('รายการเบิกนี้อยู่ในบันทึกการรักษาหลายใบ — แก้รายการยาที่บันทึกการรักษาแทน');
      var recSheet = getSheet_(CONFIG.SHEETS.RECORDS);
      var rec = rid ? getRowById_(recSheet, CONFIG.HEADERS.Records, rid) : null;
      var recItems = rec ? parseLineItems_(rec.WithdrawJSON) : [];
      if (rec) {
        var st = visitStatusOf_(rec);
        if (st === 'waiting_payment' || st === 'completed') throw ValidationError_('บันทึกการรักษา ' + rid + ' อยู่ในขั้นรอชำระเงิน/เสร็จสิ้นแล้ว — แก้รายการยาที่บันทึกการรักษานั้นแทน');
        if (recItems.some(function (l) { return want[l.withdrawId] && Number(l.qtyDeposit) > 0; })) throw ValidationError_('รายการนี้มียาฝากในบันทึกการรักษา ' + rid + ' — แก้ที่บันทึกการรักษาก่อน');
      }
      var sales = getRows_(getSheet_(CONFIG.SHEETS.SALES)).filter(function (s) { return s.SalesID === payload.salesId; })[0];
      if (!sales) throw ValidationError_('ไม่พบข้อมูลเซลล์ที่เลือก');
      var stockById = {};
      getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (r) { stockById[r.ItemID] = r; });

      var give = {}, take = {}, pool = old.slice(), now = nowStr_();
      old.forEach(function (w) { give[w.ItemID] = round2_((give[w.ItemID] || 0) + (Number(w.Qty) || 0)); });
      var batchId = old[0].BatchID || ('WB' + nextSeq_('WITHDRAW_BATCH', 5));
      var photos = JSON.stringify(cleanPhotoIds_(payload.photoFileIds));
      var rows = lines.map(function (l, i) {
        var line = ' (บรรทัดที่ ' + (i + 1) + ')';
        var item = stockById[l.itemId];
        if (!item || stockTypeOf_(item) !== 'medicine') throw ValidationError_('กรุณาเลือกยาจากรายการสต๊อกยา' + line);
        var qty = requireNumber_(l.qty, 'จำนวน' + line, { min: 0 });
        if (!qty) throw ValidationError_('จำนวนต้องมากกว่า 0' + line);
        take[item.ItemID] = round2_((take[item.ItemID] || 0) + qty);
        var base = null;
        for (var k = 0; k < pool.length; k++) if (pool[k].ItemID === item.ItemID) { base = pool.splice(k, 1)[0]; break; }
        var cost = base ? Number(base.UnitCost) || 0 : stockUnitCost_(item); // a kept line keeps the cost it was taken at
        return Object.assign({}, base || {}, {
          WithdrawID: base ? base.WithdrawID : '', BatchID: batchId, RecordID: rid,
          Date: payload.date, PatientID: old[0].PatientID, PatientName: old[0].PatientName, Phone: old[0].Phone,
          SalesID: sales.SalesID, SalesName: sales.Name, ItemID: item.ItemID, ItemName: item.Name,
          Qty: qty, UnitCost: cost, Amount: round2_(qty * cost), Note: payload.note || '', PhotoFileIds: photos,
          CreatedBy: base ? base.CreatedBy : session.username, CreatedAt: base ? base.CreatedAt : now
        });
      });
      applyStockEffects_(session, give, take, 'แก้ไขจัดยา-เบิกยา · ' + old[0].PatientName + ' · ' + sales.Name, 'withdraw');
      var fresh = rows.filter(function (r) { return !r.WithdrawID; });
      var newIds = nextSeqBlock_('WITHDRAW', fresh.length, 5);
      fresh.forEach(function (r, i) { r.WithdrawID = 'WD' + newIds[i]; });
      rows.filter(function (r) { return r._row; }).forEach(function (r) { updateRowByIndex_(sheet, CONFIG.HEADERS.MedWithdrawals, r._row, r); });
      pool.map(function (w) { return w._row; }).sort(function (a, b) { return b - a; }).forEach(function (n) { deleteRowByIndex_(sheet, n); });
      if (fresh.length) appendRows_(sheet, CONFIG.HEADERS.MedWithdrawals, fresh.map(function (r) { var o = Object.assign({}, r); delete o._row; return o; }));

      if (rec) {
        // รายการยาจากใบเบิก: other saves' lines stay; this save's become the edited lines (used = dispensed, as a new save).
        var byId = {};
        recItems.forEach(function (l) { byId[l.withdrawId] = l; });
        var mineOut = rows.map(function (r) {
          var was = byId[r.WithdrawID];
          return was && Number(was.qtyDispensed) === r.Qty ? was : { withdrawId: r.WithdrawID, itemId: r.ItemID, name: r.ItemName, qtyDispensed: r.Qty, qtyUsed: r.Qty, qtyDeposit: 0, expiry: '' };
        });
        var others = recItems.filter(function (l) { return !want[l.withdrawId]; });
        var upd = Object.assign({}, rec, { WithdrawJSON: JSON.stringify(others.concat(mineOut)), UpdatedAt: now });
        if (visitStatusOf_(rec) === 'dispensed') {
          if (dateStr_(rec.Date) === dateStr_(old[0].Date)) upd.Date = payload.date;
          if (rec.SalesID === old[0].SalesID && sales.SalesID !== rec.SalesID) {
            var pct = Number(sales.CommissionRate) || 0;
            upd.SalesID = sales.SalesID; upd.SalesName = sales.Name; upd.SalesCommissionPct = pct;
            upd.SalesShare = round2_(((Number(rec.Amount) || 0) + (isTrue_(rec.UseCanula) ? Number(rec.CanulaAmount) || 0 : 0)) * pct / 100);
          }
        }
        updateRowByIndex_(recSheet, CONFIG.HEADERS.Records, rec._row, upd);
        if (dateStr_(rec.Date) !== dateStr_(upd.Date)) recomputeRecordDoctors_(rec, upd);
        bumpDashboardCacheVersion_();
      }
      writeAudit_(session, 'UPDATE', 'MedWithdrawal', rows.map(function (r) { return r.WithdrawID; }).join(','), old[0].PatientName + ' ' + rows.map(function (r) { return r.ItemName + ' x' + r.Qty; }).join(', '));
      return { ok: true, data: { ids: rows.map(function (r) { return r.WithdrawID; }), recordId: rid } };
    } finally {
      lock.releaseLock();
    }
  });
}

/* ======================================================================
   รายงาน (admin only) — opts: {dateFrom, dateTo, salesId}; blank salesId =
   everyone. Both return flat rows, oldest first, plus totals.
   ====================================================================== */

function reportOpts_(opts) {
  opts = opts || {};
  if (opts.dateFrom) requireDateStr_(opts.dateFrom, 'วันที่เริ่มต้น');
  if (opts.dateTo) requireDateStr_(opts.dateTo, 'วันที่สิ้นสุด');
  return function (date, salesId) {
    return (!opts.salesId || salesId === opts.salesId) && (!opts.dateFrom || date >= opts.dateFrom) && (!opts.dateTo || date <= opts.dateTo);
  };
}

/** The receipt's lines for one Records row, as short "name ×qty · amount" texts (same groups Receipt.html prints). */
function receiptLines_(r) {
  var out = [];
  var procs = parseLineItems_(r.ProcedureJSON);
  if (procs.length) procs.forEach(function (p) { out.push({ name: p.name, amount: Number(p.amount) || 0 }); });
  else if (Number(r.Amount)) out.push({ name: r.Detail ? 'หัตถการ (' + r.Detail + ')' : 'หัตถการ', amount: Number(r.Amount) || 0 });
  parseLineItems_(r.PromoJSON).forEach(function (p) { out.push({ name: 'โปร ' + p.name, amount: Number(p.amount) || 0 }); });
  parseLineItems_(r.MedicineJSON).forEach(function (m) { if (Number(m.amount) > 0) out.push({ name: (m.name || 'ยา') + (m.qtyDispensed ? ' ×' + m.qtyDispensed : ''), amount: Number(m.amount) || 0 }); });
  parseLineItems_(r.OralMedJSON).forEach(function (m) { if (Number(m.amount) > 0) out.push({ name: 'ยาทาน ' + (m.name || '') + (m.qty ? ' ×' + m.qty : ''), amount: Number(m.amount) || 0 }); });
  if (isTrue_(r.UseCanula) && Number(r.CanulaAmount)) {
    var canulas = canulaItemsOf_(r);
    if (canulas.length) canulas.forEach(function (c) { out.push({ name: 'Canula (เข็มทู่)' + (c.name ? ' ' + c.name : '') + (Number(c.qty) > 1 ? ' ×' + c.qty : ''), amount: Number(c.amount) || 0 }); });
    else out.push({ name: 'Canula (เข็มทู่)', amount: Number(r.CanulaAmount) || 0 });
  }
  var others = parseLineItems_(r.OtherItemsJSON);
  if (others.length) others.forEach(function (o) { out.push({ name: o.label || 'อื่นๆ', amount: Number(o.amount) || 0 }); });
  else if (Number(r.OtherAmount)) out.push({ name: 'รายการอื่นๆ', amount: Number(r.OtherAmount) || 0 });
  return out;
}

/** รายงานรายวัน: one row per treatment record (cancelled ones left out) — ชื่อคนไข้, เซลล์, the receipt's lines and its total. */
function getDailyReport(token, opts) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    var keep = reportOpts_(opts);
    var rows = getRows_(getSheet_(CONFIG.SHEETS.RECORDS)).filter(function (r) {
      if (r.Status === 'cancelled' || !keep(dateStr_(r.Date), r.SalesID)) return false;
      return !(r.Status === 'paid' && !recordCollected_(r) && !receiptLines_(r).length); // an imported จัดยา-เบิกยา visit: no money, nothing to show
    });
    rows.sort(function (a, b) { return dateStr_(a.Date).localeCompare(dateStr_(b.Date)) || String(a.CreatedAt).localeCompare(String(b.CreatedAt)); });
    var out = rows.map(function (r) {
      var m = mapRecordOut_(r);
      return { id: r.RID, date: m.date, patientName: r.PatientName, phone: r.Phone, salesName: r.SalesName || '', receiptNo: r.ReceiptNo || '', status: m.status, lines: receiptLines_(r), amount: m.totalCollected };
    });
    return { ok: true, data: { rows: out, totalAmount: round2_(out.reduce(function (s, x) { return s + x.amount; }, 0)) } };
  });
}

/**
 * The รายงานรายเซลล์ lines — what the clinic collects from the sales people:
 * every จัดยา-เบิกยา line and every ยาเบิกเพิ่ม of a บันทึกการรักษา. saleAmount
 * (เรียกเก็บจากเซลล์, also the dashboard's รายได้จากเซลล์) is the ราคาขาย: what a คิดค่ายา
 * line charged, else the stock's ราคาขาย now. costAmount (ราคาทุน on the day) is behind
 * ส่วนต่างคืนเซลล์. keep(date, salesId) picks the lines.
 */
function salesReportRows_(keep, src) {
    var stockById = {};
    getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (s) { stockById[s.ItemID] = s; });
    var out = [];
    var push = function (o) {
      o.unit = (stockById[o.itemId] || {}).Unit || '';
      o.costAmount = round2_(o.qty * o.unitCost);
      // ราคาเรทส่งคลีนิค: the stock's ราคาขาย now (per pack + per small unit, tier by whole packs), on every line.
      var rate = stockSaleRate_(stockById[o.itemId], o.qty);
      o.packSize = rate.size; o.packUnit = rate.packUnit; o.ratePrice = rate.price; o.rateSmall = rate.small; o.rateAmount = rate.amount;
      // รายการซื้อยาเพิ่มหน้าคลีนิค (คิดค่ายา): what the customer paid (the price typed on the record) less the เรทส่งคลีนิค goes back
      // to the sales person. Other lines have no เก็บลูกค้า / ส่วนต่าง.
      o.chargedAmount = o.chargedAmount || 0;
      o.charged = !!o.charged;
      o.customerAmount = o.charged ? o.chargedAmount : 0;
      o.refundAmount = o.charged ? round2_(o.customerAmount - o.rateAmount) : 0;
      o.saleAmount = o.charged ? o.chargedAmount : o.rateAmount; // คิดค่ายา: the customer's, else the เรทส่งคลีนิค (dashboard / backups use rateAmount = ยอดเรียกเก็บจากเซลล์)
      out.push(o);
    };
    (src ? src.withdrawals : getRows_(getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS))).forEach(function (w) {
      var d = dateStr_(w.Date);
      if (!keep(d, w.SalesID)) return;
      push({
        date: d, sortKey: String(w.CreatedAt), patientName: w.PatientName, salesId: w.SalesID, salesName: w.SalesName || '', itemId: w.ItemID, itemName: w.ItemName,
        qty: Number(w.Qty) || 0, unitCost: snapUnitCost_(w.UnitCost, stockById[w.ItemID]), remark: ''
      });
    });
    (src ? src.records : getRows_(getSheet_(CONFIG.SHEETS.RECORDS))).forEach(function (r) {
      var d = dateStr_(r.Date);
      if (r.Status === 'cancelled' || !isTrue_(r.UseMedicine) || !keep(d, r.SalesID)) return;
      parseLineItems_(r.MedicineJSON).forEach(function (l) {
        if (!('qtyDispensed' in l) || !l.itemId) return;
        var s = stockById[l.itemId] || {};
        var chg = isChargedMedLine_(l), lp = chg ? linePack_(l, s) : null, cp = chg ? Number(l.unitPrice) || 0 : 0;
        push({
          date: d, sortKey: String(r.CreatedAt), patientName: r.PatientName, salesId: r.SalesID || '', salesName: r.SalesName || '', itemId: l.itemId, itemName: l.name,
          qty: Number(l.qtyDispensed) || 0, unitCost: l.unitCost != null ? snapUnitCost_(l.unitCost, s) : stockUnitCost_(s),
          charged: chg, chargedAmount: chg ? Number(l.amount) || 0 : 0,
          // เก็บลูกค้า/หน่วย as typed on the record: per pack (the line's own pack) + per small unit (blank = pack price ÷ size)
          customerPackSize: chg ? lp.size : 1, customerPackUnit: chg ? lp.unit : '', customerPrice: cp,
          customerSmall: chg && lp.size > 1 ? round2_(l.smallPrice === '' || l.smallPrice == null ? cp / lp.size : Number(l.smallPrice) || 0) : cp,
          remark: (isChargedMedLine_(l) ? 'ซื้อเพิ่มหน้าคลีนิค (คิดค่ายา)' : 'ซื้อเพิ่มหน้าคลีนิค (ไม่คิดค่ายา)') + ' · บันทึกการรักษา ' + r.RID
        });
      });
    });
    out.sort(function (a, b) { return a.date.localeCompare(b.date) || a.sortKey.localeCompare(b.sortKey); });
    out.forEach(function (o) { delete o.sortKey; });
    return out;
}

/**
 * รายงานรายเซลล์: what the clinic collects from each sales person at ราคาขาย — the
 * customer pays the sales person for the ยา directly.
 * One row per ยา: every จัดยา-เบิกยา line, plus every ยาเบิกเพิ่ม line on a
 * non-cancelled treatment record (หมายเหตุ says which record it was added
 * on). ราคาทุน (for ส่วนต่างคืนเซลล์) is the snapshot taken when it left stock. Also totals per
 * sales person.
 */
function getSalesReport(token, opts) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    var keep = reportOpts_(opts);
    var out = salesReportRows_(keep);
    var bySales = {}, order = [];
    out.forEach(function (o) {
      var key = o.salesId || o.salesName || '-';
      if (!bySales[key]) { bySales[key] = { salesId: o.salesId, salesName: o.salesName || '-', qty: 0, sale: 0, rate: 0, customer: 0, refund: 0 }; order.push(key); }
      var b = bySales[key];
      b.qty = round2_(b.qty + o.qty);
      b.sale = round2_(b.sale + o.saleAmount);
      b.rate = round2_(b.rate + o.rateAmount);
      b.customer = round2_(b.customer + o.customerAmount);
      b.refund = round2_(b.refund + o.refundAmount);
    });
    var sum = function (k) { return round2_(out.reduce(function (s, o) { return s + o[k]; }, 0)); };
    return { ok: true, data: { rows: out, bySales: order.map(function (k) { return bySales[k]; }), totalQty: sum('qty'), totalSale: sum('saleAmount'), totalRate: sum('rateAmount'), totalCustomer: sum('customerAmount'), totalRefund: sum('refundAmount') } };
  });
}

function mapExpenseOut_(e) {
  return { id: e.ExpID, date: dateStr_(e.Date), name: e.Name, category: e.Category, amount: Number(e.Amount) || 0, createdBy: e.CreatedBy, row: e._row };
}

function listExpenses(token, opts) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    opts = opts || {};
    var filters = compactFilters_(opts.filters);
    var rows = getRows_(getSheet_(CONFIG.SHEETS.EXPENSES));
    if (filters.q) {
      var expQ = String(filters.q).trim().toLowerCase();
      rows = rows.filter(function (r) { return String(r.Name).toLowerCase().indexOf(expQ) > -1; });
    }
    if (filters.category) rows = rows.filter(function (r) { return r.Category === filters.category; });
    if (filters.dateFrom) rows = rows.filter(function (r) { return dateStr_(r.Date) >= filters.dateFrom; });
    if (filters.dateTo) rows = rows.filter(function (r) { return dateStr_(r.Date) <= filters.dateTo; });
    // Same date-sort fix as listRecords (round 12) — compare normalized date
    // strings, not raw Date objects.
    rows.sort(function (a, b) { return dateStr_(b.Date).localeCompare(dateStr_(a.Date)); });
    var page = paginate_(rows, opts.page, opts.pageSize);
    page.items = page.items.map(mapExpenseOut_);
    return { ok: true, data: page };
  });
}

function saveExpense(token, expense) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    requireFields_(expense, { date: 'วันที่', name: 'รายการ', category: 'หมวดหมู่' });
    requireDateStr_(expense.date, 'วันที่');
    var amount = requireNumber_(expense.amount || 0, 'จำนวนเงิน', { min: 0 });
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var sheet = getSheet_(CONFIG.SHEETS.EXPENSES);
      var isNew = !expense.id;
      var obj = {
        ExpID: isNew ? ('EX' + nextSeq_('EXPENSE', 5)) : expense.id, Date: expense.date, Name: expense.name,
        Category: expense.category, Amount: amount, CreatedBy: isNew ? session.username : (expense.createdBy || session.username),
        CreatedAt: isNew ? nowStr_() : (expense.createdAt || nowStr_())
      };
      if (isNew) appendRow_(sheet, CONFIG.HEADERS.Expenses, obj);
      else {
        var rowIndex = findRowIndexById_(sheet, 'ExpID', expense.id);
        if (rowIndex < 0) throw ValidationError_('ไม่พบรายการค่าใช้จ่าย');
        updateRowByIndex_(sheet, CONFIG.HEADERS.Expenses, rowIndex, obj);
      }
      writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Expense', obj.ExpID, obj.Name + ' ' + obj.Amount);
      bumpDashboardCacheVersion_(); // Round 19 item 4: expenses feed dashboard totals
      return { ok: true, data: mapExpenseOut_(Object.assign({ _row: 0 }, obj)) };
    } finally {
      lock.releaseLock();
    }
  });
}

function deleteExpense(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var sheet = getSheet_(CONFIG.SHEETS.EXPENSES);
    var rowIndex = findRowIndexById_(sheet, 'ExpID', id);
    if (rowIndex < 0) throw ValidationError_('ไม่พบรายการค่าใช้จ่าย');
    deleteRowByIndex_(sheet, rowIndex);
    writeAudit_(session, 'DELETE', 'Expense', id, '');
    bumpDashboardCacheVersion_(); // Round 19 item 4: expenses feed dashboard totals
    return { ok: true };
  });
}

/* ---- จัดซื้อ (purchase orders): Orders (header) + OrderLines (multi-line items) ---- */

/** 'pending' (รอตรวจรับ) or 'received' (ตรวจรับแล้ว); rows from before the check step are received. */
function orderStatusOf_(o) { return o.Status === 'pending' ? 'pending' : 'received'; }
function lineQtyReceived_(l) { var v = l.QtyReceived != null ? l.QtyReceived : l.qtyReceived; return v === '' || v == null ? null : Number(v) || 0; }

function mapOrderOut_(o, lines) {
  return {
    id: o.PoID, date: dateStr_(o.Date), supplier: o.Supplier, orderType: o.OrderType === 'sales' ? 'sales' : 'other', totalAmount: Number(o.TotalAmount) || 0,
    createdBy: o.CreatedBy, row: o._row,
    status: orderStatusOf_(o), receivedDate: o.ReceivedDate ? dateStr_(o.ReceivedDate) : '', receivedBy: o.ReceivedBy || '', receiveNote: o.ReceiveNote || '',
    lines: (lines || []).map(function (l) {
      return { id: l.LineID, category: l.Category, itemName: l.ItemName, qty: Number(l.Qty) || 0, unitPrice: Number(l.UnitPrice) || 0, lineTotal: Number(l.LineTotal) || 0, itemId: l.ItemID || '', qtyReceived: lineQtyReceived_(l) };
    }),
    stockApplied: isTrue_(o.StockApplied)
  };
}

/**
 * Stock a PO puts in, in applyStockEffects_'s shape (negative = added to
 * stock): {itemId: -qty}. Only POs with StockApplied=TRUE (ตรวจรับแล้ว) count,
 * each line by its จำนวนที่รับจริง (older lines: the ordered qty), and items
 * no longer in Stock are skipped so a deleted stock item never blocks
 * editing/deleting the PO.
 */
function orderEffects_(orderRow, lines, stockIds) {
  var eff = {};
  if (!orderRow || !isTrue_(orderRow.StockApplied)) return eff;
  lines.forEach(function (l) {
    var got = lineQtyReceived_(l);
    var id = l.ItemID || l.itemId, qty = got != null ? got : (Number(l.Qty != null ? l.Qty : l.qty) || 0);
    if (id && qty && stockIds[id]) eff[id] = round2_((eff[id] || 0) - qty);
  });
  return eff;
}
function stockIdSet_() {
  var ids = {};
  getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (s) { ids[s.ItemID] = true; });
  return ids;
}

function listOrders(token, opts) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    opts = opts || {};
    var filters = compactFilters_(opts.filters);
    var rows = getRows_(getSheet_(CONFIG.SHEETS.ORDERS));
    // A purchase order (PO) is a header row with its actual items on separate
    // OrderLines rows (multi-line, possibly spanning several categories) — so
    // "search by item name" / "filter by category" both have to look at the
    // OrderLines sheet and then map matching line(s) back to their PoID,
    // rather than filtering the Orders sheet's own columns directly.
    var lineRows = (filters.q || filters.category) ? getRows_(getSheet_(CONFIG.SHEETS.ORDER_LINES)) : null;
    if (filters.category) {
      var catPoIds = {};
      lineRows.forEach(function (l) { if (l.Category === filters.category) catPoIds[l.PoID] = true; });
      rows = rows.filter(function (r) { return !!catPoIds[r.PoID]; });
    }
    if (filters.q) {
      var q = String(filters.q).trim().toLowerCase();
      var itemPoIds = {};
      lineRows.forEach(function (l) { if (String(l.ItemName).toLowerCase().indexOf(q) > -1) itemPoIds[l.PoID] = true; });
      // Matches either the supplier name OR any line item's name within that PO.
      rows = rows.filter(function (r) { return String(r.Supplier).toLowerCase().indexOf(q) > -1 || !!itemPoIds[r.PoID]; });
    }
    if (filters.dateFrom) rows = rows.filter(function (r) { return dateStr_(r.Date) >= filters.dateFrom; });
    if (filters.dateTo) rows = rows.filter(function (r) { return dateStr_(r.Date) <= filters.dateTo; });
    // Same date-sort fix as listRecords (round 12) — compare normalized date
    // strings, not raw Date objects.
    rows.sort(function (a, b) { return dateStr_(b.Date).localeCompare(dateStr_(a.Date)); });
    var page = paginate_(rows, opts.page, opts.pageSize);
    page.items = page.items.map(function (o) { return mapOrderOut_(o, []); }); // lines omitted from list view for size; fetched via getOrder
    return { ok: true, data: page };
  });
}

function getOrder(token, id) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    var orderRows = getRows_(getSheet_(CONFIG.SHEETS.ORDERS));
    var order = orderRows.filter(function (o) { return o.PoID === id; })[0];
    if (!order) throw ValidationError_('ไม่พบใบสั่งซื้อ');
    var lines = getRows_(getSheet_(CONFIG.SHEETS.ORDER_LINES)).filter(function (l) { return l.PoID === id; });
    return { ok: true, data: mapOrderOut_(order, lines) };
  });
}

/**
 * Admin creates / edits a PO. order: {id?, date, orderType ('sales' ยา(จากเซลล์): supplier = the sales person's name |
 * 'other' อื่นๆ: the vendor), supplier, lines:[{category,itemName,qty,unitPrice,itemId?}]} — TotalAmount computed
 * server-side. A new PO is รอตรวจรับ and does not touch Stock; staff receive it with receiveOrder. Once received it
 * can't be edited (delete it — which takes its stock back out — and make a new one).
 */
function saveOrder(token, order) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var orderType = order.orderType === 'sales' ? 'sales' : 'other';
    requireFields_(order, { date: 'วันที่', supplier: orderType === 'sales' ? 'ชื่อเซลล์' : 'ผู้จำหน่าย' });
    requireDateStr_(order.date, 'วันที่');
    var lines = Array.isArray(order.lines) ? order.lines : [];
    if (!lines.length) throw ValidationError_('กรุณาเพิ่มรายการสินค้าอย่างน้อย 1 รายการ');
    lines.forEach(function (l, i) {
      requireFields_(l, { category: 'หมวดหมู่ (บรรทัดที่ ' + (i + 1) + ')', itemName: 'ชื่อสินค้า (บรรทัดที่ ' + (i + 1) + ')' });
      requireNumber_(l.qty, 'จำนวน (บรรทัดที่ ' + (i + 1) + ')', { min: 0.0001 });
      requireNumber_(l.unitPrice, 'ราคาต่อหน่วย (บรรทัดที่ ' + (i + 1) + ')', { min: 0 });
    });
    var totalAmount = lines.reduce(function (sum, l) { return sum + Number(l.qty) * Number(l.unitPrice); }, 0);

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var orderSheet = getSheet_(CONFIG.SHEETS.ORDERS);
      var lineSheet = getSheet_(CONFIG.SHEETS.ORDER_LINES);
      var isNew = !order.id;
      var existingOrder = isNew ? null : getRows_(orderSheet).filter(function (o) { return o.PoID === order.id; })[0];
      if (!isNew && !existingOrder) throw ValidationError_('ไม่พบใบสั่งซื้อ');
      if (!isNew && orderStatusOf_(existingOrder) !== 'pending') throw ValidationError_('ใบสั่งซื้อนี้ตรวจรับแล้ว แก้ไขไม่ได้ — ลบแล้วสร้างใหม่แทน (การลบจะหักจำนวนที่รับเข้าออกจากสต๊อก)');
      var poId = isNew ? ('PO' + nextSeq_('ORDER', 5)) : order.id;
      var obj = {
        PoID: poId, Date: order.date, Supplier: order.supplier, OrderType: orderType, TotalAmount: totalAmount,
        CreatedBy: isNew ? session.username : (existingOrder.CreatedBy || session.username),
        CreatedAt: isNew ? nowStr_() : (existingOrder.CreatedAt || nowStr_()),
        StockApplied: 'FALSE', Status: 'pending', ReceivedDate: '', ReceivedBy: '', ReceivedAt: '', ReceiveNote: ''
      };
      if (isNew) appendRow_(orderSheet, CONFIG.HEADERS.Orders, obj);
      else {
        var rowIndex = findRowIndexById_(orderSheet, 'PoID', order.id);
        if (rowIndex < 0) throw ValidationError_('ไม่พบใบสั่งซื้อ');
        updateRowByIndex_(orderSheet, CONFIG.HEADERS.Orders, rowIndex, obj);
        // Replace all existing lines for this PO (simplest consistent approach for a small per-PO line count).
        var existingLineRows = getRows_(lineSheet).filter(function (l) { return l.PoID === order.id; });
        existingLineRows.sort(function (a, b) { return b._row - a._row; }); // delete bottom-up to keep row indices valid
        existingLineRows.forEach(function (l) { deleteRowByIndex_(lineSheet, l._row); });
      }
      lines.forEach(function (l, i) {
        appendRow_(lineSheet, CONFIG.HEADERS.OrderLines, {
          LineID: poId + '-' + (i + 1), PoID: poId, Category: l.category, ItemName: l.itemName,
          Qty: Number(l.qty), UnitPrice: Number(l.unitPrice), LineTotal: Number(l.qty) * Number(l.unitPrice),
          ItemID: l.itemId || '', QtyReceived: ''
        });
      });
      writeAudit_(session, isNew ? 'CREATE' : 'UPDATE', 'Order', poId, obj.Supplier + ' ' + totalAmount);
      bumpDashboardCacheVersion_(); // Round 19 item 4: purchase orders feed dashboard expense totals
      return { ok: true, data: mapOrderOut_(Object.assign({ _row: 0 }, obj), lines) };
    } finally {
      lock.releaseLock();
    }
  });
}

/* ---- เช็ครายการจัดซื้อ (staff): the POs an admin made, without any price, and the receive step ---- */

/** A PO for the check screen: no ราคา/ยอดเงิน (staff never see purchase prices); each line with its stock unit. */
function mapOrderCheckOut_(o, lines, stockById) {
  return {
    id: o.PoID, date: dateStr_(o.Date), supplier: o.Supplier, orderType: o.OrderType === 'sales' ? 'sales' : 'other',
    status: orderStatusOf_(o), createdBy: o.CreatedBy || '', receivedDate: o.ReceivedDate ? dateStr_(o.ReceivedDate) : '',
    receivedBy: o.ReceivedBy || '', receiveNote: o.ReceiveNote || '', lineCount: lines ? lines.length : 0,
    lines: (lines || []).map(function (l) {
      var st = stockById && l.ItemID ? stockById[l.ItemID] : null;
      return { id: l.LineID, category: l.Category, itemName: l.ItemName, qty: Number(l.Qty) || 0, qtyReceived: lineQtyReceived_(l),
        itemId: l.ItemID || '', unit: st ? st.Unit || '' : '', inStock: !!st };
    })
  };
}

/** opts: {status: 'pending' | 'received', q, page} — รอตรวจรับ oldest first (work queue), ตรวจรับแล้ว newest first. */
function listPurchaseChecks(token, opts) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    opts = opts || {};
    var status = opts.status === 'received' ? 'received' : 'pending';
    var allOrders = getRows_(getSheet_(CONFIG.SHEETS.ORDERS));
    var rows = allOrders.filter(function (o) { return orderStatusOf_(o) === status; });
    var lineRows = getRows_(getSheet_(CONFIG.SHEETS.ORDER_LINES)), byPo = {};
    lineRows.forEach(function (l) { (byPo[l.PoID] = byPo[l.PoID] || []).push(l); });
    var q = String(opts.q || '').trim().toLowerCase();
    if (q) rows = rows.filter(function (o) {
      return String(o.Supplier).toLowerCase().indexOf(q) > -1 || String(o.PoID).toLowerCase().indexOf(q) > -1 ||
        (byPo[o.PoID] || []).some(function (l) { return String(l.ItemName).toLowerCase().indexOf(q) > -1; });
    });
    rows.sort(function (a, b) {
      return status === 'pending'
        ? dateStr_(a.Date).localeCompare(dateStr_(b.Date)) || String(a.CreatedAt).localeCompare(String(b.CreatedAt))
        : String(b.ReceivedAt || b.CreatedAt).localeCompare(String(a.ReceivedAt || a.CreatedAt));
    });
    var counts = { pending: 0 };
    allOrders.forEach(function (o) { if (orderStatusOf_(o) === 'pending') counts.pending++; });
    var page = paginate_(rows, opts.page, opts.pageSize);
    var stockById = {};
    getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (st) { stockById[st.ItemID] = st; });
    page.items = page.items.map(function (o) { return mapOrderCheckOut_(o, byPo[o.PoID] || [], stockById); });
    page.counts = counts;
    return { ok: true, data: page };
  });
}

/**
 * Staff confirm a รอตรวจรับ PO. payload: {id, date, note, lines:[{id, qtyReceived}]} — every line needs its จำนวนที่รับจริง
 * (0 = nothing came). Stock-linked lines add what arrived to Stock (StockLog kind 'purchase'), the PO's ยอดรวม becomes
 * รับจริง × ราคา/หน่วย, and the admins get a LINE "เพิ่มสต๊อกคลีนิค" message.
 */
function receiveOrder(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'staff');
    payload = payload || {};
    requireFields_(payload, { id: 'ใบสั่งซื้อ', date: 'วันที่รับของ' });
    requireDateStr_(payload.date, 'วันที่รับของ');
    var got = {};
    (Array.isArray(payload.lines) ? payload.lines : []).forEach(function (l) { if (l && l.id) got[l.id] = l.qtyReceived; });
    var notice = null;
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var orderSheet = getSheet_(CONFIG.SHEETS.ORDERS), lineSheet = getSheet_(CONFIG.SHEETS.ORDER_LINES);
      var order = getRows_(orderSheet).filter(function (o) { return o.PoID === payload.id; })[0];
      if (!order) throw ValidationError_('ไม่พบใบสั่งซื้อ');
      if (orderStatusOf_(order) !== 'pending') throw ValidationError_('ใบสั่งซื้อนี้ตรวจรับไปแล้ว');
      var lines = getRows_(lineSheet).filter(function (l) { return l.PoID === order.PoID; });
      if (!lines.length) throw ValidationError_('ใบสั่งซื้อนี้ไม่มีรายการสินค้า');
      var short = 0, total = 0;
      var newLines = lines.map(function (l, i) {
        var v = got[l.LineID];
        if (v === undefined || v === null || v === '') throw ValidationError_('กรุณากรอกจำนวนที่รับจริง (' + l.ItemName + ')');
        var qr = requireNumber_(v, 'จำนวนที่รับจริง (' + l.ItemName + ')', { min: 0 });
        if (qr < (Number(l.Qty) || 0)) short++;
        var lineTotal = round2_(qr * (Number(l.UnitPrice) || 0));
        total += lineTotal;
        return Object.assign({}, l, { QtyReceived: qr, LineTotal: lineTotal });
      });
      var obj = Object.assign({}, order, {
        Status: 'received', StockApplied: 'TRUE', TotalAmount: round2_(total), ReceivedDate: payload.date,
        ReceivedBy: session.name || session.username, ReceivedAt: nowStr_(), ReceiveNote: String(payload.note || '').trim().slice(0, 500)
      });
      var moves = applyStockEffects_(session, {}, orderEffects_(obj, newLines, stockIdSet_()), 'ตรวจรับใบสั่งซื้อ ' + order.PoID + ' · ' + order.Supplier, 'purchase');
      newLines.forEach(function (l) { updateRowByIndex_(lineSheet, CONFIG.HEADERS.OrderLines, l._row, l); });
      updateRowByIndex_(orderSheet, CONFIG.HEADERS.Orders, order._row, obj);
      writeAudit_(session, 'RECEIVE', 'Order', order.PoID, order.Supplier + (short ? ' รับไม่ครบ ' + short + ' รายการ' : ' รับครบ'));
      bumpDashboardCacheVersion_();
      notice = { title: 'เพิ่มสต๊อกคลีนิค', date: payload.date, by: session, moves: moves,
        sub: ['ตรวจรับ ' + order.PoID + ' · ' + order.Supplier, short ? 'รับไม่ครบ ' + short + ' รายการ' : 'รับครบ', obj.ReceiveNote] };
      return { ok: true, data: mapOrderCheckOut_(obj, newLines, null) };
    } finally {
      lock.releaseLock();
      if (notice) notifyStockChange_(notice); // pushed right away (one LINE message per admin); also counted in the daily สต๊อกที่มีการเปลี่ยนแปลงวันนี้
    }
  });
}

function deleteOrder(token, id) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var orderSheet = getSheet_(CONFIG.SHEETS.ORDERS);
      var orderRow = getRows_(orderSheet).filter(function (o) { return o.PoID === id; })[0];
      if (!orderRow) throw ValidationError_('ไม่พบใบสั่งซื้อ');
      var lineSheet = getSheet_(CONFIG.SHEETS.ORDER_LINES);
      var lineRows = getRows_(lineSheet).filter(function (l) { return l.PoID === id; });
      // Take the purchased qty back out of Stock (may go negative, like any other stock-out).
      applyStockEffects_(session, orderEffects_(orderRow, lineRows, stockIdSet_()), {},
        'ลบใบสั่งซื้อ ' + id + ' · ' + orderRow.Supplier, 'purchase');
      deleteRowByIndex_(orderSheet, orderRow._row);
      lineRows.sort(function (a, b) { return b._row - a._row; });
      lineRows.forEach(function (l) { deleteRowByIndex_(lineSheet, l._row); });
      writeAudit_(session, 'DELETE', 'Order', id, '');
      bumpDashboardCacheVersion_(); // Round 19 item 4: purchase orders feed dashboard expense totals
      return { ok: true };
    } finally {
      lock.releaseLock();
    }
  });
}

/* ======================================================================
   DASHBOARD — aggregated stats + chart data
   Revenue = sum of Amount on Records with Status = 'paid'.
   Expense = sum of Expenses.Amount + Orders.TotalAmount of the ตรวจรับแล้ว POs (all money out).
   NOTE (assumption, flagged for the clinic to confirm): "รายได้เซลล์"
   is revenue attributed to a record that has a SalesID; "ยอดรายได้คลีนิค"
   is revenue with no SalesID (walk-in / clinic-direct); "รายได้อื่นๆ" is
   reserved for a future non-treatment income source and is 0 unless such
   records exist, so the three always sum to total revenue.
   ====================================================================== */

function monthKey_(dateStr) { return String(dateStr).substring(0, 7); } // yyyy-MM

// Round 19 item 4: see the CONFIG.CACHE.DASH_* comment above — a simple
// incrementing counter, read/bumped through CacheService like every other
// cache key in this file (no PropertiesService needed; if the version key
// itself ever expires, dashboardCacheVersion_() just starts back at '0',
// which only means a handful of already-cached entries become unreachable
// early — never a staleness/correctness risk).
function dashboardCacheVersion_() {
  return CacheService.getScriptCache().get(CONFIG.CACHE.DASH_VERSION_KEY) || '0';
}
function bumpDashboardCacheVersion_() {
  var cache = CacheService.getScriptCache();
  var v = (Number(dashboardCacheVersion_()) || 0) + 1;
  cache.put(CONFIG.CACHE.DASH_VERSION_KEY, String(v), CONFIG.CACHE.MASTER_DATA_TTL);
}

/** yyyy-MM-dd moved by n days (calendar arithmetic, no time zone). */
function shiftDateStr_(d, n) {
  var p = String(d).split('-'), t = new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + n));
  return t.getUTCFullYear() + '-' + ('0' + (t.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + t.getUTCDate()).slice(-2);
}
/** Days from a to b, both counted (a ≤ b). */
function daysBetween_(a, b) {
  var p = String(a).split('-'), q = String(b).split('-');
  return Math.round((Date.UTC(q[0], q[1] - 1, q[2]) - Date.UTC(p[0], p[1] - 1, p[2])) / 86400000) + 1;
}
/**
 * The dashboard's totals for one period. รายได้ = collected from customers (หัตถการ / โปร / Canula / อื่นๆ, paid records) + collected
 * from the sales people (รายงานรายเซลล์); รายจ่าย = ค่าใช้จ่าย + จัดซื้อ + ส่วนแบ่งแพทย์ + ส่วนแบ่งเซลล์. Days moved to a backup file
 * (see backupData) still count, from the DailySummary sheet. Also hands back the period's rows for the breakdowns.
 */
function dashTotals_(from, to, src) {
  var inRange = function (d) { return d >= from && d <= to; };
  var arch = archiveSummary_(from, to, src.archiveRows);
  var periodRecords = src.paidRecords.filter(function (r) { return inRange(dateStr_(r.Date)); });
  var periodExpenses = src.allExpenses.filter(function (r) { return inRange(dateStr_(r.Date)); });
  var periodOrders = src.allOrders.filter(function (r) { return inRange(dateStr_(r.Date)); });
  var customerRevenue = periodRecords.reduce(function (s, r) { return s + recordCollected_(r); }, 0) + arch.m.customerRevenue;
  var salesIncome = src.salesRows.reduce(function (s, o) { return s + (inRange(o.date) ? o.rateAmount : 0); }, 0) + arch.m.salesIncome;
  var totalRevenue = round2_(customerRevenue + salesIncome);
  var expenseFromExpenses = periodExpenses.reduce(function (s, r) { return s + (Number(r.Amount) || 0); }, 0) + arch.expenseTotal;
  var expenseFromOrders = periodOrders.reduce(function (s, r) { return s + (Number(r.TotalAmount) || 0); }, 0) + arch.m.orders;
  var totalDoctorShare = periodRecords.reduce(function (s, r) { return s + (Number(r.DoctorShare) || 0); }, 0) + arch.m.doctorShareTotal;
  var salesShareTotal = periodRecords.reduce(function (s, r) { return s + (Number(r.SalesShare) || 0); }, 0) + arch.m.salesShareTotal;
  var totalExpense = round2_(expenseFromExpenses + expenseFromOrders + totalDoctorShare + salesShareTotal);
  var profit = round2_(totalRevenue - totalExpense);
  var patients = {};
  periodRecords.forEach(function (r) { patients[r.PatientID] = true; });
  Object.keys(arch.patients).forEach(function (id) { patients[id] = true; });
  var customerCount = Object.keys(patients).length;
  return {
    arch: arch, periodRecords: periodRecords, periodExpenses: periodExpenses,
    customerRevenue: customerRevenue, salesIncome: salesIncome, totalRevenue: totalRevenue, expenseFromOrders: expenseFromOrders,
    totalDoctorShare: totalDoctorShare, salesShareTotal: salesShareTotal, totalExpense: totalExpense, profit: profit,
    profitPct: totalRevenue > 0 ? (profit / totalRevenue) * 100 : 0, customerCount: customerCount,
    avgPerPatient: customerCount ? round2_(customerRevenue / customerCount) : 0 // what one patient paid on average in the period
  };
}
/**
 * รายได้ / รายจ่าย / กำไร / เคส through the period: one row per day, or per month past 62 days — {unit, rows: [{key, revenue, expense,
 * profit, cases}]}, every day / month of the period listed (0 when nothing happened). เคส = paid treatment records (a backed-up day: its
 * patients).
 */
function dashSeries_(from, to, src) {
  var byMonth = daysBetween_(from, to) > 62, keyOf = function (d) { return byMonth ? d.substring(0, 7) : d; };
  var rows = [], at = {};
  for (var d = from; d <= to; d = shiftDateStr_(d, 1)) {
    var k = keyOf(d);
    if (!at[k]) { at[k] = { key: k, revenue: 0, expense: 0, profit: 0, cases: 0 }; rows.push(at[k]); }
    if (rows.length > 400) break; // a very long range: by month, so this never hits
  }
  var add = function (d, field, amount) { var o = d >= from && d <= to ? at[keyOf(d)] : null; if (o) o[field] += amount; };
  src.paidRecords.forEach(function (r) {
    var d = dateStr_(r.Date);
    add(d, 'revenue', recordCollected_(r));
    add(d, 'expense', (Number(r.DoctorShare) || 0) + (Number(r.SalesShare) || 0));
    add(d, 'cases', 1);
  });
  src.salesRows.forEach(function (o) { add(o.date, 'revenue', o.rateAmount); });
  src.allExpenses.forEach(function (r) { add(dateStr_(r.Date), 'expense', Number(r.Amount) || 0); });
  src.allOrders.forEach(function (r) { add(dateStr_(r.Date), 'expense', Number(r.TotalAmount) || 0); });
  src.archiveRows.forEach(function (r) {
    var d = dateStr_(r.Date), amt = Number(r.Amount) || 0;
    if (r.Metric === 'customerRevenue' || r.Metric === 'salesIncome') add(d, 'revenue', amt);
    else if (r.Metric === 'expense' || r.Metric === 'orders' || r.Metric === 'doctorShareTotal' || r.Metric === 'salesShareTotal') add(d, 'expense', amt);
    else if (r.Metric === 'patient') add(d, 'cases', 1);
  });
  rows.forEach(function (o) { o.revenue = round2_(o.revenue); o.expense = round2_(o.expense); o.profit = round2_(o.revenue - o.expense); });
  return { unit: byMonth ? 'month' : 'day', rows: rows };
}
/** Money collected from customers by payment method (a split bill counts each part); records with no method: ไม่ระบุ. */
function dashPaymentMix_(records) {
  var out = {};
  records.forEach(function (r) {
    var c = recordCollected_(r), parts = recordPayments_(r, c);
    if (!parts.length) parts = [{ method: 'ไม่ระบุ', amount: c }];
    parts.forEach(function (p) { if (p.amount > 0) out[p.method] = round2_((out[p.method] || 0) + p.amount); });
  });
  return out;
}

function getDashboardData(token, opts) {
  return safeCall_(function () {
    requireAuth_(token, 'admin'); // the screen is admin-only (profit, shares)
    opts = opts || {};
    var dateFrom = opts.dateFrom || (todayStr_().substring(0, 8) + '01'); // default: this month
    var dateTo = opts.dateTo || todayStr_();

    // Round 19 item 4: getDashboardData used to do 3 full-sheet reads
    // (Records/Expenses/Orders) plus ~8 aggregation passes on EVERY call,
    // including repeat loads of the exact same date range (e.g. switching
    // pages and back, or two staff viewing the dashboard around the same
    // time) — the most expensive unpaginated read in the app, and the one
    // most likely to be felt as "slow" once Records passes 5000+ rows.
    // Cached per date range; see dashboardCacheVersion_ above for why this
    // is safe to serve for up to DASH_TTL without going stale after a
    // relevant write.
    var cache = CacheService.getScriptCache();
    var cacheKey = CONFIG.CACHE.DASH_KEY_PREFIX + dashboardCacheVersion_() + '_' + dateFrom + '_' + dateTo;
    var cachedData = cache.get(cacheKey);
    if (cachedData) return { ok: true, data: JSON.parse(cachedData) };

    var allRecords = getRows_(getSheet_(CONFIG.SHEETS.RECORDS));
    var paidRecords = allRecords.filter(function (r) { return r.Status === 'paid'; });
    var allExpenses = getRows_(getSheet_(CONFIG.SHEETS.EXPENSES));
    var allOrders = getRows_(getSheet_(CONFIG.SHEETS.ORDERS)).filter(function (o) { return orderStatusOf_(o) === 'received'; }); // a PO waiting to be checked is not spent yet
    // the Records rows already read (one read of the widest sheet, not two)
    var salesRows = salesReportRows_(function () { return true; }, { withdrawals: getRows_(getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS)), records: allRecords });
    var archiveRows = getRows_(getSheet_(CONFIG.SHEETS.DAILY_SUMMARY));
    var src = { paidRecords: paidRecords, allExpenses: allExpenses, allOrders: allOrders, salesRows: salesRows, archiveRows: archiveRows };
    var recordTotalCollected_ = recordCollected_;

    var cur = dashTotals_(dateFrom, dateTo, src);
    var arch = cur.arch, periodRecords = cur.periodRecords, periodExpenses = cur.periodExpenses;
    var customerRevenue = cur.customerRevenue, salesIncome = cur.salesIncome, totalRevenue = cur.totalRevenue;
    var expenseFromOrders = cur.expenseFromOrders, totalDoctorShare = cur.totalDoctorShare, salesShareTotal = cur.salesShareTotal;
    var totalExpense = cur.totalExpense, profit = cur.profit, profitPct = cur.profitPct, customerCount = cur.customerCount;
    // The same totals for the period of the same length right before, for the ▲/▼ on each card.
    var prevTo = shiftDateStr_(dateFrom, -1), prevFrom = shiftDateStr_(prevTo, -(daysBetween_(dateFrom, dateTo) - 1));
    var prev = dashTotals_(prevFrom, prevTo, src);

    // --- Monthly trend (last 12 calendar months ending this month), independent of the period filter ---
    var months = [];
    var now = new Date();
    for (var i = 11; i >= 0; i--) {
      var d = new Date(now.getFullYear(), now.getMonth() - i, 1);
      months.push(Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyy-MM'));
    }
    var monthlyRevenue = {}, monthlyExpense = {};
    months.forEach(function (m) { monthlyRevenue[m] = 0; monthlyExpense[m] = 0; });
    paidRecords.forEach(function (r) { var m = monthKey_(dateStr_(r.Date)); if (monthlyRevenue[m] !== undefined) monthlyRevenue[m] += recordTotalCollected_(r); });
    salesRows.forEach(function (o) { var m = monthKey_(o.date); if (monthlyRevenue[m] !== undefined) monthlyRevenue[m] += o.rateAmount; });
    paidRecords.forEach(function (r) { var m = monthKey_(dateStr_(r.Date)); if (monthlyExpense[m] !== undefined) monthlyExpense[m] += (Number(r.DoctorShare) || 0) + (Number(r.SalesShare) || 0); });
    allExpenses.forEach(function (r) { var m = monthKey_(dateStr_(r.Date)); if (monthlyExpense[m] !== undefined) monthlyExpense[m] += Number(r.Amount) || 0; });
    allOrders.forEach(function (r) { var m = monthKey_(dateStr_(r.Date)); if (monthlyExpense[m] !== undefined) monthlyExpense[m] += Number(r.TotalAmount) || 0; });
    var archMonthly = archiveMonthly_(archiveRows);
    var monthlyTrend = months.map(function (m) {
      var rev = monthlyRevenue[m] + ((archMonthly[m] || {}).revenue || 0), exp = monthlyExpense[m] + ((archMonthly[m] || {}).expense || 0);
      // Round 15 item 8.2: "profit" (บาท) is new, additive — the trend chart
      // now plots the profit LINE against the same money axis as the
      // revenue/expense BARS instead of a separate %-based right axis, so it
      // needs the raw money amount, not just profitPct.
      return { month: m, revenue: rev, expense: exp, profit: rev - exp, profitPct: rev > 0 ? ((rev - exp) / rev) * 100 : 0 };
    });

    // --- Revenue by type: what the clinic collects from customers
    // (หัตถการ / โปรโมชัน / Canula / อื่นๆ) and from the sales people — the
    // slices add up to รายได้รวม (อื่นๆ is the remainder, so they always do). ---
    var procRevenue = periodRecords.reduce(function (s, r) { return s + (Number(r.Amount) || 0); }, 0) + arch.m.proc;
    var promoRevenue = periodRecords.reduce(function (s, r) { return s + (Number(r.PromoAmount) || 0); }, 0) + arch.m.promo;
    var canulaRevenue = periodRecords.reduce(function (s, r) { return s + (isTrue_(r.UseCanula) ? (Number(r.CanulaAmount) || 0) : 0); }, 0) + arch.m.canula;
    var drugRevenue = periodRecords.reduce(function (s, r) { return s + (Number(r.MedicineAmount) || 0) + (Number(r.OralMedAmount) || 0); }, 0) + arch.m.drug;
    var byRevenueType = {
      'ค่าหัตถการ': procRevenue,
      'โปรโมชัน': promoRevenue,
      'Canula': canulaRevenue,
      'ค่ายา (ซื้อเพิ่ม/ยาทาน)': round2_(drugRevenue),
      'รายการอื่นๆ': round2_(customerRevenue - procRevenue - promoRevenue - canulaRevenue - drugRevenue),
      'รายได้จากเซลล์ (ยา)': round2_(salesIncome)
    };
    Object.keys(byRevenueType).forEach(function (k) { if (!(byRevenueType[k] > 0)) delete byRevenueType[k]; });

    // --- Revenue by doctor (their actual commission share, not the full record amount) ---
    var byDoctor = {};
    periodRecords.forEach(function (r) { recordDoctorShares_(r).forEach(function (d) { byDoctor[d.name] = (byDoctor[d.name] || 0) + (Number(d.share) || 0); }); });
    Object.keys(arch.doctor).forEach(function (k) { byDoctor[k] = (byDoctor[k] || 0) + arch.doctor[k]; });

    // --- Revenue by sales (their actual commission share) ---
    var bySales = {};
    periodRecords.filter(function (r) { return r.SalesID; }).forEach(function (r) { bySales[r.SalesName] = (bySales[r.SalesName] || 0) + (Number(r.SalesShare) || 0); });
    Object.keys(arch.sales).forEach(function (k) { bySales[k] = (bySales[k] || 0) + arch.sales[k]; });

    // --- Expense by category (Expenses sheet categories + a single lump "จัดซื้อ" bucket for Orders) ---
    var byExpenseCat = {};
    periodExpenses.forEach(function (r) { byExpenseCat[r.Category] = (byExpenseCat[r.Category] || 0) + (Number(r.Amount) || 0); });
    Object.keys(arch.expense).forEach(function (k) { byExpenseCat[k] = (byExpenseCat[k] || 0) + arch.expense[k]; });
    if (expenseFromOrders > 0) byExpenseCat['จัดซื้อ'] = (byExpenseCat['จัดซื้อ'] || 0) + expenseFromOrders;
    if (totalDoctorShare > 0) byExpenseCat['ส่วนแบ่งแพทย์'] = (byExpenseCat['ส่วนแบ่งแพทย์'] || 0) + totalDoctorShare;
    if (salesShareTotal > 0) byExpenseCat['ส่วนแบ่งเซลล์'] = (byExpenseCat['ส่วนแบ่งเซลล์'] || 0) + salesShareTotal;

    // --- Revenue by promotion (Round 16 item 5) — each รายการโปร line's own
    // `amount`, summed by promotion name across the period's paid records.
    // PromoJSON is only ever non-empty when a record actually used a promo
    // (see saveRecord's usePromo gate), so no extra UsePromo check is needed
    // here — same pattern as the existing byDoctor/bySales aggregations. ---
    var byPromotion = {};
    periodRecords.forEach(function (r) {
      parseLineItems_(r.PromoJSON).forEach(function (p) {
        var name = p.name || 'ไม่ระบุ';
        byPromotion[name] = (byPromotion[name] || 0) + (Number(p.amount) || 0);
      });
    });

    Object.keys(arch.promo).forEach(function (k) { byPromotion[k] = (byPromotion[k] || 0) + arch.promo[k]; });

    function toChartArray(map) {
      return Object.keys(map).map(function (k) { return { label: k, value: map[k] }; }).sort(function (a, b) { return b.value - a.value; });
    }

    var result = {
      period: { from: dateFrom, to: dateTo },
      stats: {
        totalRevenue: totalRevenue, totalExpense: totalExpense, profit: profit, profitPct: profitPct,
        customerCount: customerCount,
        customerRevenue: round2_(customerRevenue), salesIncome: round2_(salesIncome), // the two parts of totalRevenue
        doctorShare: round2_(totalDoctorShare), salesShare: round2_(salesShareTotal),  // expenses, with ค่าใช้จ่าย + จัดซื้อ
        avgPerPatient: cur.avgPerPatient
      },
      prevPeriod: { from: prevFrom, to: prevTo },
      prevStats: { totalRevenue: prev.totalRevenue, totalExpense: prev.totalExpense, profit: prev.profit, profitPct: prev.profitPct, customerCount: prev.customerCount, avgPerPatient: prev.avgPerPatient },
      series: dashSeries_(dateFrom, dateTo, src),
      paymentMix: toChartArray(dashPaymentMix_(periodRecords)),
      monthlyTrend: monthlyTrend,
      revenueByType: toChartArray(byRevenueType),
      doctorRevenue: toChartArray(byDoctor),
      salesRevenue: toChartArray(bySales),
      expenseByCategory: toChartArray(byExpenseCat),
      promoRevenue: toChartArray(byPromotion)
    };
    try { cache.put(cacheKey, JSON.stringify(result), CONFIG.CACHE.DASH_TTL); } catch (e) { /* too large for cache (very wide monthlyTrend/chart data) — still return live data */ }
    return { ok: true, data: result };
  });
}

/* ======================================================================
   DRIVE — resumable chunk upload (large files, e.g. patient photos)
   Client flow:
     1. startResumableUpload(token, opts) -> {sessionUrl, fileName}
     2. uploadFileChunk(token, sessionUrl, base64Chunk, rangeStart, rangeEnd, totalSize)
        repeatedly for each chunk (e.g. 4MB slices) until {done:true, fileId}.
   The OAuth token never reaches the client — every PUT is proxied through
   this server function, which is what makes it safe to expose publicly.
   ====================================================================== */

function guessExtension_(mimeType) {
  var map = { 'image/jpeg': '.jpg', 'image/jpg': '.jpg', 'image/png': '.png', 'image/webp': '.webp', 'application/pdf': '.pdf' };
  return map[mimeType] || '';
}

/** opts: {kind:'photo'|'login-image'|'other', patientId, patientName, fileName, mimeType, fileSize} */
function startResumableUpload(token, opts) {
  return safeCall_(function () {
    var ADMIN_ONLY_KINDS = { 'login-image': 1, 'logo': 1 };
    var session = requireAuth_(token, opts && ADMIN_ONLY_KINDS[opts.kind] ? 'admin' : 'staff');
    opts = opts || {};
    if (!opts.mimeType) throw ValidationError_('ไม่พบชนิดไฟล์');
    var folder, fileName;
    if (opts.kind === 'photo') {
      requireFields_(opts, { patientId: 'รหัสคนไข้', patientName: 'ชื่อคนไข้' });
      folder = getPhotosFolder_();
      // Round 17 item 3: "Customer_<ID>_<Name>" (was "<ID>-<Name>").
      fileName = 'Customer_' + opts.patientId + '_' + opts.patientName + guessExtension_(opts.mimeType);
    } else if (opts.kind === 'login-image') {
      folder = getPhotosFolder_();
      fileName = 'login-image-' + new Date().getTime() + guessExtension_(opts.mimeType);
    } else if (opts.kind === 'logo') {
      folder = getPhotosFolder_();
      fileName = 'logo-' + new Date().getTime() + guessExtension_(opts.mimeType);
    } else if (opts.kind === 'opd-photo') {
      // Round 14 item 1.7 — treatment-record OPD photo. recordId may be
      // 'TEMP' if the record hasn't been saved yet (same pattern as a new
      // patient's photo upload before the patient has an ID).
      // Round 17 item 2: filename is now "opd_<yyyyMMdd>_<recordId>" (was
      // "opd-<recordId>-<timestamp>"), and the file is saved into a
      // Year/Month/Day folder chain (getOpdPhotoDayFolder_) instead of the
      // flat Photos folder — both keyed off the treatment record's own date
      // (opts.date, the modal's "วันที่" field), not today's date, so a
      // backdated record files under the day it's actually for. Falls back
      // to today if the date is missing/unparseable (e.g. a very old client
      // build that doesn't send it yet).
      var opdDate = opts.date ? new Date(opts.date) : new Date();
      if (isNaN(opdDate.getTime())) opdDate = new Date();
      var opdYmd = Utilities.formatDate(opdDate, Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyyMMdd');
      folder = getOpdPhotoDayFolder_(opdDate);
      fileName = 'opd_' + opdYmd + '_' + (opts.recordId || 'TEMP') + guessExtension_(opts.mimeType);
    } else if (opts.kind === 'withdraw-photo') {
      // รูปยาที่เบิก (จัดยา-เบิกยา) — same Year/Month/Day folders as the OPD photos, named after the withdrawal's date.
      var wdDate = opts.date ? new Date(opts.date) : new Date();
      if (isNaN(wdDate.getTime())) wdDate = new Date();
      folder = getOpdPhotoDayFolder_(wdDate);
      fileName = 'med_' + Utilities.formatDate(wdDate, Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyyMMdd') + '_' + (opts.patientName || 'patient') + '_' + new Date().getTime() + guessExtension_(opts.mimeType);
    } else {
      folder = getPhotosFolder_();
      fileName = opts.fileName || ('upload-' + Utilities.getUuid());
    }
    var url = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true';
    var metadata = { name: fileName, parents: [folder.getId()] };
    var resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json; charset=UTF-8',
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
        'X-Upload-Content-Type': opts.mimeType,
        'X-Upload-Content-Length': String(opts.fileSize || '')
      },
      payload: JSON.stringify(metadata),
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) throw new Error('เริ่มต้นอัปโหลดไม่สำเร็จ: ' + resp.getContentText());
    var headers = resp.getHeaders();
    var sessionUrl = headers['Location'] || headers['location'];
    writeAudit_(session, 'UPLOAD_START', 'Drive', fileName, opts.kind || '');
    return { ok: true, data: { sessionUrl: sessionUrl, fileName: fileName } };
  });
}

/** base64Chunk: one slice of the file, base64-encoded. rangeStart/rangeEnd are 0-based byte offsets (inclusive). */
function uploadFileChunk(token, sessionUrl, base64Chunk, rangeStart, rangeEnd, totalSize) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    if (!sessionUrl) throw ValidationError_('ไม่พบ session การอัปโหลด');
    var bytes = Utilities.base64Decode(base64Chunk);
    var resp = UrlFetchApp.fetch(sessionUrl, {
      method: 'put',
      headers: { 'Content-Range': 'bytes ' + rangeStart + '-' + rangeEnd + '/' + totalSize },
      payload: bytes,
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code === 200 || code === 201) {
      var fileInfo = JSON.parse(resp.getContentText());
      return { ok: true, data: { done: true, fileId: fileInfo.id, fileName: fileInfo.name } };
    }
    if (code === 308) return { ok: true, data: { done: false } }; // "Resume Incomplete" — chunk accepted, keep going
    throw new Error('อัปโหลดไม่สำเร็จ (code ' + code + '): ' + resp.getContentText());
  });
}

function ensureFileViewable_(fileId) {
  var file = DriveApp.getFileById(fileId);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* domain policy may forbid; ignore */ }
  return file;
}

/**
 * Returns a photo as an inline base64 data: URI instead of a public Drive
 * link. This is deliberate: `uc?export=view` links only render for a
 * viewer if the file is actually shared "Anyone with the link" — and
 * ensureFileViewable_()'s setSharing() call silently no-ops under a
 * Google Workspace domain policy that restricts external sharing (common
 * in real clinics), which was making uploaded photos fail to display for
 * any staff member who isn't the file's owner even though the upload
 * itself succeeded. Fetching the blob server-side and inlining it sidesteps
 * Drive sharing entirely — it works purely off the deploying account's own
 * Drive access (Execute as: Me), regardless of link-sharing settings.
 * Trade-off: no browser caching across requests and a ~33% base64 size
 * overhead, acceptable for clinic-sized patient photos.
 */
function getPhotoUrl(token, fileId) {
  return safeCall_(function () {
    requireAuth_(token, 'staff');
    if (!fileId) return { ok: true, data: '' };
    var blob = DriveApp.getFileById(fileId).getBlob();
    return { ok: true, data: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
  });
}

/**
 * The login screen's custom image, asked by the login screen itself — no session token (the visitor is not logged in yet;
 * the image used to be inlined in every page). knownId: the Drive file the browser already keeps (localStorage); when it is
 * still the one, only {id} comes back. The file id and the image (base64 data: URI, for the same reason as getPhotoUrl above)
 * are kept in CacheService, so most calls touch neither the sheet nor Drive; setClinicImage_/removeClinicImage_ drop the id.
 * A failure is ok:false — the browser then keeps what it has.
 */
var LOGIN_IMG_ID_KEY_ = 'LOGIN_IMG_ID';
function getLoginImage(knownId) {
  try {
    var cache = CacheService.getScriptCache();
    var id = cache.get(LOGIN_IMG_ID_KEY_);
    if (id === null) {
      var row = getRows_(getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS)).filter(function (r) { return r.Key === 'loginImageFileId'; })[0];
      id = row && row.Value ? String(row.Value) : '';
      cache.put(LOGIN_IMG_ID_KEY_, id, CONFIG.CACHE.LITE_TTL);
    }
    if (!id || id === knownId) return { ok: true, data: { id: id } };
    var parts = cacheGetChunked_('LOGIN_IMG_' + id), url = parts ? parts.join('') : '';
    if (!url) {
      var blob = DriveApp.getFileById(id).getBlob();
      url = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
      var pieces = [];
      for (var i = 0; i < url.length; i += 60000) pieces.push(url.slice(i, i + 60000)); // one piece per cache value (100KB cap)
      cachePutChunked_('LOGIN_IMG_' + id, pieces, CONFIG.CACHE.LITE_TTL);
    }
    return { ok: true, data: { id: id, url: url } };
  } catch (e) {
    return { ok: false, message: String(e && e.message || e) };
  }
}

/**
 * Shared admin-only "replace an image stored as a ClinicSettings key/value
 * pair" logic — used for both the login-screen image and the clinic logo.
 * Trashes the previous Drive file (if any) so replacing an image doesn't
 * leave orphaned files behind, and returns the new file as an inline
 * base64 data: URI (see getPhotoUrl's comment above for why — this used to
 * return a public `uc?export=view` link here specifically, which is the
 * same fragile-under-Workspace-sharing-policy pattern that was fixed
 * everywhere else in Round 4; fixed here too for consistency).
 */
function setClinicImage_(token, key, fileId) {
  var session = requireAuth_(token, 'admin');
  if (!fileId) throw ValidationError_('ไม่พบไฟล์ที่อัปโหลด');
  var sheet = getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS);
  var rows = getRows_(sheet);
  var existing = rows.filter(function (r) { return r.Key === key; })[0];
  var oldFileId = existing ? existing.Value : '';
  if (existing) updateRowByIndex_(sheet, CONFIG.HEADERS.ClinicSettings, existing._row, { Key: key, Value: fileId });
  else appendRow_(sheet, CONFIG.HEADERS.ClinicSettings, { Key: key, Value: fileId });
  if (oldFileId && oldFileId !== fileId) {
    try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (e) { /* ignore — old file may already be gone */ }
  }
  var blob = DriveApp.getFileById(fileId).getBlob();
  writeAudit_(session, 'UPDATE', 'ClinicSettings', key, fileId);
  invalidateMasterCache_();
  CacheService.getScriptCache().remove(LOGIN_IMG_ID_KEY_); // getLoginImage reads the new file id
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}
/** Admin-only: removes an image stored as a ClinicSettings key/value pair. */
function removeClinicImage_(token, key) {
  var session = requireAuth_(token, 'admin');
  var sheet = getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS);
  var rows = getRows_(sheet);
  var existing = rows.filter(function (r) { return r.Key === key; })[0];
  if (existing) {
    try { DriveApp.getFileById(existing.Value).setTrashed(true); } catch (e) { /* ignore */ }
    deleteRowByIndex_(sheet, existing._row);
  }
  writeAudit_(session, 'DELETE', 'ClinicSettings', key, '');
  invalidateMasterCache_();
  CacheService.getScriptCache().remove(LOGIN_IMG_ID_KEY_);
}

/** Admin-only: sets (or replaces) the login screen's custom image, trashing the previous Drive file if any. */
function setLoginImage(token, fileId) {
  return safeCall_(function () {
    var url = setClinicImage_(token, 'loginImageFileId', fileId);
    return { ok: true, data: { url: url } };
  });
}

/** Admin-only: removes the login screen's custom image (falls back to the default look). */
function removeLoginImage(token) {
  return safeCall_(function () {
    removeClinicImage_(token, 'loginImageFileId');
    return { ok: true };
  });
}

/** Admin-only: sets (or replaces) the clinic logo — shown in the sidebar and on printed receipts. */
function setLogo(token, fileId) {
  return safeCall_(function () {
    var url = setClinicImage_(token, 'logoFileId', fileId);
    return { ok: true, data: { url: url } };
  });
}

/** Admin-only: removes the clinic logo. */
function removeLogo(token) {
  return safeCall_(function () {
    removeClinicImage_(token, 'logoFileId');
    return { ok: true };
  });
}

/* ======================================================================
   DEMO DATA — clearAllData() empties the business data; seedDemoData()
   clears and then fills every sheet with sample data in the current format
   (stock types/prices, StockLog history, treatment records with เบิกยา/ฝาก/
   ใช้ยาฝาก lines, MedDeposits, เบิกยาคลีนิค, purchase orders linked to stock).
   Both are admin-only from the client, or run them from the Apps Script
   editor with no arguments. Never touched: the Staff sheet (login
   accounts), its STAFF counter, and ClinicSettings (company info + logo).
   ====================================================================== */

/** Empties every data row (values and formats — so no stale date formats linger); the header row is kept. */
function clearSheetData_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clear();
}

/** Every sheet except Staff and ClinicSettings, plus all counters except STAFF. */
function clearBusinessData_() {
  var keep = {};
  keep[CONFIG.SHEETS.STAFF] = true;
  keep[CONFIG.SHEETS.CLINIC_SETTINGS] = true;
  keep[CONFIG.SHEETS.COUNTERS] = true;
  Object.keys(CONFIG.SHEETS).forEach(function (key) {
    var name = CONFIG.SHEETS[key];
    if (!keep[name]) clearSheetData_(getSheet_(name));
  });
  // Counters: keep STAFF so new staff ids never collide with existing accounts.
  var counters = getSheet_(CONFIG.SHEETS.COUNTERS);
  var staffSeq = getRows_(counters).filter(function (r) { return r.Key === 'STAFF'; })[0];
  clearSheetData_(counters);
  if (staffSeq) appendRow_(counters, CONFIG.HEADERS.Counters, { Key: 'STAFF', LastSeq: staffSeq.LastSeq });
  invalidateMasterCache_();
  invalidatePatientsLiteCache_();
  invalidateStockLiteCache_();
  bumpDashboardCacheVersion_();
}

function clearAllData(token) {
  return safeCall_(function () {
    if (token) requireAuth_(token, 'admin');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      clearBusinessData_();
      return { ok: true, message: 'ล้างข้อมูลเรียบร้อยแล้ว (เก็บบัญชีผู้ใช้และข้อมูลบริษัทไว้)' };
    } finally {
      lock.releaseLock();
    }
  });
}

/* ======================================================================
   นำเข้าข้อมูลเดิม (CSV) + ลบข้อมูลตัวอย่าง — admin only (ตั้งค่าคลินิก > นำเข้า / ลบข้อมูลตัวอย่าง)
   The browser parses the CSV and sends rows {line, ...}; each importer checks EVERY row first
   (dryRun:true stops there) and writes nothing unless all rows are good, so a half-wrong file never half-loads.
   Order: คนไข้ -> บันทึกการรักษา -> ประวัติจัดยา-เบิกยา (a withdrawal joins the paid visit of the same
   patient and day, else it gets a visit of its own). Imported history never moves Stock — stock is set
   with อัพเดตสต๊อก. Imported visits are paid / เสร็จสิ้น, with the doctor and sales shares worked out the
   same way as a saved visit (recomputeDoctorDayShares_ included).
   ====================================================================== */

var CSV_IMPORT_MAX_ROWS_ = 5000;
var CSV_PAY_METHODS_ = ['เงินสด', 'โอนเงิน', 'บัตรเครดิต'];
var CSV_NOTE_ = 'นำเข้าจาก CSV';

/** A date cell as yyyy-mm-dd (ค.ศ.): yyyy-mm-dd, yyyy/mm/dd or dd/mm/yyyy (also - or .); a พ.ศ. year becomes ค.ศ. '' = blank, null = not a real date. */
function csvDate_(v) {
  var str = String(v == null ? '' : v).trim();
  if (!str) return '';
  var y, m, d, a;
  if ((a = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/.exec(str))) { y = +a[1]; m = +a[2]; d = +a[3]; }
  else if ((a = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/.exec(str))) { d = +a[1]; m = +a[2]; y = +a[3]; }
  else return null;
  if (y >= 2400) y -= 543;
  var t = new Date(Date.UTC(y, m - 1, d));
  if (y < 1900 || t.getUTCFullYear() !== y || t.getUTCMonth() !== m - 1 || t.getUTCDate() !== d) return null;
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}
/** Digits only; Excel drops a leading 0, so 9 digits not starting with 0 get it back. */
function csvPhone_(v) {
  var p = normalizePhone_(v);
  if (p.length === 9 && p.charAt(0) !== '0') p = '0' + p;
  return p;
}
function csvTrim_(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }
function csvKey_(v) { return csvTrim_(v).toLowerCase(); }
/** '' = blank, null = not a number >= 0. */
function csvNum_(v) {
  var t = csvTrim_(v).replace(/,/g, '');
  if (!t) return '';
  var n = Number(t);
  return isNaN(n) || n < 0 ? null : n;
}
function csvGender_(v) {
  var g = csvKey_(v);
  if (!g) return '';
  if (g === 'หญิง' || g === 'female' || g === 'f' || g === 'ผู้หญิง') return 'female';
  if (g === 'ชาย' || g === 'male' || g === 'm' || g === 'ผู้ชาย') return 'male';
  if (g === 'อื่นๆ' || g === 'อื่น ๆ' || g === 'other') return 'other';
  return null;
}

/** The rows of an import call (admin, size-checked). */
function csvRows_(payload) {
  var rows = payload && Array.isArray(payload.rows) ? payload.rows : [];
  if (!rows.length) throw ValidationError_('ไม่พบข้อมูลในไฟล์ CSV');
  if (rows.length > CSV_IMPORT_MAX_ROWS_) throw ValidationError_('ไฟล์ใหญ่เกินไป (สูงสุด ' + CSV_IMPORT_MAX_ROWS_ + ' แถวต่อครั้ง) — แบ่งเป็นหลายไฟล์');
  return rows;
}
/** The reply of an import: nothing is written when there are errors or dryRun. */
function csvResult_(errs, ok, extra) {
  var data = { ok: errs.length === 0, imported: errs.length === 0 && !ok.dryRun, count: ok.count, errors: errs.slice(0, 60), totalErrors: errs.length };
  Object.keys(extra || {}).forEach(function (k) { data[k] = extra[k]; });
  return { ok: true, data: data };
}

/** Patients by เลข HN / by เบอร์โทร, for matching a CSV row to a patient. */
function csvPatientIndex_() {
  var idx = { byHn: {}, byPhone: {} };
  getRows_(getSheet_(CONFIG.SHEETS.PATIENTS)).forEach(function (p) {
    var hn = csvKey_(p.HN);
    if (hn) idx.byHn[hn] = p;
    var ph = normalizePhone_(p.Phone);
    if (ph) (idx.byPhone[ph] = idx.byPhone[ph] || []).push(p);
  });
  return idx;
}
/** {p} or {error}: by HN first, else by a phone that belongs to one patient. */
function csvFindPatient_(idx, hn, phone) {
  var h = csvKey_(hn);
  if (h) return idx.byHn[h] ? { p: idx.byHn[h] } : { error: 'ไม่พบคนไข้ HN ' + csvTrim_(hn) + ' — นำเข้าข้อมูลคนไข้ก่อน' };
  var ph = csvPhone_(phone);
  if (!ph) return { error: 'ไม่มี HN หรือเบอร์โทรของคนไข้' };
  var list = idx.byPhone[ph] || [];
  if (list.length === 1) return { p: list[0] };
  return { error: list.length ? 'เบอร์โทร ' + ph + ' ตรงกับคนไข้หลายคน — ระบุ HN' : 'ไม่พบคนไข้ที่เบอร์โทร ' + ph + ' — ระบุ HN หรือนำเข้าข้อมูลคนไข้ก่อน' };
}

/* ---- 1. ข้อมูลคนไข้ — rows {line, hn, firstName, lastName, nickname, phone, dob, gender, email, joined} ---- */
function importPatientsCsv(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var rows = csvRows_(payload), dryRun = !!payload.dryRun;
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    beginWriteScope_();
    try {
      var sheet = getSheet_(CONFIG.SHEETS.PATIENTS);
      var taken = {};
      getRows_(sheet).forEach(function (p) { var h = csvKey_(p.HN); if (h) taken[h] = 'อยู่ในระบบแล้ว'; });
      var errs = [], out = [];
      rows.forEach(function (r) {
        var bad = function (m) { errs.push({ line: r.line, message: m }); };
        var first = csvTrim_(r.firstName), last = csvTrim_(r.lastName), phone = csvPhone_(r.phone);
        if (!first) return bad('ไม่มีชื่อ');
        if (!last) return bad('ไม่มีนามสกุล');
        if (phone.length < 9 || phone.length > 10) return bad('เบอร์โทรไม่ถูกต้อง (9-10 หลัก): ' + csvTrim_(r.phone));
        var hn = csvTrim_(r.hn);
        if (hn && taken[hn.toLowerCase()]) return bad('เลข HN ' + hn + ' ซ้ำ (' + taken[hn.toLowerCase()] + ')');
        var dob = csvDate_(r.dob), joined = csvDate_(r.joined), gender = csvGender_(r.gender);
        if (dob === null) return bad('วันเกิดไม่ถูกต้อง (ค.ศ. ปปปป-ดด-วว): ' + csvTrim_(r.dob));
        if (joined === null) return bad('วันที่เป็นลูกค้าไม่ถูกต้อง (ค.ศ. ปปปป-ดด-วว): ' + csvTrim_(r.joined));
        if (gender === null) return bad('เพศไม่ถูกต้อง (หญิง / ชาย / อื่นๆ): ' + csvTrim_(r.gender));
        if (hn) taken[hn.toLowerCase()] = 'ซ้ำในไฟล์ (แถวที่ ' + r.line + ')';
        out.push({ HN: hn, FirstName: first, LastName: last, Nickname: csvTrim_(r.nickname), Phone: phone, DOB: dob, Gender: gender, Email: csvTrim_(r.email), PhotoFileId: '', JoinedDate: joined || todayStr_() });
      });
      var res = csvResult_(errs, { dryRun: dryRun, count: out.length });
      if (errs.length || dryRun) return res;
      var ids = nextSeqBlock_('PATIENT', out.length, 5), now = nowStr_();
      out.forEach(function (o, i) { o.ID = 'P' + ids[i]; o.CreatedAt = now; o.UpdatedAt = now; });
      appendRows_(sheet, CONFIG.HEADERS.Patients, out);
      writeAudit_(session, 'IMPORT', 'Patients', '', out.length + ' คน');
      invalidatePatientsLiteCache_();
      return res;
    } finally {
      endWriteScope_();
      lock.releaseLock();
    }
  });
}

/* ---- 3. บันทึกการรักษา — rows {line, ref, date, hn, phone, doctor, procedure, amount, sales, payment, detail, receiptNo, otherLabel, otherAmount} ----
   Rows with the same ref are ONE visit (one หัตถการ per row, each with its แพทย์); a row without a ref is a visit of its own. */
function importRecordsCsv(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var rows = csvRows_(payload), dryRun = !!payload.dryRun;
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    beginWriteScope_();
    try {
      var idx = csvPatientIndex_();
      var byName = function (sheetName, nameCol) { var m = {}; getRows_(getSheet_(sheetName)).forEach(function (r) { m[csvKey_(r[nameCol])] = r; }); return m; };
      var doctors = byName(CONFIG.SHEETS.DOCTORS, 'Name'), sales = byName(CONFIG.SHEETS.SALES, 'Name'), procs = byName(CONFIG.SHEETS.PROCEDURES, 'Name');
      var doctorById = {};
      Object.keys(doctors).forEach(function (k) { doctorById[doctors[k].DoctorID] = doctors[k]; });
      var recSheet = getSheet_(CONFIG.SHEETS.RECORDS);
      var receiptTaken = {};
      getRows_(recSheet).forEach(function (r) { if (r.ReceiptNo) receiptTaken[String(r.ReceiptNo).toLowerCase()] = true; });

      var errs = [], groups = [], byRef = {};
      rows.forEach(function (r) {
        var key = csvTrim_(r.ref) ? 'ref:' + csvKey_(r.ref) : 'line:' + r.line;
        if (!byRef[key]) { byRef[key] = { key: key, rows: [] }; groups.push(byRef[key]); }
        byRef[key].rows.push(r);
      });

      var plan = [];
      groups.forEach(function (g) {
        var head = g.rows[0], bad = function (line, m) { errs.push({ line: line, message: m }); };
        var before = errs.length;
        var date = csvDate_(head.date);
        if (!date) { bad(head.line, date === null ? 'วันที่ไม่ถูกต้อง (ค.ศ. ปปปป-ดด-วว): ' + csvTrim_(head.date) : 'ไม่มีวันที่'); return; }
        var found = csvFindPatient_(idx, head.hn, head.phone);
        if (found.error) { bad(head.line, found.error); return; }
        var patient = found.p, salesRow = null, payment = '', detail = '', receiptNo = '', otherLabel = '', otherAmount = 0, lines = [];
        g.rows.forEach(function (r) {
          if (csvTrim_(r.date) && csvDate_(r.date) !== date) bad(r.line, 'วันที่ไม่ตรงกับแถวอื่นของเลขอ้างอิงเดียวกัน'); // later rows of a visit may leave date / HN blank
          if (csvTrim_(r.hn) || csvTrim_(r.phone)) {
            var f2 = csvFindPatient_(idx, r.hn, r.phone);
            if (f2.error || f2.p.ID !== patient.ID) bad(r.line, f2.error || 'คนไข้ไม่ตรงกับแถวอื่นของเลขอ้างอิงเดียวกัน');
          }
          var doc = doctors[csvKey_(r.doctor)];
          if (!csvTrim_(r.doctor)) bad(r.line, 'ไม่มีชื่อแพทย์');
          else if (!doc) bad(r.line, 'ไม่พบแพทย์ "' + csvTrim_(r.doctor) + '" ในตั้งค่า (ต้องสะกดตรงกับชื่อแพทย์ในระบบ)');
          var procName = csvTrim_(r.procedure);
          if (!procName) bad(r.line, 'ไม่มีชื่อหัตถการ');
          var amount = csvNum_(r.amount);
          if (amount === '' || amount === null) bad(r.line, 'จำนวนเงินหัตถการไม่ถูกต้อง: ' + csvTrim_(r.amount));
          if (csvTrim_(r.sales)) {
            var sr = sales[csvKey_(r.sales)];
            if (!sr) bad(r.line, 'ไม่พบเซลล์ "' + csvTrim_(r.sales) + '" ในตั้งค่า');
            else if (salesRow && salesRow.SalesID !== sr.SalesID) bad(r.line, 'เซลล์ไม่ตรงกับแถวอื่นของเลขอ้างอิงเดียวกัน');
            else salesRow = sr;
          }
          if (csvTrim_(r.payment) && !payment) { payment = csvTrim_(r.payment); if (CSV_PAY_METHODS_.indexOf(payment) < 0) bad(r.line, 'วิธีชำระเงินต้องเป็น ' + CSV_PAY_METHODS_.join(' / ') + ': ' + payment); }
          if (!detail) detail = csvTrim_(r.detail);
          if (!receiptNo) receiptNo = csvTrim_(r.receiptNo);
          var oa = csvNum_(r.otherAmount);
          if (oa === null) bad(r.line, 'จำนวนเงินอื่นๆ ไม่ถูกต้อง: ' + csvTrim_(r.otherAmount));
          else if (oa && !otherAmount) { otherAmount = oa; otherLabel = csvTrim_(r.otherLabel) || 'อื่นๆ'; }
          var p = procName ? procs[csvKey_(procName)] : null;
          if (doc && procName && typeof amount === 'number') lines.push({ procId: p ? p.ProcID : '', name: p ? p.Name : procName, price: p ? Number(p.Price) || 0 : amount, amount: amount, doctorId: doc.DoctorID, detail: '' });
        });
        if (receiptNo) {
          if (receiptTaken[receiptNo.toLowerCase()]) bad(head.line, 'เลขที่ใบเสร็จ ' + receiptNo + ' ซ้ำ');
          else receiptTaken[receiptNo.toLowerCase()] = true;
        }
        if (errs.length === before) plan.push({ date: date, patient: patient, sales: salesRow, payment: payment || CSV_PAY_METHODS_[0], detail: detail, receiptNo: receiptNo, otherLabel: otherLabel, otherAmount: otherAmount, lines: lines });
      });

      var res = csvResult_(errs, { dryRun: dryRun, count: plan.length }, { lines: rows.length });
      if (errs.length || dryRun) return res;

      var ids = nextSeqBlock_('RECORD', plan.length, 6), now = nowStr_(), objs = [], dayKeys = {};
      plan.forEach(function (v, i) {
        var amount = round2_(v.lines.reduce(function (sum, l) { return sum + l.amount; }, 0));
        var salesPct = v.sales ? Number(v.sales.CommissionRate) || 0 : 0;
        var obj = {
          RID: 'R' + ids[i], Date: v.date, PatientID: v.patient.ID, PatientName: patientFullName_(v.patient), Phone: v.patient.Phone, ServiceCategory: '', Detail: v.detail,
          SalesID: v.sales ? v.sales.SalesID : '', SalesName: v.sales ? v.sales.Name : '', PaymentMethod: v.payment, SuppliesJSON: '[]', UseCanula: 'FALSE', CanulaAmount: 0, CanulaJSON: '[]',
          Amount: amount, Status: 'paid', ReceiptNo: v.receiptNo, Note: CSV_NOTE_, CreatedBy: session.username, CreatedAt: now, UpdatedAt: now,
          OtherAmount: v.otherAmount, SalesCommissionPct: salesPct, SalesShare: round2_(amount * salesPct / 100), VisitStatus: 'completed',
          UsePromo: 'FALSE', PromoJSON: '[]', PromoAmount: 0, UseMedicine: 'FALSE', MedicineJSON: '[]', MedicineAmount: 0, UseOralMed: 'FALSE', OralMedJSON: '[]', OralMedAmount: 0,
          UseOther: v.otherAmount ? 'TRUE' : 'FALSE', OtherItemsJSON: JSON.stringify(v.otherAmount ? [{ label: v.otherLabel, amount: v.otherAmount }] : []), SupplierPayAmount: v.otherAmount,
          OpdImageFileId: '', UseSupplies: 'FALSE', UseOwnMed: 'FALSE', OwnMedJSON: '[]', UseDepositUse: 'FALSE', DepositUseJSON: '[]', UseMessenger: 'FALSE', MessengerJSON: '[]',
          StockApplied: 'FALSE', UseProcedure: 'TRUE', ProcedureJSON: JSON.stringify(v.lines), WithdrawJSON: '[]'
        };
        applyDoctorShares_(obj, buildDoctorShares_(v.lines.map(function (l) { return { doctorId: l.doctorId, base: l.amount }; }), doctorById));
        v.lines.forEach(function (l) { dayKeys[l.doctorId + '|' + v.date] = [l.doctorId, v.date]; });
        objs.push(obj);
      });
      appendRows_(recSheet, CONFIG.HEADERS.Records, objs);
      // the doctor's daily minimum (a top-up lands on the day's last visit), exactly as for a saved visit
      beginWriteScope_();
      var all = getRows_(recSheet);
      Object.keys(dayKeys).forEach(function (k) { recomputeDoctorDayShares_(dayKeys[k][0], dayKeys[k][1], all); });
      writeAudit_(session, 'IMPORT', 'Records', '', objs.length + ' ครั้ง (' + rows.length + ' แถว)');
      bumpDashboardCacheVersion_();
      return res;
    } finally {
      endWriteScope_();
      lock.releaseLock();
    }
  });
}

/* ---- 2. ประวัติการจัดยา-เบิกยา — rows {line, date, hn, phone, sales, item, qty, cost, note} ---- */
function importWithdrawalsCsv(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    var rows = csvRows_(payload), dryRun = !!payload.dryRun;
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    beginWriteScope_();
    try {
      var idx = csvPatientIndex_();
      var sales = {}, meds = {};
      getRows_(getSheet_(CONFIG.SHEETS.SALES)).forEach(function (r) { sales[csvKey_(r.Name)] = r; });
      getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (r) { if (stockTypeOf_(r) === 'medicine') meds[csvKey_(r.Name)] = r; });
      var recSheet = getSheet_(CONFIG.SHEETS.RECORDS);
      var paidByDay = {}; // patientId|date -> the first paid visit (an imported or older one)
      getRows_(recSheet).filter(function (r) { return r.Status === 'paid'; })
        .sort(function (a, b) { return String(a.CreatedAt).localeCompare(String(b.CreatedAt)); })
        .forEach(function (r) { var k = r.PatientID + '|' + dateStr_(r.Date); if (!paidByDay[k]) paidByDay[k] = r; });

      var errs = [], groups = [], byKey = {};
      rows.forEach(function (r) {
        var bad = function (m) { errs.push({ line: r.line, message: m }); };
        var date = csvDate_(r.date);
        if (!date) return bad(date === null ? 'วันที่ไม่ถูกต้อง (ค.ศ. ปปปป-ดด-วว): ' + csvTrim_(r.date) : 'ไม่มีวันที่');
        var found = csvFindPatient_(idx, r.hn, r.phone);
        if (found.error) return bad(found.error);
        var sr = sales[csvKey_(r.sales)];
        if (!csvTrim_(r.sales)) return bad('ไม่มีชื่อเซลล์');
        if (!sr) return bad('ไม่พบเซลล์ "' + csvTrim_(r.sales) + '" ในตั้งค่า');
        var item = meds[csvKey_(r.item)];
        if (!csvTrim_(r.item)) return bad('ไม่มีชื่อยา');
        if (!item) return bad('ไม่พบยา "' + csvTrim_(r.item) + '" ในรายการยาสต๊อกคลีนิค — เพิ่มยาในสต๊อกก่อน');
        var qty = csvNum_(r.qty);
        if (qty === '' || qty === null || qty <= 0) return bad('จำนวนต้องมากกว่า 0: ' + csvTrim_(r.qty));
        var cost = csvNum_(r.cost);
        if (cost === null) return bad('ราคาทุน/หน่วยไม่ถูกต้อง: ' + csvTrim_(r.cost));
        var key = found.p.ID + '|' + date + '|' + sr.SalesID;
        if (!byKey[key]) { byKey[key] = { patient: found.p, date: date, sales: sr, lines: [] }; groups.push(byKey[key]); }
        byKey[key].lines.push({ item: item, qty: qty, cost: cost === '' ? stockUnitCost_(item) : cost, note: csvTrim_(r.note) });
      });

      var lineCount = groups.reduce(function (n, g) { return n + g.lines.length; }, 0);
      var res = csvResult_(errs, { dryRun: dryRun, count: lineCount }, { visits: groups.length });
      if (errs.length || dryRun) return res;

      var wIds = nextSeqBlock_('WITHDRAW', lineCount, 5), bIds = nextSeqBlock_('WITHDRAW_BATCH', groups.length, 5);
      var newRecs = nextSeqBlock_('RECORD', groups.filter(function (g) { return !paidByDay[g.patient.ID + '|' + g.date]; }).length, 6);
      var wdRows = [], recObjs = [], now = nowStr_(), w = 0;
      groups.forEach(function (g, gi) {
        var existing = paidByDay[g.patient.ID + '|' + g.date], rid = existing ? existing.RID : 'R' + newRecs.shift();
        var items = g.lines.map(function (l) {
          var wid = 'WD' + wIds[w++];
          wdRows.push({
            WithdrawID: wid, Date: g.date, PatientID: g.patient.ID, PatientName: patientFullName_(g.patient), Phone: g.patient.Phone, SalesID: g.sales.SalesID, SalesName: g.sales.Name,
            ItemID: l.item.ItemID, ItemName: l.item.Name, Qty: l.qty, UnitCost: l.cost, Amount: round2_(l.qty * l.cost), Note: l.note || CSV_NOTE_, CreatedBy: session.username, CreatedAt: now,
            BatchID: 'WB' + bIds[gi], RecordID: rid, PhotoFileIds: '[]'
          });
          return { withdrawId: wid, itemId: l.item.ItemID, name: l.item.Name, qtyDispensed: l.qty, qtyUsed: l.qty, qtyDeposit: 0, expiry: '' };
        });
        if (existing) {
          existing.WithdrawJSON = JSON.stringify(parseLineItems_(existing.WithdrawJSON).concat(items)); // chained: a later group of the same visit adds to it
          if (!existing._new) updateRowByIndex_(recSheet, CONFIG.HEADERS.Records, existing._row, Object.assign({}, existing, { UpdatedAt: now }));
        } else {
          var rec = {
            RID: rid, Date: g.date, PatientID: g.patient.ID, PatientName: patientFullName_(g.patient), Phone: g.patient.Phone, Detail: 'ประวัติจัดยา-เบิกยา (นำเข้า)',
            SalesID: g.sales.SalesID, SalesName: g.sales.Name, Status: 'paid', PaymentMethod: '', ReceiptNo: '', Note: CSV_NOTE_, CreatedBy: session.username, CreatedAt: now, UpdatedAt: now,
            SalesCommissionPct: Number(g.sales.CommissionRate) || 0, SalesShare: 0, VisitStatus: 'completed', StockApplied: 'FALSE', WithdrawJSON: JSON.stringify(items)
          };
          applyDoctorShares_(rec, []);
          recObjs.push(rec);
          rec._new = true;
          paidByDay[g.patient.ID + '|' + g.date] = rec; // a later group of the same patient and day joins it
        }
      });
      appendRows_(getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS), CONFIG.HEADERS.MedWithdrawals, wdRows);
      appendRows_(recSheet, CONFIG.HEADERS.Records, recObjs);
      writeAudit_(session, 'IMPORT', 'MedWithdrawals', '', wdRows.length + ' รายการ');
      bumpDashboardCacheVersion_();
      return res;
    } finally {
      endWriteScope_();
      lock.releaseLock();
    }
  });
}

/* ---- ลบข้อมูลตัวอย่าง: empties the business data (like clearAllData), after the admin types username + password again ---- */
var CLEAR_SHEET_LABELS_ = [
  ['PATIENTS', 'คนไข้'], ['RECORDS', 'บันทึกการรักษา'], ['MED_WITHDRAWALS', 'จัดยา-เบิกยา'], ['MED_DEPOSITS', 'ยาฝาก'], ['STOCK', 'สินค้าสต๊อก (เวชภัณฑ์ / ยา / ยาทาน)'],
  ['STOCK_LOG', 'ประวัติการเคลื่อนไหวสต๊อก'], ['EXPENSES', 'ค่าใช้จ่าย'], ['ORDERS', 'ใบสั่งซื้อ'], ['ORDER_LINES', 'รายการในใบสั่งซื้อ'], ['DOCTORS', 'แพทย์'], ['SALES', 'เซลล์'],
  ['PROMOTIONS', 'โปรโมชัน'], ['PROCEDURES', 'รายการค่าหัตถการ'], ['CATEGORIES', 'หมวดหมู่'], ['DAILY_SUMMARY', 'สรุปรายวัน'], ['AUDIT_LOG', 'ประวัติการใช้งานระบบ (Audit)']
];
function getClearDataPreview(token) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    var counts = CLEAR_SHEET_LABELS_.map(function (p) {
      var sh = getSheet_(CONFIG.SHEETS[p[0]]);
      return { label: p[1], rows: Math.max(0, sh.getLastRow() - 1) };
    });
    var backups = Math.max(0, getSheet_(CONFIG.SHEETS.BACKUPS).getLastRow() - 1);
    return { ok: true, data: { counts: counts, total: counts.reduce(function (n, c) { return n + c.rows; }, 0), backups: backups } };
  });
}
function clearDemoData(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    payload = payload || {};
    var user = findStaffRow_(getRows_(getSheet_(CONFIG.SHEETS.STAFF)), session.staffId, { username: session.username });
    if (String(payload.username || '').trim().toLowerCase() !== String(user.Username).toLowerCase()) throw ValidationError_('ชื่อผู้ใช้ไม่ตรงกับบัญชีที่ล็อกอินอยู่');
    if (hashPassword_(String(payload.password || ''), user.PasswordSalt) !== user.PasswordHash) throw ValidationError_('รหัสผ่านไม่ถูกต้อง');
    // Sample data is never backed up: a Backups row means real data was archived — this button is not for that system.
    if (getSheet_(CONFIG.SHEETS.BACKUPS).getLastRow() > 1) throw ValidationError_('ระบบนี้เคย Backup ข้อมูลจริงแล้ว — ไม่อนุญาตให้ใช้ฟังก์ชันลบข้อมูลตัวอย่าง');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var before = getClearDataPreview(token).data.total;
      clearBusinessData_();
      writeAudit_(session, 'CLEAR', 'DemoData', '', 'ลบข้อมูลตัวอย่าง ' + before + ' แถว');
      return { ok: true, message: 'ลบข้อมูลตัวอย่างแล้ว (' + before + ' แถว) — เก็บบัญชีผู้ใช้และข้อมูลบริษัทไว้' };
    } finally {
      lock.releaseLock();
    }
  });
}

/* ---- ลบข้อมูลรายการที่สร้างก่อนวันนี้: the transactional rows made before today go; master data (แพทย์ เซลล์ โปรโมชัน หมวดหมู่ หัตถการ สินค้าสต๊อก), accounts and settings stay ---- */
var OLD_DATA_SHEETS_ = [
  ['Patients', 'PATIENTS', 'คนไข้'], ['Records', 'RECORDS', 'บันทึกการรักษา'], ['MedWithdrawals', 'MED_WITHDRAWALS', 'จัดยา-เบิกยา'], ['MedDeposits', 'MED_DEPOSITS', 'ยาฝาก'],
  ['StockLog', 'STOCK_LOG', 'ประวัติการเคลื่อนไหวสต๊อก'], ['Expenses', 'EXPENSES', 'ค่าใช้จ่าย'], ['Orders', 'ORDERS', 'ใบสั่งซื้อ'], ['OrderLines', 'ORDER_LINES', 'รายการในใบสั่งซื้อ'],
  ['AuditLog', 'AUDIT_LOG', 'ประวัติการใช้งานระบบ (Audit)']
];
/** What would go for rows created before `cutoff` (yyyy-MM-dd): {del:{sheet:[rows]}, keep:{sheet:[rows]}}. Reads only. */
function oldDataPlan_(cutoff) {
  var S = CONFIG.SHEETS, rows = {};
  OLD_DATA_SHEETS_.forEach(function (b) { rows[b[0]] = getRows_(getSheet_(S[b[1]])); });
  // "created": the CreatedAt stamp (the row's own Date / Timestamp when it has none); a row with no date at all stays
  var old = function (r, col) { var d = dateStr_(r.CreatedAt) || dateStr_(r[col || 'Date']); return !!d && d < cutoff; };
  var plan = { del: {}, keep: {}, cutoff: cutoff };
  var split = function (name, fn) {
    plan.del[name] = []; plan.keep[name] = [];
    rows[name].forEach(function (r) { (fn(r) ? plan.del[name] : plan.keep[name]).push(r); });
  };
  var rids = {}, goneRid = {};
  rows.Records.forEach(function (r) { rids[r.RID] = true; });
  split('Records', function (r) { var o = old(r); if (o) goneRid[r.RID] = true; return o; });
  // a line / lot follows its record; one without a record (or whose record is gone already) goes when it is old enough
  var byRecord = function (col) { return function (x) { if (x.RecordID && rids[x.RecordID]) return !!goneRid[x.RecordID]; return old(x, col); }; };
  split('MedWithdrawals', byRecord('Date'));
  split('MedDeposits', byRecord('Date'));
  // each item's latest StockLog entry stays: it is the item's balance
  var latest = {};
  rows.StockLog.forEach(function (l) {
    var cur = latest[l.ItemID];
    if (!cur || dateStr_(l.Date) > dateStr_(cur.Date) || (dateStr_(l.Date) === dateStr_(cur.Date) && String(l.CreatedAt) > String(cur.CreatedAt))) latest[l.ItemID] = l;
  });
  split('StockLog', function (l) { return old(l) && latest[l.ItemID] !== l; });
  split('Expenses', function (e) { return old(e); });
  var goneOrder = {};
  split('Orders', function (o) { var m = old(o); if (m) goneOrder[o.PoID] = true; return m; });
  split('OrderLines', function (l) { return !!goneOrder[l.PoID]; });
  split('AuditLog', function (a) { return old(a, 'Timestamp'); });
  // a patient stays while a row that stays still points at them
  var used = {};
  ['Records', 'MedWithdrawals', 'MedDeposits'].forEach(function (n) { plan.keep[n].forEach(function (r) { if (r.PatientID) used[r.PatientID] = true; }); });
  split('Patients', function (p) { return old(p) && !used[p.ID]; });
  return plan;
}
function oldDataCounts_(plan) {
  return OLD_DATA_SHEETS_.map(function (b) { return { label: b[2], rows: plan.del[b[0]].length }; });
}
function getOldDataPreview(token) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    var cutoff = todayStr_(), plan = oldDataPlan_(cutoff);
    var counts = oldDataCounts_(plan);
    var backups = Math.max(0, getSheet_(CONFIG.SHEETS.BACKUPS).getLastRow() - 1);
    return { ok: true, data: { cutoff: cutoff, counts: counts, total: counts.reduce(function (n, c) { return n + c.rows; }, 0), backups: backups } };
  });
}
function deleteOldData(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    payload = payload || {};
    var user = findStaffRow_(getRows_(getSheet_(CONFIG.SHEETS.STAFF)), session.staffId, { username: session.username });
    if (String(payload.username || '').trim().toLowerCase() !== String(user.Username).toLowerCase()) throw ValidationError_('ชื่อผู้ใช้ไม่ตรงกับบัญชีที่ล็อกอินอยู่');
    if (hashPassword_(String(payload.password || ''), user.PasswordSalt) !== user.PasswordHash) throw ValidationError_('รหัสผ่านไม่ถูกต้อง');
    if (getSheet_(CONFIG.SHEETS.BACKUPS).getLastRow() > 1) throw ValidationError_('ระบบนี้เคย Backup ข้อมูลจริงแล้ว — ไม่อนุญาตให้ใช้ฟังก์ชันลบข้อมูลตัวอย่าง');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      var cutoff = todayStr_(), plan = oldDataPlan_(cutoff), total = 0;
      OLD_DATA_SHEETS_.forEach(function (b) { total += plan.del[b[0]].length; });
      if (!total) throw ValidationError_('ไม่มีข้อมูลที่สร้างก่อนวันที่ ' + cutoff + ' ให้ลบ');
      // each sheet is rewritten with only the rows that stay (counters are untouched, so ids are never reused)
      OLD_DATA_SHEETS_.forEach(function (b) {
        if (!plan.del[b[0]].length) return;
        var headers = CONFIG.HEADERS[b[0]], sh = getSheet_(CONFIG.SHEETS[b[1]]);
        var keep = backupValues_(b[0], headers, plan.keep[b[0]]);
        var last = sh.getLastRow();
        if (last > 1) sh.getRange(2, 1, last - 1, headers.length).clearContent();
        if (keep.length) {
          resetNumberFormats_(sh, headers, 2, keep.length);
          backupWriteBlocks_(sh, headers, keep);
        }
      });
      writeAudit_(session, 'CLEAR', 'OldData', '', 'ลบข้อมูลที่สร้างก่อน ' + cutoff + ' · ' + total + ' แถว');
      invalidatePatientsLiteCache_();
      invalidateStockLiteCache_();
      bumpDashboardCacheVersion_();
      return { ok: true, message: 'ลบข้อมูลที่สร้างก่อนวันที่ ' + cutoff + ' แล้ว (' + total + ' แถว)' };
    } finally {
      lock.releaseLock();
    }
  });
}

/** ราคาขาย per unit for `qty` units of a seeded medicine — same tier rule as the record form (largest priced tier <= qty, else the smallest). */
function seedTierPrice_(item, qty) {
  var pick = null, first = null;
  STOCK_PRICE_TIERS.forEach(function (t, i) {
    var p = item.prices[i];
    if (p == null || p === '') return;
    if (first == null) first = p;
    if (t <= qty) pick = p;
  });
  return pick != null ? pick : (first || 0);
}

function seedDemoData(token) {
  return safeCall_(function () {
    if (token) requireAuth_(token, 'admin');
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      clearBusinessData_();
      var tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
      var today = new Date();
      var dayStr = function (daysAgo) { var d = new Date(today.getFullYear(), today.getMonth(), today.getDate()); d.setDate(d.getDate() - daysAgo); return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
      var actor = 'admin';

      // ---- Categories ----
      var catSheet = getSheet_(CONFIG.SHEETS.CATEGORIES);
      var cats = { treatment: ['โบท็อกซ์', 'ฟิลเลอร์', 'เลเซอร์', 'ดูแลผิวหน้า', 'ร้อยไหม'], stock: ['ยาฉีด', 'ยาทา/ยากิน', 'อุปกรณ์ทางการแพทย์', 'วัสดุสิ้นเปลือง'], expense: ['ค่าเช่า', 'ค่าน้ำค่าไฟ', 'เงินเดือนพนักงาน', 'การตลาด', 'ค่าซ่อมบำรุง', 'อื่นๆ'] };
      Object.keys(cats).forEach(function (type) {
        cats[type].forEach(function (name, i) {
          appendRow_(catSheet, CONFIG.HEADERS.Categories, { CategoryID: 'C' + nextSeq_('CATEGORY', 3), Type: type, Name: name, SortOrder: i + 1 });
        });
      });

      // ---- Doctors / Sales / Promotions ----
      var doctors = [
        { name: 'พญ.วลิน ศรีสุข', minAmount: 1500, commissionPct: 15 },
        { name: 'นพ.ธนกร รุ่งเรือง', minAmount: 1200, commissionPct: 12 },
        { name: 'พญ.ปิยะดา แสงทอง', minAmount: 1000, commissionPct: 10 }
      ].map(function (d) {
        d.id = 'D' + nextSeq_('DOCTOR', 3);
        appendRow_(getSheet_(CONFIG.SHEETS.DOCTORS), CONFIG.HEADERS.Doctors, { DoctorID: d.id, Name: d.name, Status: 'active', MinAmount: d.minAmount, CreatedAt: nowStr_(), CommissionPct: d.commissionPct });
        return d;
      });
      var sales = [
        { name: 'คุณอลิสา มั่งมี', commissionRate: 10 },
        { name: 'คุณกิตติ ขายเก่ง', commissionRate: 8 }
      ].map(function (s) {
        s.id = 'SL' + nextSeq_('SALES', 3);
        appendRow_(getSheet_(CONFIG.SHEETS.SALES), CONFIG.HEADERS.Sales, { SalesID: s.id, Name: s.name, Status: 'active', CommissionRate: s.commissionRate, MinAmount: 0, CreatedAt: nowStr_() });
        return s;
      });
      var promos = [
        { name: 'โบท็อกซ์หน้าเรียว 50 ยูนิต', price: 8900, doctorSharePct: 20, status: 'active' },
        { name: 'ฟิลเลอร์ใต้ตา 1 CC', price: 12500, doctorSharePct: 25, status: 'active' },
        { name: 'เลเซอร์กระชับผิวหน้า', price: 4500, doctorSharePct: 15, status: 'active' },
        { name: 'โปรแกรมโปรโมชันเก่า', price: 3000, doctorSharePct: 10, status: 'inactive' }
      ].map(function (p) {
        p.id = 'PM' + nextSeq_('PROMO', 3);
        appendRow_(getSheet_(CONFIG.SHEETS.PROMOTIONS), CONFIG.HEADERS.Promotions, { PromoID: p.id, Name: p.name, Price: p.price, DoctorSharePct: p.doctorSharePct, Status: p.status, CreatedAt: nowStr_(), UpdatedAt: nowStr_() });
        return p;
      });
      var activePromos = promos.filter(function (p) { return p.status === 'active'; });
      // รายการหัตถการ — one per หมวดหัตถการ (the treatment categories above).
      var procs = cats.treatment.map(function (cat, k) {
        var p = { id: 'PR' + nextSeq_('PROCEDURE', 4), name: cat + ' - โปรแกรมมาตรฐาน', category: cat, price: 1500 + k * 900 };
        appendRow_(getSheet_(CONFIG.SHEETS.PROCEDURES), CONFIG.HEADERS.Procedures, { ProcID: p.id, Name: p.name, Category: p.category, Price: p.price, Status: 'active', CreatedAt: nowStr_(), UpdatedAt: nowStr_() });
        return p;
      });

      // ---- Stock (written at the end with its final Qty) ----
      var stock = [
        { type: 'medicine', name: 'โบท็อกซ์ Dysport 500u', category: 'ยาฉีด', unit: 'ขวด', open: 30, min: 8, cost: 2500, prices: [4500, 4300, 4100, 3900, 3700, 3500] },
        { type: 'medicine', name: 'ฟิลเลอร์ Juvederm 1ml', category: 'ยาฉีด', unit: 'หลอด', open: 20, min: 5, cost: 5200, prices: [9000, 8700, 8400, 8100, '', ''] },
        { type: 'medicine', name: 'วิตามินซีฉีด 1000mg', category: 'ยาฉีด', unit: 'แอมป์', open: 60, min: 15, cost: 120, prices: [350, 330, 300, 280, 260, 240] },
        { type: 'medicine', name: 'ครีมทาแผลหลังเลเซอร์', category: 'ยาทา/ยากิน', unit: 'หลอด', open: 25, min: 6, cost: 180, prices: [450, 420, 400, '', '', ''] },
        { type: 'medicine', name: 'ยาแก้ปวด Paracetamol 500', category: 'ยาทา/ยากิน', unit: 'แผง', open: 12, min: 10, cost: 15, prices: [40, 35, 30, 28, 25, 20] },
        { type: 'supply', name: 'เข็ม Canula 25G', category: 'อุปกรณ์ทางการแพทย์', unit: 'ชิ้น', open: 150, min: 30 },
        { type: 'supply', name: 'ไหมร้อยหน้า PDO', category: 'อุปกรณ์ทางการแพทย์', unit: 'เส้น', open: 60, min: 20 },
        { type: 'supply', name: 'ถุงมือทางการแพทย์', category: 'วัสดุสิ้นเปลือง', unit: 'กล่อง', open: 40, min: 10 },
        { type: 'supply', name: 'สำลีแอลกอฮอล์', category: 'วัสดุสิ้นเปลือง', unit: 'ห่อ', open: 8, min: 10 },
        { type: 'supply', name: 'ผ้าก๊อซปลอดเชื้อ', category: 'วัสดุสิ้นเปลือง', unit: 'ห่อ', open: 0, min: 5 },
        // รายการยาทาน: one ราคาขาย each
        { type: 'oral', name: 'พาราเซตามอล 500mg (ยาทาน)', category: 'ยาทา/ยากิน', unit: 'แผง', open: 120, min: 20, prices: [35, '', '', '', '', ''] },
        { type: 'oral', name: 'อะม็อกซีซิลลิน 500mg (ยาทาน)', category: 'ยาทา/ยากิน', unit: 'แผง', open: 80, min: 15, prices: [90, '', '', '', '', ''] },
        { type: 'oral', name: 'วิตามินซี 500mg (ยาทาน)', category: 'ยาทา/ยากิน', unit: 'กระปุก', open: 40, min: 10, prices: [250, '', '', '', '', ''] }
      ];
      stock.forEach(function (s) { s.id = 'ST' + nextSeq_('STOCK', 4); s.qty = 0; });
      var meds = stock.filter(function (s) { return s.type === 'medicine'; });
      var supplies = stock.filter(function (s) { return s.type === 'supply'; });
      var orals = stock.filter(function (s) { return s.type === 'oral'; });

      // ---- Patients ----
      var patients = [
        ['สมหญิง', 'ใจดี', 'มิ้นท์', '0812345678', 'female'], ['อนันต์', 'พูลสวัสดิ์', 'บอส', '0898765432', 'male'],
        ['วิภาวดี', 'รักสวย', 'วิว', '0865551234', 'female'], ['ธีรพงษ์', 'มั่นคง', 'เต้', '0911112222', 'male'],
        ['ชนิดา', 'แสงจันทร์', 'จันทร์', '0823334444', 'female'], ['ปรีชา', 'ทองดี', 'ชา', '0955556666', 'male'],
        ['กมลชนก', 'บุญมี', 'ก้อย', '0877778888', 'female'], ['ณัฐวุฒิ', 'ศรีวิไล', 'นัท', '0899990000', 'male'],
        ['สุภาพร', 'เพชรรัตน์', 'พร', '0801231234', 'female'], ['วรากร', 'ชัยชนะ', 'กร', '0845674567', 'male']
      ].map(function (p, i) {
        var id = 'P' + nextSeq_('PATIENT', 5), hn = 'HN' + String(1001 + i);
        appendRow_(getSheet_(CONFIG.SHEETS.PATIENTS), CONFIG.HEADERS.Patients, {
          ID: id, HN: hn, FirstName: p[0], LastName: p[1], Phone: p[3], DOB: '', Gender: p[4], Email: '', PhotoFileId: '',
          JoinedDate: Utilities.formatDate(new Date(2025, i % 12, (i % 27) + 1), tz, 'yyyy-MM-dd'), CreatedAt: nowStr_(), UpdatedAt: nowStr_(), Nickname: p[2]
        });
        return { id: id, hn: hn, name: p[0] + ' ' + p[1], phone: p[3] };
      });

      // ---- Stock movements are queued as they're generated and replayed in
      //      date order at the end, so each StockLog row's QtyRemaining is the
      //      true running balance and the latest row equals Stock.Qty. Each
      //      replayed row gets a unique CreatedAt so same-day order is fixed. ----
      var logs = [], seqInDay = {}, events = [];
      var stamp = function (date) { var n = seqInDay[date] = (seqInDay[date] || 0) + 1; return date + ' 09:' + String(Math.floor(n / 60)).padStart(2, '0') + ':' + String(n % 60).padStart(2, '0'); };
      var apply = function (date, item, kind, qtyIn, qtyOut, note) {
        item.qty = round2_(item.qty + qtyIn - qtyOut);
        logs.push({ Date: date, ItemID: item.id, ItemName: item.name, QtyIn: qtyIn, QtyRemaining: item.qty, Note: note, CreatedBy: actor, CreatedAt: stamp(date), QtyOut: qtyOut, Kind: kind });
      };
      var move = function (date, item, kind, qtyIn, qtyOut, note) {
        events.push({ date: date, idx: events.length, run: function () { apply(date, item, kind, qtyIn, qtyOut, note); } });
      };
      stock.forEach(function (s) { if (s.open) move(dayStr(90), s, 'opening', s.open, 0, 'ยอดยกมา'); });

      // Purchase orders (linked to stock) — every 15 days; the last three supplies
      // are never restocked so the demo shows ใกล้หมด / หมด items.
      var orderSheet = getSheet_(CONFIG.SHEETS.ORDERS), lineSheet = getSheet_(CONFIG.SHEETS.ORDER_LINES);
      var suppliers = ['บริษัท เมดิคอล ซัพพลาย จำกัด', 'ร้านเวชภัณฑ์ไทย', 'บริษัท บิวตี้ อิมปอร์ต จำกัด'];
      for (var o = 0; o < 5; o++) {
        var poDate = dayStr(75 - o * 15), poId = 'PO' + nextSeq_('ORDER', 5), total = 0, poLines = [];
        var poType = o % 2 === 0 ? 'sales' : 'other'; // ยา(จากเซลล์): the supplier is the sales person
        var poSupplier = poType === 'sales' ? sales[(o / 2) % sales.length].name : suppliers[o % suppliers.length];
        for (var l = 0; l < 2 + (o % 2); l++) {
          var it = stock[(o * 2 + l) % 7], q = 10 + l * 5, price = it.cost || (40 + l * 25);
          total += q * price;
          poLines.push({ LineID: poId + '-' + (l + 1), PoID: poId, Category: it.category, ItemName: it.name, Qty: q, UnitPrice: price, LineTotal: q * price, ItemID: it.id, QtyReceived: q });
          move(poDate, it, 'purchase', q, 0, 'จัดซื้อ ' + poId + ' · ' + poSupplier);
        }
        // One free-text line (not in stock) to show it doesn't touch stock.
        if (o === 2) { poLines.push({ LineID: poId + '-9', PoID: poId, Category: 'วัสดุสิ้นเปลือง', ItemName: 'ถุงขยะ', Qty: 5, UnitPrice: 30, LineTotal: 150, ItemID: '', QtyReceived: 5 }); total += 150; }
        appendRow_(orderSheet, CONFIG.HEADERS.Orders, { PoID: poId, Date: poDate, Supplier: poSupplier, OrderType: poType, TotalAmount: total, CreatedBy: actor, CreatedAt: nowStr_(), StockApplied: 'TRUE',
          Status: 'received', ReceivedDate: poDate, ReceivedBy: actor, ReceivedAt: nowStr_(), ReceiveNote: '' });
        poLines.forEach(function (row) { appendRow_(lineSheet, CONFIG.HEADERS.OrderLines, row); });
      }
      // Two POs made by the admin that staff have not checked yet (เช็ครายการจัดซื้อ: รอตรวจรับ) — stock untouched.
      [[dayStr(1), suppliers[0], [[0, 5], [3, 10]]], [dayStr(0), suppliers[1], [[1, 3], [7, 6]]]].forEach(function (p) {
        var pid = 'PO' + nextSeq_('ORDER', 5), sum = 0;
        var pl = p[2].map(function (x, k) { var it = stock[x[0] % stock.length], price = it.cost || 50; sum += x[1] * price; return { LineID: pid + '-' + (k + 1), PoID: pid, Category: it.category, ItemName: it.name, Qty: x[1], UnitPrice: price, LineTotal: x[1] * price, ItemID: it.id, QtyReceived: '' }; });
        appendRow_(orderSheet, CONFIG.HEADERS.Orders, { PoID: pid, Date: p[0], Supplier: p[1], OrderType: 'other', TotalAmount: sum, CreatedBy: actor, CreatedAt: nowStr_(), StockApplied: 'FALSE', Status: 'pending' });
        pl.forEach(function (row) { appendRow_(lineSheet, CONFIG.HEADERS.OrderLines, row); });
      });

      // Treatment records — 16 days (oldest first), 1-4 records a day. Most start
      // as a จัดยา-เบิกยา (the withdrawal, then หัตถการ / โปร / อื่นๆ added to its
      // record), some also have ยาเบิกเพิ่ม, a few visits pay two doctors. Every visit
      // before today is finished and paid (a few cancelled); today's two first visits are
      // treated but not yet paid (รอชำระเงิน). The status pass below gives each its
      // queue number and doctor, and spreads the จัดยา-เบิกยา-only records over the steps.
      var recSheet = getSheet_(CONFIG.SHEETS.RECORDS), wdSheet = getSheet_(CONFIG.SHEETS.MED_WITHDRAWALS);
      var payMethods = ['เงินสด', 'บัตรเครดิต', 'โอนเงิน'];
      var perDay = [3, 1, 2, 4, 1, 2, 3, 1, 4, 2, 1, 3, 2, 4, 1, 3];
      var groups = {}, i = 0, seedDoctorById = {}, lots = [];
      doctors.forEach(function (d) { seedDoctorById[d.id] = { DoctorID: d.id, Name: d.name, CommissionPct: d.commissionPct }; });
      var expiryAfter = function (days) { return Utilities.formatDate(new Date(today.getFullYear(), today.getMonth(), today.getDate() + days), tz, 'yyyy-MM-dd'); };
      // ยาฝาก lots expire at different times so the รายการยาฝาก filters have something to show: the second lot already has, the third is about to.
      var lotExpiry = function () { var n = lots.length; return n === 1 ? expiryAfter(-10) : (n === 2 ? expiryAfter(12) : expiryAfter(90 + n * 30)); };
      var addWithdrawal = function (date, patient, salesP, m, q, rid, batch) {
        var wid = 'WD' + nextSeq_('WITHDRAW', 5);
        appendRow_(wdSheet, CONFIG.HEADERS.MedWithdrawals, {
          WithdrawID: wid, Date: date, PatientID: patient.id, PatientName: patient.name, Phone: patient.phone,
          SalesID: salesP.id, SalesName: salesP.name, ItemID: m.id, ItemName: m.name, Qty: q, UnitCost: m.cost, Amount: q * m.cost,
          Note: '', CreatedBy: actor, CreatedAt: nowStr_(), BatchID: batch,
          RecordID: rid
        });
        move(date, m, 'withdraw', 0, q, 'จัดยา-เบิกยา · ' + patient.name + ' · ' + salesP.name);
        return wid;
      };
      perDay.forEach(function (count, k) {
        var date = dayStr((perDay.length - 1 - k) * 4);
        for (var j = 0; j < count; j++, i++) {
          var patient = patients[i % patients.length], doctor = doctors[i % doctors.length];
          var fromWd = i % 3 !== 1; // started as a จัดยา-เบิกยา, which always has a sales person
          var salesP = (fromWd || i % 4 !== 0) ? sales[k % sales.length] : null; // one sales person per day, so a day can have several customers for them
          var cat = cats.treatment[i % cats.treatment.length];
          var draft = false;
          var status = k === perDay.length - 1 ? (j < 2 ? 'unpaid' : 'paid') : (i % 19 === 7 ? 'cancelled' : 'paid');
          var useCanula = i % 4 === 0, canulaAmount = useCanula ? 500 : 0;
          var canulaLines = useCanula ? [{ name: 'Canula 25G ยาว 50 mm', qty: 1, unitPrice: 300, amount: 300, doctorId: doctor.id }, { name: 'Canula 22G', qty: 2, unitPrice: 100, amount: 200, doctorId: doctor.id }] : [];
          var rid = 'R' + nextSeq_('RECORD', 6), label = 'บันทึกการรักษา ' + rid + ' · ' + patient.name;
          // 1 เวชภัณฑ์: supplies used.
          var supplyLines = [];
          if (i % 2 === 0) {
            var sp = supplies[i % supplies.length];
            supplyLines.push({ itemId: sp.id, name: sp.name, qty: 1 + (i % 3), unit: sp.unit });
          }
          // 2 หัตถการ: each line names its doctor; every sixth visit has a second one with another doctor.
          var procLines = [{ proc: procs[i % procs.length], doctor: doctor, amount: 1500 + (i % 8) * 900 }];
          if (i % 6 === 2) { var proc2 = procs[(i + 2) % procs.length]; procLines.push({ proc: proc2, doctor: doctors[(i + 1) % doctors.length], amount: proc2.price }); }
          var amount = round2_(procLines.reduce(function (sum, l) { return sum + l.amount; }, 0));
          // 3 ยา: จากใบเบิก (not charged; part may be left as ยาฝาก) / เบิกเพิ่ม (charged) / ใช้ยาฝาก / ถือยาเข้า / Messenger.
          var wdItems = [];
          if (fromWd) {
            var batch = 'WB' + nextSeq_('WITHDRAW_BATCH', 5);
            var wm = meds[i % meds.length], wq = 1 + (i % 4);
            var wdPlan = [[wm, wq, i % 5 === 0 ? 1 : wq]];
            if (i % 4 === 2) wdPlan.push([meds[(i + 1) % meds.length], 1, 1]);
            wdPlan.forEach(function (w) {
              var dep = round2_(w[1] - w[2]), expiry = '';
              if (dep > 0) {
                expiry = lotExpiry();
                lots.push({ id: 'DP' + nextSeq_('DEPOSIT', 5), date: date, patient: patient, itemId: w[0].id, name: w[0].name, expiry: expiry, qtyDeposited: dep, qty: dep, recordId: rid });
              }
              var wid = addWithdrawal(date, patient, salesP, w[0], w[1], rid, batch);
              wdItems.push({ withdrawId: wid, itemId: w[0].id, name: w[0].name, qtyDispensed: w[1], qtyUsed: w[2], qtyDeposit: dep, expiry: expiry });
            });
          }
          var medLines = [];
          if (i % 7 === 3) {
            var em = meds[(i + 2) % meds.length], eq = 1 + (i % 3), eup = seedTierPrice_(em, eq);
            // Every other one is รายการซื้อยาเพิ่มหน้าคลีนิค (คิดค่ายา): charged at the stock's ราคาขาย, flagged charged.
            var chargedMed = i % 14 === 3;
            medLines.push(chargedMed
              ? { itemId: em.id, name: em.name, qtyDispensed: eq, qtyUsed: eq, qtyDeposit: 0, expiry: '', charged: true, unitPrice: eup, amount: round2_(eq * eup), unitCost: em.cost }
              : { itemId: em.id, name: em.name, qtyDispensed: eq, qtyUsed: eq, qtyDeposit: 0, expiry: '', unitPrice: 0, amount: 0, unitCost: em.cost });
          }
          var depositUse = [];
          if (i % 2 === 1) {
            var lot = lots.filter(function (l) { return l.patient.id === patient.id && l.qty > 0 && l.expiry >= date && l.recordId !== rid; })
              .sort(function (x, y) { return x.expiry.localeCompare(y.expiry); })[0];
            if (lot) { lot.qty = round2_(lot.qty - 1); depositUse.push({ name: lot.name, qty: 1, itemId: lot.itemId, lots: [{ depositId: lot.id, qty: 1 }] }); }
          }
          // รายการจ่ายยาทาน: charged at the stock's ราคาขาย, counted in the ยอดรับชำระ.
          var oralLines = [];
          if (i % 6 === 1) { var om = orals[i % orals.length], oq = 1 + (i % 3); oralLines.push({ itemId: om.id, name: om.name, qty: oq, unit: om.unit, unitPrice: om.prices[0], amount: round2_(oq * om.prices[0]) }); }
          var oralAmount = round2_(oralLines.reduce(function (sum, x) { return sum + x.amount; }, 0));
          var ownMed = i % 9 === 4 ? [{ name: 'ยาที่ลูกค้านำมาเอง', qty: 1 }] : [];
          var messenger = i % 10 === 6 ? [{ name: wdItems.length ? wdItems[0].name : (medLines.length ? medLines[0].name : meds[0].name), qty: 1, note: 'Kerry TH' + (100000 + i) }] : [];
          // 4 รายการอื่นๆ: promo (its doctor is the next one, so those visits pay two doctors) / canula / other.
          var promo = activePromos.length && i % 5 === 0 ? activePromos[i % activePromos.length] : null;
          var promoDoctor = doctors[(i + 1) % doctors.length];
          var promoLine = promo ? { promoId: promo.id, name: promo.name, price: promo.price, doctorSharePct: promo.doctorSharePct, amount: promo.price, doctorId: promoDoctor.id } : null;
          var promoAmount = promo ? promo.price : 0;
          var otherAmount = i % 9 === 0 ? 300 : 0;
          var medicineAmount = round2_(medLines.reduce(function (sum, x) { return sum + x.amount; }, 0));
          var salesPct = salesP ? salesP.commissionRate : 0;
          var doctorEntries = procLines.map(function (l) { return { doctorId: l.doctor.id, base: l.amount }; });
          if (promo) doctorEntries.push({ doctorId: promoDoctor.id, extra: promo.price * promo.doctorSharePct / 100 });
          canulaLines.forEach(function (c) { doctorEntries.push({ doctorId: c.doctorId, base: c.amount }); }); // canula is commissioned like a หัตถการ
          var row = {
            RID: rid, Date: date, PatientID: patient.id, PatientName: patient.name, Phone: patient.phone, ServiceCategory: cat, Detail: cat + ' - โปรแกรมมาตรฐาน',
            SalesID: salesP ? salesP.id : '', SalesName: salesP ? salesP.name : '',
            PaymentMethod: status === 'unpaid' ? '' : payMethods[i % payMethods.length], SuppliesJSON: JSON.stringify(supplyLines),
            UseCanula: useCanula ? 'TRUE' : 'FALSE', CanulaAmount: canulaAmount, CanulaJSON: JSON.stringify(canulaLines), Amount: amount, Status: status, ReceiptNo: '', Note: '',
            CreatedBy: actor, CreatedAt: nowStr_(), UpdatedAt: nowStr_(), OtherAmount: otherAmount,
            SalesCommissionPct: salesPct, SalesShare: round2_((amount + canulaAmount) * salesPct / 100),
            VisitStatus: draft ? 'dispensed' : 'completed',
            UsePromo: promo ? 'TRUE' : 'FALSE', PromoJSON: JSON.stringify(promoLine ? [promoLine] : []), PromoAmount: promoAmount,
            UseMedicine: medLines.length ? 'TRUE' : 'FALSE', MedicineJSON: JSON.stringify(medLines), MedicineAmount: medicineAmount,
            UseOralMed: oralLines.length ? 'TRUE' : 'FALSE', OralMedJSON: JSON.stringify(oralLines), OralMedAmount: oralAmount,
            UseOther: otherAmount ? 'TRUE' : 'FALSE', OtherItemsJSON: JSON.stringify(otherAmount ? [{ label: 'ค่าบริการอื่นๆ', amount: otherAmount }] : []),
            SupplierPayAmount: round2_(medicineAmount + otherAmount), OpdImageFileId: '',
            UseSupplies: supplyLines.length ? 'TRUE' : 'FALSE',
            UseOwnMed: ownMed.length ? 'TRUE' : 'FALSE', OwnMedJSON: JSON.stringify(ownMed),
            UseDepositUse: depositUse.length ? 'TRUE' : 'FALSE', DepositUseJSON: JSON.stringify(depositUse),
            UseMessenger: messenger.length ? 'TRUE' : 'FALSE', MessengerJSON: JSON.stringify(messenger),
            StockApplied: 'TRUE', WithdrawJSON: JSON.stringify(wdItems),
            UseProcedure: 'TRUE',
            ProcedureJSON: JSON.stringify(procLines.map(function (l) { return { procId: l.proc.id, name: l.proc.name, price: l.proc.price, amount: l.amount, doctorId: l.doctor.id, detail: l.proc.name + ' ตามแผนการรักษา' }; }))
          };
          applyDoctorShares_(row, buildDoctorShares_(doctorEntries, seedDoctorById));
          appendRow_(recSheet, CONFIG.HEADERS.Records, row);
          // Same stock effects saveRecord applies (supplies + ยาเบิกเพิ่ม; ยาจากใบเบิก left stock at its withdrawal), replayed in memory.
          var stockEff = recordStockEffects_(row);
          Object.keys(stockEff).forEach(function (id) {
            var item = stock.filter(function (s) { return s.id === id; })[0];
            if (item) move(date, item, 'record', 0, stockEff[id], label);
          });
          if (status !== 'cancelled') doctorEntries.forEach(function (e) { groups[e.doctorId + '|' + date] = { doctorId: e.doctorId, date: date }; });
        }
      });
      Object.keys(groups).forEach(function (key) { recomputeDoctorDayShares_(groups[key].doctorId, groups[key].date); });

      // The latest จัดยา-เบิกยา (yesterday = dispensed in advance, and today): each opened its record, with no
      // หัตถการ yet. Yesterday has two customers for the same sales person so รายงานรายเซลล์ shows a stacked day.
      // The status pass below keeps the first two at จัดยาแล้ว, and moves the rest to รอพบแพทย์ / พบแพทย์.
      // The first one was typed in at the counter (name not in the list): its patient is "ชื่อ (รออัพเดท)" until the history is filled in.
      var pendingId = 'P' + nextSeq_('PATIENT', 5);
      var pendingPatient = { id: pendingId, hn: '', name: 'คุณสมศรี ' + PENDING_NAME_TAG_, phone: '' };
      appendRow_(getSheet_(CONFIG.SHEETS.PATIENTS), CONFIG.HEADERS.Patients, {
        ID: pendingId, HN: '', FirstName: pendingPatient.name, LastName: '', Phone: '', DOB: '', Gender: '', Email: '', PhotoFileId: '',
        JoinedDate: dayStr(1), CreatedAt: nowStr_(), UpdatedAt: nowStr_(), Nickname: ''
      });
      [[1, 0, 0, [[0, 2], [2, 3]]], [1, 0, 5, [[2, 5], [3, 1]]], [1, 1, 3, [[1, 1]]], [0, 0, 7, [[4, 2]]], [0, 1, 2, [[0, 1]]], [0, 1, 6, [[3, 2]]]].forEach(function (w, wi) {
        var date = dayStr(w[0]), salesP = sales[w[1]], patient = wi === 0 ? pendingPatient : patients[w[2]];
        var rid = 'R' + nextSeq_('RECORD', 6), batch = 'WB' + nextSeq_('WITHDRAW_BATCH', 5);
        var items = w[3].map(function (pair) {
          var m = meds[pair[0]], q = pair[1];
          return { withdrawId: addWithdrawal(date, patient, salesP, m, q, rid, batch), itemId: m.id, name: m.name, qtyDispensed: q, qtyUsed: q, qtyDeposit: 0, expiry: '' };
        });
        var rec = {
          RID: rid, Date: date, PatientID: patient.id, PatientName: patient.name, Phone: patient.phone,
          SalesID: salesP.id, SalesName: salesP.name, Status: 'unpaid', PaymentMethod: '', ReceiptNo: '', Note: '',
          CreatedBy: actor, CreatedAt: nowStr_(), UpdatedAt: nowStr_(),
          SalesCommissionPct: salesP.commissionRate, SalesShare: 0, VisitStatus: 'dispensed', StockApplied: 'TRUE', WithdrawJSON: JSON.stringify(items)
        };
        applyDoctorShares_(rec, []);
        appendRow_(recSheet, CONFIG.HEADERS.Records, rec);
        i++;
      });

      // ตัวอย่างครบวงจร: ลูกค้า 1 ราย 1 วัน (วันนี้) — ประวัติคนไข้ (HN) > จัดยา-เบิกยา (โบท็อกซ์ 3 ใช้ 1 ฝาก 2 + วิตามินซี 2)
      // > บันทึกการรักษา (เวชภัณฑ์ · หัตถการ 2 รายการต่างแพทย์ · ยาจากใบเบิก + ยาเบิกเพิ่ม · โปร / Canula / อื่นๆ)
      // > เสร็จสิ้น > ชำระเงินสด + ออกใบเสร็จ. Shows in every list, the day summary and both reports.
      (function () {
        var date = dayStr(0), salesP = sales[0], dA = doctors[0], dB = doctors[1];
        var pid = 'P' + nextSeq_('PATIENT', 5), hn = 'HN' + String(1001 + patients.length);
        var patient = { id: pid, hn: hn, name: 'ตัวอย่าง ครบวงจร', phone: '0800000011' };
        appendRow_(getSheet_(CONFIG.SHEETS.PATIENTS), CONFIG.HEADERS.Patients, {
          ID: pid, HN: hn, FirstName: 'ตัวอย่าง', LastName: 'ครบวงจร', Phone: patient.phone, DOB: '', Gender: 'female', Email: '', PhotoFileId: '',
          JoinedDate: date, CreatedAt: nowStr_(), UpdatedAt: nowStr_(), Nickname: 'เดโม'
        });
        patients.push(patient);
        var rid = 'R' + nextSeq_('RECORD', 6), batch = 'WB' + nextSeq_('WITHDRAW_BATCH', 5), label = 'บันทึกการรักษา ' + rid + ' · ' + patient.name;
        // จัดยา-เบิกยา → ยาจากใบเบิก (ฝาก 2 ขวดไว้ใช้ครั้งหน้า)
        var botox = meds[0], vitC = meds[2], cream = meds[3], lotExp = expiryAfter(180);
        lots.push({ id: 'DP' + nextSeq_('DEPOSIT', 5), date: date, patient: patient, itemId: botox.id, name: botox.name, expiry: lotExp, qtyDeposited: 2, qty: 2, recordId: rid });
        var wdItems = [
          { withdrawId: addWithdrawal(date, patient, salesP, botox, 3, rid, batch), itemId: botox.id, name: botox.name, qtyDispensed: 3, qtyUsed: 1, qtyDeposit: 2, expiry: lotExp },
          { withdrawId: addWithdrawal(date, patient, salesP, vitC, 2, rid, batch), itemId: vitC.id, name: vitC.name, qtyDispensed: 2, qtyUsed: 2, qtyDeposit: 0, expiry: '' }
        ];
        // บันทึกการรักษา
        var procLines = [{ proc: procs[0], doctor: dA, amount: procs[0].price }, { proc: procs[1], doctor: dB, amount: procs[1].price }];
        var amount = round2_(procLines.reduce(function (sum, l) { return sum + l.amount; }, 0));
        var promo = activePromos[2], promoLine = { promoId: promo.id, name: promo.name, price: promo.price, doctorSharePct: promo.doctorSharePct, amount: promo.price, doctorId: dB.id };
        var oralDemo = orals[0], oralDemoLines = [{ itemId: oralDemo.id, name: oralDemo.name, qty: 2, unit: oralDemo.unit, unitPrice: oralDemo.prices[0], amount: round2_(2 * oralDemo.prices[0]) }];
        var creamPrice = seedTierPrice_(cream, 1); // ซื้อยาเพิ่มหน้าคลีนิค (คิดค่ายา)
        var extraLines = [{ itemId: cream.id, name: cream.name, qtyDispensed: 1, qtyUsed: 1, qtyDeposit: 0, expiry: '', charged: true, unitPrice: creamPrice, amount: creamPrice, unitCost: cream.cost }];
        var supplyLines = [{ itemId: supplies[0].id, name: supplies[0].name, qty: 2, unit: supplies[0].unit }];
        var salesPct = salesP.commissionRate;
        var row = {
          RID: rid, Date: date, PatientID: pid, PatientName: patient.name, Phone: patient.phone, ServiceCategory: '', Detail: 'ตัวอย่างครบวงจร: โบท็อกซ์ + ฟิลเลอร์ (แพทย์ 2 ท่าน) พร้อมโปรโมชัน',
          SalesID: salesP.id, SalesName: salesP.name, PaymentMethod: 'เงินสด', SuppliesJSON: JSON.stringify(supplyLines),
          UseCanula: 'TRUE', CanulaAmount: 500, CanulaJSON: JSON.stringify([{ name: 'Canula 25G ยาว 50 mm', qty: 2, unitPrice: 250, amount: 500, doctorId: dA.id }]), Amount: amount, Status: 'paid', ReceiptNo: generateReceiptNo_(), Note: '',
          CreatedBy: actor, CreatedAt: nowStr_(), UpdatedAt: nowStr_(), OtherAmount: 300,
          SalesCommissionPct: salesPct, SalesShare: round2_((amount + 500) * salesPct / 100), VisitStatus: 'completed',
          UsePromo: 'TRUE', PromoJSON: JSON.stringify([promoLine]), PromoAmount: promo.price,
          UseMedicine: 'TRUE', MedicineJSON: JSON.stringify(extraLines), MedicineAmount: extraLines[0].amount,
          UseOralMed: 'TRUE', OralMedJSON: JSON.stringify(oralDemoLines), OralMedAmount: oralDemoLines[0].amount,
          UseOther: 'TRUE', OtherItemsJSON: JSON.stringify([{ label: 'ค่าบริการอื่นๆ', amount: 300 }]),
          SupplierPayAmount: round2_(extraLines[0].amount + 300), OpdImageFileId: '',
          UseSupplies: 'TRUE', UseOwnMed: 'FALSE', OwnMedJSON: '[]', UseDepositUse: 'FALSE', DepositUseJSON: '[]', UseMessenger: 'FALSE', MessengerJSON: '[]',
          StockApplied: 'TRUE', WithdrawJSON: JSON.stringify(wdItems), UseProcedure: 'TRUE',
          ProcedureJSON: JSON.stringify(procLines.map(function (l, li) { return { procId: l.proc.id, name: l.proc.name, price: l.proc.price, amount: l.amount, doctorId: l.doctor.id, detail: li === 0 ? 'ฉีดบริเวณหน้าผากและหางตา' : 'บริเวณร่องแก้ม' }; }))
        };
        var entries = procLines.map(function (l) { return { doctorId: l.doctor.id, base: l.amount }; }).concat([{ doctorId: dB.id, extra: promo.price * promo.doctorSharePct / 100 }, { doctorId: dA.id, base: 500 }]); // + the canula, commissioned like a หัตถการ
        applyDoctorShares_(row, buildDoctorShares_(entries, seedDoctorById));
        appendRow_(recSheet, CONFIG.HEADERS.Records, row);
        var stockEff = recordStockEffects_(row);
        Object.keys(stockEff).forEach(function (id) {
          var item = stock.filter(function (st) { return st.id === id; })[0];
          if (item) move(date, item, 'record', 0, stockEff[id], label);
        });
        [dA.id, dB.id].forEach(function (id) { recomputeDoctorDayShares_(id, date); });
        i++;
      })();

      // ตัวอย่างยาครบทุกแบบ: ลูกค้า 1 ราย 2 ครั้ง. ครั้งแรก (30 วันก่อน) ฝากโบท็อกซ์ 2 ขวดไว้; วันนี้ (ชำระเงินสด + ใบเสร็จ) บันทึกการรักษา
      // มียาครบทุกกลุ่ม — คิดเงิน: ซื้อยาเพิ่มหน้าคลีนิค (คิดค่ายา) + รายการจ่ายยาทาน; ไม่คิดเงิน: ยาจากใบเบิก, ซื้อยาเพิ่มหน้าคลีนิค
      // (ไม่คิดค่ายา), ใช้ยาฝาก (จากครั้งแรก), ถือยาเข้า, Messenger/พัสดุ.
      (function () {
        var salesP = sales[1 % sales.length], dA = doctors[0];
        var pid = 'P' + nextSeq_('PATIENT', 5), hn = 'HN' + String(1001 + patients.length);
        var patient = { id: pid, hn: hn, name: 'ตัวอย่าง ยาครบทุกแบบ', phone: '0800000012' };
        appendRow_(getSheet_(CONFIG.SHEETS.PATIENTS), CONFIG.HEADERS.Patients, {
          ID: pid, HN: hn, FirstName: 'ตัวอย่าง', LastName: 'ยาครบทุกแบบ', Phone: patient.phone, DOB: '', Gender: 'male', Email: '', PhotoFileId: '',
          JoinedDate: dayStr(30), CreatedAt: nowStr_(), UpdatedAt: nowStr_(), Nickname: 'เดโมยา'
        });
        patients.push(patient);
        var botox = meds[0], vitC = meds[2], cream = meds[3], para = meds[4];
        var write = function (date, rid, row, entries) {
          applyDoctorShares_(row, buildDoctorShares_(entries, seedDoctorById));
          appendRow_(recSheet, CONFIG.HEADERS.Records, row);
          var eff = recordStockEffects_(row);
          Object.keys(eff).forEach(function (id) {
            var item = stock.filter(function (st) { return st.id === id; })[0];
            if (item) move(date, item, 'record', 0, eff[id], 'บันทึกการรักษา ' + rid + ' · ' + patient.name);
          });
          entries.forEach(function (e) { recomputeDoctorDayShares_(e.doctorId, date); });
          i++;
        };
        var base = function (rid, date, extra) {
          return Object.assign({
            RID: rid, Date: date, PatientID: pid, PatientName: patient.name, Phone: patient.phone, ServiceCategory: '',
            SalesID: salesP.id, SalesName: salesP.name, PaymentMethod: 'เงินสด', SuppliesJSON: '[]', UseCanula: 'FALSE', CanulaAmount: 0, CanulaJSON: '[]',
            Status: 'paid', ReceiptNo: '', Note: '', CreatedBy: actor, CreatedAt: nowStr_(), UpdatedAt: nowStr_(), OtherAmount: 0,
            SalesCommissionPct: salesP.commissionRate, VisitStatus: 'completed', UsePromo: 'FALSE', PromoJSON: '[]', PromoAmount: 0,
            UseOther: 'FALSE', OtherItemsJSON: '[]', OpdImageFileId: '', UseSupplies: 'FALSE', StockApplied: 'TRUE', UseProcedure: 'TRUE',
            UseMedicine: 'FALSE', MedicineJSON: '[]', MedicineAmount: 0, UseOralMed: 'FALSE', OralMedJSON: '[]', OralMedAmount: 0,
            UseOwnMed: 'FALSE', OwnMedJSON: '[]', UseDepositUse: 'FALSE', DepositUseJSON: '[]', UseMessenger: 'FALSE', MessengerJSON: '[]', WithdrawJSON: '[]'
          }, extra);
        };
        var procLine = function (p, detail) { return { procId: p.id, name: p.name, price: p.price, amount: p.price, doctorId: dA.id, detail: detail }; };

        // ครั้งแรก: จัดยา-เบิกยา โบท็อกซ์ 3 ใช้ 1 ฝาก 2
        var d1 = dayStr(30), rid1 = 'R' + nextSeq_('RECORD', 6), batch1 = 'WB' + nextSeq_('WITHDRAW_BATCH', 5), lotExp = expiryAfter(150);
        var lot = { id: 'DP' + nextSeq_('DEPOSIT', 5), date: d1, patient: patient, itemId: botox.id, name: botox.name, expiry: lotExp, qtyDeposited: 2, qty: 2, recordId: rid1 };
        lots.push(lot);
        var wd1 = [{ withdrawId: addWithdrawal(d1, patient, salesP, botox, 3, rid1, batch1), itemId: botox.id, name: botox.name, qtyDispensed: 3, qtyUsed: 1, qtyDeposit: 2, expiry: lotExp }];
        var p1 = procLine(procs[0], 'ฉีดกรามทั้งสองข้าง');
        write(d1, rid1, base(rid1, d1, {
          Detail: 'ครั้งแรก: ฝากโบท็อกซ์ 2 ขวดไว้ใช้ครั้งถัดไป', Amount: p1.amount, SalesShare: round2_(p1.amount * salesP.commissionRate / 100),
          WithdrawJSON: JSON.stringify(wd1), ProcedureJSON: JSON.stringify([p1])
        }), [{ doctorId: dA.id, base: p1.amount }]);

        // วันนี้: ยาครบทุกแบบ
        var d2 = dayStr(0), rid2 = 'R' + nextSeq_('RECORD', 6), batch2 = 'WB' + nextSeq_('WITHDRAW_BATCH', 5);
        // ไม่คิดเงิน — ยาจากใบเบิก (วิตามินซีฉีด 2 ใช้ 2)
        var wd2 = [{ withdrawId: addWithdrawal(d2, patient, salesP, vitC, 2, rid2, batch2), itemId: vitC.id, name: vitC.name, qtyDispensed: 2, qtyUsed: 2, qtyDeposit: 0, expiry: '' }];
        // ซื้อยาเพิ่มหน้าคลีนิค: (ไม่คิดค่ายา) ยาแก้ปวด 1 แผง + (คิดค่ายา) ครีมทาแผล 2 หลอด ที่ราคาขายตามจำนวน
        var creamPrice = seedTierPrice_(cream, 2);
        var medLines = [
          { itemId: para.id, name: para.name, qtyDispensed: 1, qtyUsed: 1, qtyDeposit: 0, expiry: '', unitPrice: 0, amount: 0, unitCost: para.cost },
          { itemId: cream.id, name: cream.name, qtyDispensed: 2, qtyUsed: 2, qtyDeposit: 0, expiry: '', charged: true, unitPrice: creamPrice, amount: round2_(2 * creamPrice), unitCost: cream.cost }
        ];
        // คิดเงิน — รายการจ่ายยาทาน 2 รายการ
        var oralLines = [orals[0], orals[2]].map(function (o, k) { var q = k === 0 ? 2 : 1; return { itemId: o.id, name: o.name, qty: q, unit: o.unit, unitPrice: o.prices[0], amount: round2_(q * o.prices[0]) }; });
        // ไม่คิดเงิน — ใช้ยาฝากจากครั้งแรก 1 ขวด, ถือยาเข้า, ส่งยาทาง Messenger
        lot.qty = round2_(lot.qty - 1);
        var depUse = [{ name: botox.name, qty: 1, itemId: botox.id, lots: [{ depositId: lot.id, qty: 1 }] }];
        var ownMed = [{ name: 'ครีมกันแดดที่ลูกค้านำมาเอง', qty: 1 }];
        var messenger = [{ name: orals[1].name, qty: 1, note: 'ส่ง Kerry TH900012' }];
        var p2 = procLine(procs[0], 'ฉีดโบท็อกซ์จากยาฝาก บริเวณกราม'), p3 = procLine(procs[2 % procs.length], 'ทำเลเซอร์ทั่วหน้า');
        var amount2 = round2_(p2.amount + p3.amount);
        var medAmount = round2_(medLines.reduce(function (sum, l) { return sum + l.amount; }, 0));
        var oralAmount = round2_(oralLines.reduce(function (sum, l) { return sum + l.amount; }, 0));
        write(d2, rid2, base(rid2, d2, {
          Detail: 'ตัวอย่างยาครบทุกแบบ: ยาคิดเงิน (ซื้อยาเพิ่ม คิดค่ายา, ยาทาน) และยาไม่คิดเงิน (ใบเบิก, ซื้อยาเพิ่ม ไม่คิดค่ายา, ยาฝาก, ถือยาเข้า, Messenger)',
          Amount: amount2, SalesShare: round2_(amount2 * salesP.commissionRate / 100), ReceiptNo: generateReceiptNo_(),
          ProcedureJSON: JSON.stringify([p2, p3]), WithdrawJSON: JSON.stringify(wd2),
          UseMedicine: 'TRUE', MedicineJSON: JSON.stringify(medLines), MedicineAmount: medAmount, SupplierPayAmount: medAmount,
          UseOralMed: 'TRUE', OralMedJSON: JSON.stringify(oralLines), OralMedAmount: oralAmount,
          UseDepositUse: 'TRUE', DepositUseJSON: JSON.stringify(depUse),
          UseOwnMed: 'TRUE', OwnMedJSON: JSON.stringify(ownMed),
          UseMessenger: 'TRUE', MessengerJSON: JSON.stringify(messenger)
        }), [{ doctorId: dA.id, base: amount2 }]);
      })();

      // สถานะการรักษา — every customer who has arrived has the day's queue number (in order of arrival: those already
      // treated first, then the ones with a doctor, then the ones still waiting) and the doctor they saw / are seeing.
      (function () {
        var today = dayStr(0);
        var docOf = function (r, fallback) { var sh = recordDoctorShares_(r)[0]; return sh ? { id: sh.doctorId, name: sh.name } : fallback; };
        var rows = getRows_(recSheet).filter(function (r) { return r.Status !== 'cancelled'; });
        var write = function (r) { updateRowByIndex_(recSheet, CONFIG.HEADERS.Records, r._row, r); };
        // 1. visits that are already treated (รอชำระเงิน / เสร็จสิ้น), oldest day first
        rows.filter(function (r) { return visitStatusOf_(r) !== 'dispensed'; })
          .sort(function (a, b) { return dateStr_(a.Date).localeCompare(dateStr_(b.Date)) || String(a.RID).localeCompare(String(b.RID)); })
          .forEach(function (r) {
            var day = dateStr_(r.Date), d = docOf(r, { id: doctors[0].id, name: doctors[0].name });
            r.QueueDate = day; r.QueueDoctor = nextQueueNo_('D', day); r.VisitDoctorID = d.id; r.VisitDoctorName = d.name;
            write(r);
          });
        // 2. the จัดยา-เบิกยา-only records, in order: two stay จัดยาแล้ว (dispensed in advance), two have arrived (รอพบแพทย์),
        //    two are with a doctor (different doctors). The ones with a doctor arrived first, so they take the earlier numbers.
        var onlyDispensed = rows.filter(function (r) { return visitStatusOf_(r) === 'dispensed' && !recordHasContent_(r); })
          .sort(function (a, b) { return String(a.RID).localeCompare(String(b.RID)); });
        var plan = [['dispensed'], ['dispensed'], ['waiting_doctor'], ['waiting_doctor'], ['with_doctor', 0], ['with_doctor', 1]];
        var order = [4, 5, 2, 3];
        order.forEach(function (idx) {
          var r = onlyDispensed[idx], step = plan[idx];
          if (!r) return;
          var doc = step[1] != null ? { id: doctors[step[1] % doctors.length].id, name: doctors[step[1] % doctors.length].name } : null;
          r.VisitStatus = 'dispensed';
          applyVisitStatus_(r, step[0], today, true, doc);
          write(r);
        });
      })();

      events.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.idx - b.idx; });
      events.forEach(function (ev) { ev.run(); });
      // One ปรับยอดคงเหลือ today after a physical count (2 short), so the history shows that kind too.
      var counted = supplies[1];
      apply(dayStr(0), counted, 'set', 0, Math.min(2, Math.max(0, counted.qty)), 'นับสต๊อกจริง');

      // ---- Write Stock (final Qty), StockLog, MedDeposits ----
      var stockSheet = getSheet_(CONFIG.SHEETS.STOCK);
      stock.forEach(function (s) {
        var row = { ItemID: s.id, Name: s.name, Category: s.category, Unit: s.unit, Qty: s.qty, CreatedAt: nowStr_(), UpdatedAt: nowStr_(), StockType: s.type, MinQty: s.min, CostPrice: s.cost != null ? s.cost : '' };
        STOCK_PRICE_TIERS.forEach(function (t, k) { row['Price' + t] = s.prices ? s.prices[k] : ''; });
        appendRow_(stockSheet, CONFIG.HEADERS.Stock, row);
      });
      var logIds = nextSeqBlock_('STOCKLOG', logs.length, 5);
      var logSheet = getSheet_(CONFIG.SHEETS.STOCK_LOG);
      var logValues = logs.map(function (lg, k) {
        lg.LogID = 'SL' + logIds[k];
        return CONFIG.HEADERS.StockLog.map(function (h) { return lg[h] !== undefined ? lg[h] : ''; });
      });
      if (logValues.length) {
        var firstLogRow = logSheet.getLastRow() + 1;
        resetNumberFormats_(logSheet, CONFIG.HEADERS.StockLog, firstLogRow, logValues.length);
        logSheet.getRange(firstLogRow, 1, logValues.length, CONFIG.HEADERS.StockLog.length).setValues(logValues);
      }
      var depSheet = getSheet_(CONFIG.SHEETS.MED_DEPOSITS);
      lots.forEach(function (l) {
        appendRow_(depSheet, CONFIG.HEADERS.MedDeposits, {
          DepositID: l.id, Date: l.date, PatientID: l.patient.id, PatientName: l.patient.name, ItemName: l.name, QtyRemaining: l.qty,
          CreatedBy: actor, ItemID: l.itemId, UpdatedAt: nowStr_(), ExpiryDate: l.expiry, RecordID: l.recordId, QtyDeposited: l.qtyDeposited
        });
      });

      // ---- Expenses ----
      var expSheet = getSheet_(CONFIG.SHEETS.EXPENSES);
      for (var e = 0; e < 15; e++) {
        var ec = cats.expense[e % cats.expense.length];
        appendRow_(expSheet, CONFIG.HEADERS.Expenses, { ExpID: 'EX' + nextSeq_('EXPENSE', 5), Date: dayStr(e * 6), Name: ec + ' ประจำเดือน', Category: ec, Amount: 2000 + (e % 5) * 1500, CreatedBy: actor, CreatedAt: nowStr_() });
      }

      // ---- ClinicSettings: only fill keys that are still empty (real company info and logo are kept) ----
      var settingsSheet = getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS);
      var have = {};
      getRows_(settingsSheet).forEach(function (r) { if (String(r.Value || '') !== '') have[r.Key] = true; });
      var defaults = { name: 'VALIN CLINIC', address: '123 ถนนสุขุมวิท แขวงคลองตัน เขตคลองเตย กรุงเทพฯ 10110', phone: '02-123-4567', taxId: '0-1055-12345-67-8', email: 'contact@valinclinic.com' };
      Object.keys(defaults).forEach(function (key) {
        if (!have[key]) appendRow_(settingsSheet, CONFIG.HEADERS.ClinicSettings, { Key: key, Value: defaults[key] });
      });

      invalidateMasterCache_();
      invalidatePatientsLiteCache_();
      invalidateStockLiteCache_();
      bumpDashboardCacheVersion_();
      return { ok: true, message: 'สร้างข้อมูลตัวอย่างเรียบร้อยแล้ว', data: { records: i, stockItems: stock.length, stockLogs: logs.length, deposits: lots.length } };
    } finally {
      lock.releaseLock();
    }
  });
}

/* ======================================================================
   LINE — daily sales summary via the LINE Messaging API (push message).
   LINE Notify was permanently shut down 2025-03-31, so this uses a LINE
   Official Account's Channel Access Token (Script Property
   LINE_CHANNEL_ACCESS_TOKEN) to multicast a push. The message layout
   (Line.html, a Flex "bubble" card) and the plain-text fallback below
   both mirror the exact sectioned layout of the Records-calendar
   day-summary panel (see computeDailySummaryDetail_/dayPanelTemplate) —
   same numbers, same grouping, per the clinic's confirmed final design.

   Round 21: WHO the push goes to changed. It used to go to one single
   fixed id (a Script Property, LINE_TARGET_ID — usually a shared LINE
   group). It now goes to every admin-level Staff member's own LINE
   account instead — see getLineAdminTargets_() immediately below — per
   an explicit client request to restrict this to admins with a
   registered LineID, rather than a shared group anyone could be added
   to. This reuses the exact same Staff.LineID field the Round 20
   webhook already authorizes chat commands against, just filtered
   further down to Level === 'admin' for this specific recipient list
   (the webhook's own chat-command authorization is unchanged — it still
   allows any Active staff member, not just admins; see assumption #31 in
   the project notes for that still-open question).
   ====================================================================== */

/** Whether a Staff row gets the LINE pushes: its LineNotify checkbox (ตั้งค่าพนักงาน > รับข้อมูลผ่าน LINE). A blank cell
 *  (a row from before the column existed) keeps the old rule: admins yes, staff no. */
function staffLineNotify_(r) {
  var v = r.LineNotify;
  if (v === '' || v === undefined || v === null) return r.Level === 'admin';
  return !isFalse_(v);
}

/** Every Staff row the LINE pushes (ส่งข้อมูลไป LINE, stock notices, ...) go to — Active, with a non-empty LineID, and
 *  "รับข้อมูลผ่าน LINE" ticked (any level; it used to be every admin). Returns `{lineId, name}` objects (Round 24: added
 *  `name` so the caller can tell the user WHO the push actually went to,
 *  not just how many — see sendLineDailySummary below). Deliberately
 *  mirrors findLineAuthorizedStaff_()'s Active-row check below for
 *  consistency (an inactive admin's old LineID shouldn't keep receiving
 *  pushes). */
function getLineAdminTargets_() {
  return getRows_(getSheet_(CONFIG.SHEETS.STAFF)).filter(function (r) {
    return staffLineNotify_(r) &&
      r.LineID && String(r.LineID).trim() &&
      (r.Active === true || String(r.Active).toUpperCase() === 'TRUE');
  }).map(function (r) { return { lineId: String(r.LineID).trim(), name: r.Name || '(ไม่มีชื่อ)' }; });
}

function moneyFmt_(n) {
  return Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function getClinicName_() {
  var row = getRows_(getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS)).filter(function (r) { return r.Key === 'name'; })[0];
  return row && row.Value ? row.Value : 'VALIN CLINIC';
}

// Round 18 item 1: mirrors the day panel's new flat, numbered 8-row shape
// (dayPanelTemplate/daySummaryItem in client.js) — 1.1 ยอดชำระทั้งหมด, 1.2
// จำนวนเคส, 1.3 ส่วนแบ่งแพทย์, 1.4 ส่วนแบ่งเซลล์, 2 canula, 3 โปร, 4
// รายการอื่นๆ, 5 ยอดสุทธิ (now the same totalCollected total broken down by
// recipient instead of by payment method — see the client-side comment for
// the identity this relies on). The plain-text fallback has no collapse/
// expand concept, so every group's detail is always printed inline — same
// as before this round, just reorganized/relabeled to match.
function buildPlainSummaryText_(s, clinicName) {
  var lines = [];
  lines.push((clinicName || 'VALIN CLINIC') + ' — สรุปยอดประจำวัน');
  lines.push(s.date);
  lines.push('');
  lines.push('ยอดชำระทั้งหมด: ' + moneyFmt_(s.totalCollected) + ' บาท');
  lines.push('- เงินสด: ' + moneyFmt_(s.cashAmount) + ' บาท');
  lines.push('- เงินโอน: ' + moneyFmt_(s.transferAmount) + ' บาท');
  if (s.cardAmount) lines.push('- บัตรเครดิต: ' + moneyFmt_(s.cardAmount) + ' บาท');
  lines.push('');
  lines.push('จำนวนเคส: ' + s.patientCount + ' คน');
  lines.push('');
  lines.push('ส่วนแบ่งแพทย์ ทั้งหมด: ' + moneyFmt_(s.doctorTotal) + ' บาท');
  if (!s.doctorShares.length) lines.push('ไม่มีรายการ');
  s.doctorShares.forEach(function (d) { lines.push(d.name + (d.topped ? ' *' : '') + ': ' + moneyFmt_(d.amount) + ' บาท'); });
  if (s.hasToppedDoctor) lines.push('* ได้รับตามยอดขั้นต่ำที่คลินิกรับประกัน');
  lines.push('');
  lines.push('ส่วนแบ่งเซลล์ ทั้งหมด: ' + moneyFmt_(s.salesTotal) + ' บาท');
  if (!s.salesShares.length) lines.push('ไม่มีรายการ');
  s.salesShares.forEach(function (d) { lines.push(d.name + ': ' + moneyFmt_(d.amount) + ' บาท'); });
  lines.push('');
  lines.push('ยอด canula (เข็มทู่): ' + moneyFmt_(s.canulaTotal) + ' บาท');
  lines.push('');
  lines.push('ยอดรายการโปรหน้าคลีนิค: ' + moneyFmt_(s.promoAmountTotal) + ' บาท');
  (s.promoItems || []).forEach(function (p) { lines.push(p.name + ' (x' + p.qty + '): ' + moneyFmt_(p.amount) + ' บาท'); });
  lines.push('');
  lines.push('รายการอื่นๆ: ' + moneyFmt_(s.supplierPayTotal) + ' บาท');
  if (!s.otherItems.length && !(s.medicineItems && s.medicineItems.length)) lines.push('ไม่มีรายการ');
  // Round 15 item 3: "ชื่อรายการ จำนวนเงิน" — item name leads, amount
  // follows (was reversed, and only showed the patient name with no item
  // name at all).
  (s.medicineItems || []).forEach(function (m) { lines.push((m.name || 'ยา') + ' (' + m.patientName + '): ' + moneyFmt_(m.amount) + ' บาท'); });
  s.otherItems.forEach(function (o) { lines.push((o.name || 'อื่นๆ') + ' (' + o.patientName + '): ' + moneyFmt_(o.amount) + ' บาท'); });
  lines.push('');
  // ยอดสุทธิ = จำนวนเงินทั้งหมด - ส่วนแบ่งแพทย์ - ส่วนแบ่งเซลล์ (== s.clinicNet;
  // there is no supplier share any more).
  lines.push('ยอดสุทธิ: ' + moneyFmt_(s.clinicNet) + ' บาท');
  lines.push('จำนวนเงินทั้งหมด: ' + moneyFmt_(s.totalCollected) + ' บาท');
  lines.push('- ส่วนแบ่งแพทย์: ' + moneyFmt_(s.doctorTotal) + ' บาท');
  lines.push('- ส่วนแบ่งเซลล์: ' + moneyFmt_(s.salesTotal) + ' บาท');
  return lines.join('\n');
}

/** Builds the one Flex Message object (or its plain-text fallback) for a
 *  day's summary — shared by the push button (sendLineDailySummary), the
 *  daily time-based trigger, and (Round 20 item 2) the new webhook chat
 *  commands below, so every surface that sends a summary to LINE renders it
 *  through the exact same code path. */
function buildLineSummaryMessage_(summary, clinicName) {
  try {
    var tpl = HtmlService.createTemplateFromFile('Line');
    tpl.data = summary;
    tpl.clinicName = clinicName;
    return JSON.parse(tpl.evaluate().getContent());
  } catch (e) {
    return { type: 'text', text: buildPlainSummaryText_(summary, clinicName) }; // fallback if Line.html ever fails to evaluate
  }
}

/* ---------------------------------------------------------------------
   หน้าสต๊อกมือถือ (StockView.html, doGet ?page=stock&t=...): read-only, no login. The link carries its own expiry, signed
   with a secret Script Property, so it works for 24 hours without storing anything; the LINE messages hand out a fresh one.
   No ราคาทุน on the page (the link may be forwarded).
   --------------------------------------------------------------------- */
var STOCK_LINK_HOURS_ = 24;
function stockLinkSecret_() {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty(CONFIG.PROPS.STOCK_LINK_SECRET);
  if (!secret) { secret = Utilities.getUuid() + Utilities.getUuid(); props.setProperty(CONFIG.PROPS.STOCK_LINK_SECRET, secret); }
  return secret;
}
function stockLinkSig_(expiry) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('stock:' + expiry, stockLinkSecret_())).replace(/=+$/, '');
}
/** A token valid for STOCK_LINK_HOURS_: "<expiry ms, base 36>.<signature>". */
function makeStockLinkToken_() {
  var expiry = (Date.now() + STOCK_LINK_HOURS_ * 3600 * 1000).toString(36);
  return expiry + '.' + stockLinkSig_(expiry);
}
function isStockLinkTokenValid_(token) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2 || !parts[0] || !parts[1]) return false;
  var expiry = parseInt(parts[0], 36);
  if (!(expiry > Date.now())) return false;
  return stockLinkSig_(parts[0]) === parts[1];
}
/** docs/index.html on GitHub Pages: opens this web app full-screen in an iframe (no Apps Script banner) and passes the ?query on. */
var STOCK_PAGE_BASE_URL_ = 'https://ethermorphcorp-cloud.github.io/VALIN-Clinic/';
/** What the stock-page links start with: PUBLIC_URL, else the Pages wrapper; 'off' = the /exec URL (APP_URL, else this deployment's). */
function stockBaseUrl_() {
  var props = PropertiesService.getScriptProperties();
  var pub = String(props.getProperty(CONFIG.PROPS.PUBLIC_URL) || '').trim();
  if (pub.toLowerCase() === 'off') return props.getProperty(CONFIG.PROPS.APP_URL) || ScriptApp.getService().getUrl();
  return pub || STOCK_PAGE_BASE_URL_;
}
/** The link to the stock page (fresh 24-hour token), optionally opened on a search. */
function stockPageUrl_(q) {
  var base = stockBaseUrl_();
  return base + '?page=stock&t=' + encodeURIComponent(makeStockLinkToken_()) + (q ? '&q=' + encodeURIComponent(q) : '');
}
/** Every stock item for the page: name, category, unit, type, qty, min (no cost). */
function stockViewItems_() {
  return getRows_(getSheet_(CONFIG.SHEETS.STOCK)).map(function (r) {
    return { name: String(r.Name || ''), cat: String(r.Category || ''), unit: String(r.Unit || ''), packUnit: stockPack_(r).unit, packSize: stockPack_(r).size, type: stockTypeOf_(r), qty: Number(r.Qty) || 0, min: numOrNull_(r.MinQty) };
  });
}
/** The company logo (ตั้งค่าคลินิก > ข้อมูลบริษัท) as a data URI for pages served without a login; '' when there is none. */
function getClinicLogoUrl_() {
  try {
    var row = getRows_(getSheet_(CONFIG.SHEETS.CLINIC_SETTINGS)).filter(function (r) { return r.Key === 'logoFileId'; })[0];
    if (!row || !row.Value) return '';
    var blob = DriveApp.getFileById(row.Value).getBlob();
    var uri = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
    // The page prints it unescaped (<?!= ?>: the escaping <?= ?> turns a data: URL in src into a broken image), so only a plain image data URI goes out.
    return /^data:image\/[a-z0-9.+-]+;base64,[A-Za-z0-9+\/=]+$/.test(uri) ? uri : '';
  } catch (e) {
    return '';
  }
}
function renderStockPage_(token, q) {
  var tpl = HtmlService.createTemplateFromFile('StockView');
  tpl.valid = isStockLinkTokenValid_(token);
  tpl.q = String(q || '').slice(0, 100);
  tpl.clinicName = getClinicName_();
  tpl.logoUrl = tpl.valid ? getClinicLogoUrl_() : '';
  tpl.updated = nowThai_();
  tpl.selfUrl = stockBaseUrl_() +
    '?page=stock&t=' + encodeURIComponent(String(token || '')) + (q ? '&q=' + encodeURIComponent(tpl.q) : '');
  tpl.itemsJson = tpl.valid ? JSON.stringify(stockViewItems_()).replace(/</g, '\\u003c') : '[]';
  return tpl.evaluate()
    .setTitle('สต๊อกทั้งหมด | ' + tpl.clinicName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------------------------------------------------------------
   LINE — stock messages (Flex bubbles built here, not in a template):
   - สต๊อกใกล้หมด: every item whose stock is below its จำนวนขั้นต่ำ (or is out), by type. Only in reply to the chat command
     "เช็ค stock ใกล้หมด" (no longer sent with the daily summary).
   - ปรับจำนวนสต๊อก: what a จัดซื้อ / อัพเดตสต๊อก / ปรับสต๊อก just changed — each item's change and what is left. Pushed to
     the same admins as the daily summary, after the save (a LINE failure never fails the save).
   --------------------------------------------------------------------- */
var STOCK_TYPE_TH_ = { medicine: 'ยา', oral: 'ยาทาน', supply: 'เวชภัณฑ์' };
var LINE_ROWS_MAX_ = 30; // a bubble has a size limit; longer lists end with "และอีก N รายการ"

function qtyFmt_(n) { return (Math.round((Number(n) || 0) * 100) / 100).toLocaleString('en-US'); }
/**
 * A stock quantity (small units) as หน่วยใหญ่ + หน่วยย่อย — "2 กล่อง 2 ขวด" — for x = {unit, packUnit, packSize}. Without a pack, or at 0 /
 * below, it is the number and the unit (bare: the number only).
 */
function qtyPackText_(qty, x, bare) {
  var n = Number(qty) || 0, size = Number(x && x.packSize) || 1, unit = (x && x.unit) || '';
  if (!(size > 1) || n <= 0) return qtyFmt_(n) + (!bare && unit ? ' ' + unit : '');
  var whole = Math.floor(n / size + 1e-9), rest = round2_(n - whole * size);
  if (!whole) return qtyFmt_(rest) + ' ' + unit;
  return qtyFmt_(whole) + ' ' + x.packUnit + (rest ? ' ' + qtyFmt_(rest) + ' ' + unit : '');
}
function lineText_(text, o) { return Object.assign({ type: 'text', text: String(text === '' || text == null ? '-' : text), size: 'sm', color: '#1C2440', wrap: true }, o || {}); }
/** sub: one line, or an array of lines (blank ones left out). */
function lineHeader_(title, sub, color) {
  var subs = [].concat(sub).filter(function (t) { return t != null && t !== ''; });
  return { type: 'box', layout: 'vertical', backgroundColor: color || '#1E3A72', paddingAll: '16px', contents: [
    lineText_(title, { color: '#FFFFFF', weight: 'bold', size: 'lg' })
  ].concat(subs.map(function (t, i) { return lineText_(t, { color: '#E2E6EE', size: 'xs', margin: i ? 'xs' : 'sm' }); })) };
}
/** {itemId, name, type, unit, min, before, after, delta} for one item whose stock went from `before` to `after`. */
function stockMove_(item, before, after) {
  return { itemId: item.ItemID, name: item.Name, type: stockTypeOf_(item), unit: item.Unit || '', packUnit: stockPack_(item).unit, packSize: stockPack_(item).size, min: numOrNull_(item.MinQty),
    before: round2_(before), after: round2_(after), delta: round2_(after - before) };
}
function isLowStock_(qty, min) { return qty <= 0 || (min != null && qty < min); }

/** ราคาขาย of qty small units of a stock item: the tier by whole packs (Price1..Price50; below the lowest set tier, that one), the rest at SmallPrice. */
function stockSaleAmount_(s, qty) { return stockSaleRate_(s, qty).amount; }
/**
 * The stock's ราคาขาย for `qty` small units, with the prices behind it: {size, packUnit, price (per pack, or per unit without one — the
 * tier by whole packs), small (per small unit; SmallPrice, or price ÷ size when blank), amount}.
 */
function stockSaleRate_(s, qty) {
  var pk = stockPack_(s), packs = Math.floor(qty / pk.size + 1e-9), pick = null, first = null;
  STOCK_PRICE_TIERS.forEach(function (t) {
    var p = numOrNull_(s && s['Price' + t]);
    if (p == null) return;
    if (first == null) first = p;
    if (t <= packs) pick = p;
  });
  var price = Number(pick != null ? pick : first) || 0, small = pk.size > 1 ? numOrNull_(s.SmallPrice) : null;
  return { size: pk.size, packUnit: pk.unit, price: price, small: pk.size > 1 ? round2_(small != null ? small : price / pk.size) : price, amount: packAmount_(qty, pk.size, price, small) };
}
/** Items whose stock is below their จำนวนขั้นต่ำ, or out — [{name, type, unit, qty, min}], most short first within each type. */
function lowStockItems_() {
  var typeOrder = { medicine: 0, oral: 1, supply: 2 };
  return getRows_(getSheet_(CONFIG.SHEETS.STOCK)).map(function (s) {
    return { name: s.Name, type: stockTypeOf_(s), unit: s.Unit || '', packUnit: stockPack_(s).unit, packSize: stockPack_(s).size, qty: Number(s.Qty) || 0, min: numOrNull_(s.MinQty) };
  }).filter(function (x) { return isLowStock_(x.qty, x.min); }).sort(function (a, b) {
    var ra = a.min ? a.qty / a.min : (a.qty <= 0 ? -1 : 1), rb = b.min ? b.qty / b.min : (b.qty <= 0 ? -1 : 1);
    return typeOrder[a.type] - typeOrder[b.type] || ra - rb || String(a.name).localeCompare(String(b.name), 'th');
  });
}

function nowThai_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Bangkok', 'yyyy-MM-dd HH:mm'); }

/** Flex: สต๊อกใกล้หมด — grouped by type, each row: name | คงเหลือ (red when out) | ขั้นต่ำ. */
function stockLinkFooter_(url, extra) {
  var buttons = (extra || []).concat(url ? [{ type: 'button', style: 'secondary', height: 'sm', action: { type: 'uri', label: 'ดูสต๊อกคลีนิคทั้งหมด', uri: url } }] : []);
  return buttons.length ? { type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '12px', contents: buttons } : null;
}
/** The link for a LINE message, or '' when it cannot be made (the message still goes without the button). */
function stockLinkSafe_(q) { try { return stockPageUrl_(q); } catch (e) { console.error('stock link: ' + e); return ''; } }

function buildLowStockMessage_(items, clinicName, url) {
  var out = items.filter(function (x) { return x.qty <= 0; }).length;
  var body = [];
  if (!items.length) {
    body.push({ type: 'box', layout: 'vertical', paddingAll: '14px', cornerRadius: '10px', backgroundColor: '#E7F5EC', contents: [
      lineText_('✓ ทุกรายการมีจำนวนไม่ต่ำกว่าขั้นต่ำ', { color: '#357552', weight: 'bold' })
    ] });
  } else {
    body.push({ type: 'box', layout: 'horizontal', spacing: 'sm', contents: [
      { type: 'box', layout: 'vertical', flex: 1, paddingAll: '10px', cornerRadius: '10px', backgroundColor: '#FBF1DE', contents: [
        lineText_('ต่ำกว่าขั้นต่ำ', { size: 'xxs', color: '#B4791E' }), lineText_(String(items.length - out) + ' รายการ', { weight: 'bold', color: '#B4791E' })] },
      { type: 'box', layout: 'vertical', flex: 1, paddingAll: '10px', cornerRadius: '10px', backgroundColor: '#FBEBEB', contents: [
        lineText_('หมดแล้ว', { size: 'xxs', color: '#AC4143' }), lineText_(String(out) + ' รายการ', { weight: 'bold', color: '#AC4143' })] }
    ] });
    var shown = items.slice(0, LINE_ROWS_MAX_);
    ['medicine', 'oral', 'supply'].forEach(function (t) {
      var list = shown.filter(function (x) { return x.type === t; });
      if (!list.length) return;
      body.push({ type: 'box', layout: 'horizontal', margin: 'lg', contents: [
        lineText_(STOCK_TYPE_TH_[t] + ' (' + items.filter(function (x) { return x.type === t; }).length + ')', { weight: 'bold', size: 'sm', color: '#1E3A72', flex: 6 }),
        lineText_('คงเหลือ', { size: 'xxs', color: '#8891AC', align: 'end', flex: 3 }), lineText_('ขั้นต่ำ', { size: 'xxs', color: '#8891AC', align: 'end', flex: 3 })
      ] });
      body.push({ type: 'separator', margin: 'sm', color: '#E4E8F1' });
      list.forEach(function (x) {
        body.push({ type: 'box', layout: 'horizontal', margin: 'sm', contents: [
          lineText_(x.name, { size: 'sm', flex: 6 }),
          lineText_(qtyPackText_(x.qty, x), { size: 'sm', weight: 'bold', align: 'end', flex: 3, color: x.qty <= 0 ? '#AC4143' : '#B4791E' }),
          lineText_(x.min == null ? '-' : qtyPackText_(x.min, x, true), { size: 'sm', align: 'end', flex: 3, color: '#8891AC' })
        ] });
      });
    });
    if (items.length > shown.length) body.push(lineText_('และอีก ' + (items.length - shown.length) + ' รายการ — ดูทั้งหมดในเมนู จัดการสินค้า/บริการ', { size: 'xs', color: '#8891AC', margin: 'lg' }));
  }
  return {
    type: 'flex',
    altText: (clinicName || 'VALIN CLINIC') + ' สต๊อกคลีนิคใกล้หมด ' + items.length + ' รายการ',
    contents: withFooter_({ type: 'bubble', size: 'mega',
      header: lineHeader_('สต๊อกคลีนิคใกล้หมด', (clinicName || 'VALIN CLINIC') + ' · ' + nowThai_(), '#1E3A72'),
      body: { type: 'box', layout: 'vertical', paddingAll: '16px', contents: body } }, stockLinkFooter_(url))
  };
}
function withFooter_(bubble, footer) { if (footer) bubble.footer = footer; return bubble; }

/** Flex: สต๊อกปัจจุบัน — counts per type, ต่ำกว่าขั้นต่ำ / หมดแล้ว, and buttons: เช็ค stock ใกล้หมด, ดูสต๊อกทั้งหมด (24-hour link). */
function buildStockOverviewMessage_(items, clinicName, url) {
  var tile = function (label, value, bg, fg) {
    return { type: 'box', layout: 'vertical', flex: 1, paddingAll: '10px', cornerRadius: '10px', backgroundColor: bg, contents: [lineText_(label, { size: 'xxs', color: fg }), lineText_(value, { weight: 'bold', color: fg })] };
  };
  var count = function (t) { return items.filter(function (x) { return x.type === t; }).length + ' รายการ'; };
  var out = items.filter(function (x) { return x.qty <= 0; }).length, low = items.filter(function (x) { return x.qty > 0 && isLowStock_(x.qty, x.min); }).length;
  return {
    type: 'flex', altText: (clinicName || 'VALIN CLINIC') + ' สต๊อกคลีนิคปัจจุบัน ' + items.length + ' รายการ',
    contents: withFooter_({ type: 'bubble', size: 'mega',
      header: lineHeader_('สต๊อกคลีนิคปัจจุบัน', (clinicName || 'VALIN CLINIC') + ' · ' + nowThai_(), '#1E3A72'),
      body: { type: 'box', layout: 'vertical', paddingAll: '16px', spacing: 'md', contents: [
        { type: 'box', layout: 'horizontal', spacing: 'sm', contents: [tile('ยา', count('medicine'), '#E9EDF7', '#1E3A72'), tile('ยาทาน', count('oral'), '#E9EDF7', '#1E3A72'), tile('เวชภัณฑ์', count('supply'), '#E9EDF7', '#1E3A72')] },
        { type: 'box', layout: 'horizontal', spacing: 'sm', contents: [tile('ต่ำกว่าขั้นต่ำ', low + ' รายการ', '#FBF1DE', '#B4791E'), tile('หมดแล้ว', out + ' รายการ', '#FBEBEB', '#AC4143')] },
        lineText_('ค้นหาเฉพาะรายการ: พิมพ์ "สต๊อก <ชื่อยา>" เช่น สต๊อก โบท็อกซ์', { size: 'xs', color: '#8891AC' })
      ] } }, stockLinkFooter_(url, [{ type: 'button', style: 'primary', color: '#1E3A72', height: 'sm', action: { type: 'message', label: 'ดูรายการใกล้หมด', text: 'เช็ค stock ใกล้หมด' } }]))
  };
}

/** The items whose name / category contains q, most short first. */
function searchStockItems_(items, q) {
  var ql = String(q || '').trim().toLowerCase(), order = function (x) { return x.qty <= 0 ? 0 : (isLowStock_(x.qty, x.min) ? 1 : 2); };
  return items.filter(function (x) { return (x.name + ' ' + x.cat).toLowerCase().indexOf(ql) > -1; })
    .sort(function (a, b) { return order(a) - order(b) || String(a.name).localeCompare(String(b.name), 'th'); });
}

/** Flex: ผลค้นหาสต๊อก — name (type) | คงเหลือ (amber / red when low / out) | ขั้นต่ำ, up to LINE_ROWS_MAX_, button to the page on that search. */
function buildStockSearchMessage_(q, found, clinicName, url) {
  var shown = found.slice(0, LINE_ROWS_MAX_), body = [];
  if (!found.length) {
    body.push(lineText_('ไม่พบรายการที่ชื่อมีคำว่า "' + q + '"', { color: '#8891AC' }));
  } else {
    body.push({ type: 'box', layout: 'horizontal', contents: [
      lineText_('รายการ', { size: 'xxs', color: '#8891AC', flex: 6 }), lineText_('คงเหลือ', { size: 'xxs', color: '#8891AC', align: 'end', flex: 3 }),
      lineText_('ขั้นต่ำ', { size: 'xxs', color: '#8891AC', align: 'end', flex: 3 })] });
    body.push({ type: 'separator', margin: 'sm', color: '#E4E8F1' });
    shown.forEach(function (x) {
      var color = x.qty <= 0 ? '#AC4143' : (isLowStock_(x.qty, x.min) ? '#B4791E' : '#1C2440');
      body.push({ type: 'box', layout: 'horizontal', margin: 'md', contents: [
        { type: 'box', layout: 'vertical', flex: 6, contents: [lineText_(x.name, { size: 'sm' }), lineText_(STOCK_TYPE_TH_[x.type] + (x.cat ? ' · ' + x.cat : ''), { size: 'xxs', color: '#8891AC' })] },
        lineText_(qtyPackText_(x.qty, x), { size: 'sm', weight: 'bold', align: 'end', flex: 3, color: color }),
        lineText_(x.min == null ? '-' : qtyPackText_(x.min, x, true), { size: 'sm', align: 'end', flex: 3, color: '#8891AC' })] });
    });
    if (found.length > shown.length) body.push(lineText_('และอีก ' + (found.length - shown.length) + ' รายการ — กดดูทั้งหมดด้านล่าง', { size: 'xs', color: '#8891AC', margin: 'lg' }));
  }
  return {
    type: 'flex', altText: (clinicName || 'VALIN CLINIC') + ' สต๊อกคลีนิค "' + q + '" ' + found.length + ' รายการ',
    contents: withFooter_({ type: 'bubble', size: 'mega',
      header: lineHeader_('ผลค้นหาสต๊อกคลีนิค "' + q + '"', found.length + ' รายการ · ' + nowThai_(), '#1E3A72'),
      body: { type: 'box', layout: 'vertical', paddingAll: '16px', contents: body } }, stockLinkFooter_(url))
  };
}

/** Flex: ปรับจำนวนสต๊อก — info {title, sub (a line or lines), date, by (session), moves:[stockMove_ (+ detail)]}; each row: name (type · detail) | +/− change | คงเหลือ. */
function buildStockChangeMessage_(info, clinicName) {
  var moves = info.moves || [], shown = moves.slice(0, LINE_ROWS_MAX_);
  var inQty = 0, outQty = 0;
  moves.forEach(function (m) { if (m.delta > 0) inQty += m.delta; else outQty -= m.delta; });
  var body = [
    { type: 'box', layout: 'horizontal', contents: [
      lineText_('รายการ', { size: 'xxs', color: '#8891AC', flex: 6 }), lineText_('เปลี่ยนแปลง', { size: 'xxs', color: '#8891AC', align: 'end', flex: 3 }),
      lineText_('คงเหลือ', { size: 'xxs', color: '#8891AC', align: 'end', flex: 3 })] },
    { type: 'separator', margin: 'sm', color: '#E4E8F1' }
  ];
  shown.forEach(function (m) {
    var low = isLowStock_(m.after, m.min);
    body.push({ type: 'box', layout: 'horizontal', margin: 'md', contents: [
      { type: 'box', layout: 'vertical', flex: 6, contents: [
        lineText_(m.name, { size: 'sm' }),
        lineText_(STOCK_TYPE_TH_[m.type] + (m.detail ? ' · ' + m.detail : '') + (low ? ' · ' + (m.after <= 0 ? 'หมด' : 'ต่ำกว่าขั้นต่ำ ' + qtyPackText_(m.min, m, true)) : ''), { size: 'xxs', color: low ? '#AC4143' : '#8891AC' })] },
      lineText_((m.delta > 0 ? '+' : (m.delta < 0 ? '−' : '')) + qtyPackText_(Math.abs(m.delta), m, true), { size: 'sm', weight: 'bold', align: 'end', flex: 3, color: m.delta > 0 ? '#357552' : (m.delta < 0 ? '#AC4143' : '#8891AC') }),
      lineText_(qtyPackText_(m.after, m), { size: 'sm', align: 'end', flex: 3, weight: 'bold', color: low ? '#AC4143' : '#1C2440' })
    ] });
  });
  if (moves.length > shown.length) body.push(lineText_('และอีก ' + (moves.length - shown.length) + ' รายการ', { size: 'xs', color: '#8891AC', margin: 'lg' }));
  body.push({ type: 'separator', margin: 'lg', color: '#E4E8F1' });
  body.push({ type: 'box', layout: 'horizontal', margin: 'md', contents: [
    lineText_(moves.length + ' รายการ', { size: 'xs', color: '#3D4568', flex: 4 }),
    lineText_((inQty ? 'เข้า +' + qtyFmt_(inQty) : '') + (inQty && outQty ? ' · ' : '') + (outQty ? 'ออก −' + qtyFmt_(outQty) : '') || 'ไม่เปลี่ยน', { size: 'xs', color: '#3D4568', align: 'end', flex: 8 })] });
  var by = info.by ? (info.by.name || info.by.username || '') : '';
  return {
    type: 'flex',
    altText: (clinicName || 'VALIN CLINIC') + ' ' + info.title + ' ' + moves.length + ' รายการ',
    contents: { type: 'bubble', size: 'mega',
      header: lineHeader_(info.title, [].concat(info.sub || []).concat(['วันที่ ' + (info.date || todayStr_()) + (by ? ' · โดย ' + by : '')]), '#1E3A72'),
      body: { type: 'box', layout: 'vertical', paddingAll: '16px', contents: body } }
  };
}

/** Pushes messages (max 5) to the admins with a LINE ID. Returns {sent, skipped}; never throws. */
function pushLineToAdmins_(messages) {
  try {
    var channelToken = PropertiesService.getScriptProperties().getProperty(CONFIG.PROPS.LINE_CHANNEL_ACCESS_TOKEN);
    if (!channelToken) return { sent: 0, skipped: 'ยังไม่ได้ตั้งค่า LINE' };
    var targets = getLineAdminTargets_();
    if (!targets.length) return { sent: 0, skipped: 'ยังไม่มีใครติ๊ก "รับข้อมูลผ่าน LINE" (พร้อม LINE ID)' };
    var resp = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/multicast', {
      method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + channelToken },
      payload: JSON.stringify({ to: targets.map(function (t) { return t.lineId; }), messages: messages.slice(0, 5) }), muteHttpExceptions: true
    });
    if (resp.getResponseCode() >= 300) { console.error('LINE push failed: ' + resp.getContentText()); return { sent: 0, skipped: 'LINE ' + resp.getResponseCode() }; }
    return { sent: targets.length };
  } catch (e) {
    console.error('LINE push error: ' + e);
    return { sent: 0, skipped: String(e) };
  }
}
/** After ตรวจรับใบสั่งซื้อ: tell the admins on LINE what came in (no-op without LINE set up; never throws). */
function notifyStockChange_(info) {
  try {
    if (!info.moves || !info.moves.length) return;
    pushLineToAdmins_([buildStockChangeMessage_(info, getClinicName_())]);
  } catch (e) { console.error('notifyStockChange_: ' + e); }
}
/**
 * The day's stock changes (StockLog rows saved that day, CreatedAt; not a new item's opening stock), one per item: [stockMove_] with the
 * day's net change, คงเหลือ = now, and detail = the net per source — รับ (ตรวจรับใบสั่งซื้อ), ใช้ (บันทึกการรักษา / จัดยา-เบิกยา),
 * ปรับ (ปรับ/อัพเดต/นำเข้าสต๊อก). They go out once with the daily LINE summary (LINE's monthly quota).
 */
function dayStockMoves_(date) {
  var bucket = { purchase: 'รับ', record: 'ใช้', withdraw: 'ใช้' }, sum = {}, order = [];
  getRows_(getSheet_(CONFIG.SHEETS.STOCK_LOG)).forEach(function (l) {
    if (dateStr_(l.CreatedAt) !== date || l.Kind === 'opening') return;
    var a = sum[l.ItemID];
    if (!a) { a = sum[l.ItemID] = { net: 0, 'รับ': 0, 'ใช้': 0, 'ปรับ': 0 }; order.push(l.ItemID); }
    var d = (Number(l.QtyIn) || 0) - (Number(l.QtyOut) || 0);
    a.net += d;
    a[bucket[l.Kind] || 'ปรับ'] += d;
  });
  var byId = {};
  getRows_(getSheet_(CONFIG.SHEETS.STOCK)).forEach(function (s) { byId[s.ItemID] = s; });
  return order.filter(function (id) { return byId[id] && round2_(sum[id].net); }).map(function (id) {
    var q = Number(byId[id].Qty) || 0, a = sum[id], m = stockMove_(byId[id], q - a.net, q);
    m.detail = ['รับ', 'ใช้', 'ปรับ'].filter(function (k) { return round2_(a[k]); })
      .map(function (k) { return k + ' ' + (a[k] > 0 ? '+' : '−') + qtyPackText_(Math.abs(round2_(a[k])), m, true); }).join(' · ');
    return m;
  });
}

/** token may be omitted when called from a time-based trigger (no logged-in user).
 *  Round 22: pushes to every admin-level, Active Staff row's own LineID
 *  (getLineAdminTargets_()) instead of one fixed Script Property id — see
 *  the LINE section's block comment above for why. Round 24: the returned
 *  success message now also names WHO it was sent to, not just how many —
 *  so the "ส่งข้อมูลไป LINE" button's toast lets the clicker immediately
 *  confirm the right admins received it. */
function sendLineDailySummary(token, dateStr) {
  return safeCall_(function () {
    var session = token ? requireAuth_(token, 'staff') : null;
    var props = PropertiesService.getScriptProperties();
    var channelToken = props.getProperty(CONFIG.PROPS.LINE_CHANNEL_ACCESS_TOKEN);
    if (!channelToken) throw new Error('ยังไม่ได้ตั้งค่า LINE_CHANNEL_ACCESS_TOKEN ใน Script Properties');

    var targets = getLineAdminTargets_();
    if (!targets.length) throw new Error('ยังไม่มีใครที่รับข้อมูลผ่าน LINE — ที่ ตั้งค่าคลินิก > ตั้งค่าพนักงาน ให้พิมพ์ "Line ID ของฉัน" ในแชท LINE เพื่อรับรหัสของตนเอง แล้วนำไปกรอกในช่อง LINE ID ของบัญชีนั้น และติ๊ก "รับข้อมูลผ่าน LINE"');
    var targetIds = targets.map(function (t) { return t.lineId; });
    var targetNames = targets.map(function (t) { return t.name; });

    var date = dateStr || todayStr_();
    var summary = computeDailySummaryDetail_(date);
    var clinicName = getClinicName_();
    var message = buildLineSummaryMessage_(summary, clinicName);
    // The day's stock changes (when there are any) go first, the daily summary last.
    var messages = [message];
    try {
      var moves = dayStockMoves_(date);
      if (moves.length) messages.unshift(buildStockChangeMessage_({ title: 'สต๊อกที่มีการเปลี่ยนแปลงวันนี้', sub: 'รับ = ตรวจรับใบสั่งซื้อ · ใช้ = การรักษา/จัดยา · ปรับ = ปรับ/อัพเดตสต๊อก', date: date, moves: moves }, clinicName));
    } catch (e) { console.error('stock-change message: ' + e); }

    // LINE's multicast endpoint accepts up to 500 user ids in a single
    // call, so N registered admins costs 1 API call, not N pushes.
    var resp = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/multicast', {
      method: 'post', contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + channelToken },
      payload: JSON.stringify({ to: targetIds, messages: messages }),
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() >= 300) throw new Error('ส่งข้อความ LINE ไม่สำเร็จ: ' + resp.getContentText());
    writeAudit_(session, 'LINE_PUSH', 'Summary', date, 'to ' + targetIds.length + ' admin(s): ' + targetNames.join(', '));
    return {
      ok: true,
      message: 'ส่ง' + (messages.length > 1 ? 'สต๊อกที่มีการเปลี่ยนแปลง และ' : '') + 'สรุปยอดประจำวันไปยัง LINE เรียบร้อยแล้ว (' + targetIds.length + ' คน: ' + targetNames.join(', ') + ')',
      recipientCount: targetIds.length,
      recipientNames: targetNames
    };
  });
}

/**
 * Admin: checks the LINE set-up and reports each item {label, status: 'ok' | 'warn' | 'error', detail}: the Script Properties
 * (LINE_CHANNEL_ACCESS_TOKEN is tried against LINE, APP_URL's format), the webhook URL registered in LINE vs this app, the
 * admins' LINE IDs, and the daily trigger. Secrets are never returned.
 */
function checkLineSetup(token) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    var props = PropertiesService.getScriptProperties(), checks = [];
    var add = function (label, status, detail) { checks.push({ label: label, status: status, detail: detail }); };
    var short = function (u) { return String(u).replace(/(macros\/s\/.{6}).*(.{6}\/exec)$/, '$1…$2'); };
    var channelToken = props.getProperty(CONFIG.PROPS.LINE_CHANNEL_ACCESS_TOKEN);
    var line = function (path) {
      var r = UrlFetchApp.fetch('https://api.line.me/v2/bot/' + path, { method: 'get', headers: { Authorization: 'Bearer ' + channelToken }, muteHttpExceptions: true });
      var body = {}; try { body = JSON.parse(r.getContentText() || '{}'); } catch (e) { body = {}; }
      return { code: r.getResponseCode(), body: body };
    };
    // 1. token, tried against LINE
    if (!channelToken) {
      add('LINE_CHANNEL_ACCESS_TOKEN', 'error', 'ยังไม่ได้ตั้งค่า Script Property นี้');
    } else {
      try {
        var info = line('info');
        if (info.code === 200) add('LINE_CHANNEL_ACCESS_TOKEN', 'ok', 'ใช้งานได้ · บัญชี ' + (info.body.displayName || '-') + (info.body.basicId ? ' (' + info.body.basicId + ')' : ''));
        else if (info.code === 401) add('LINE_CHANNEL_ACCESS_TOKEN', 'error', 'LINE ไม่รับ token นี้ (401) — ตรวจว่าคัดลอกครบ และเป็น Channel access token (long-lived) ของ channel Messaging API');
        else add('LINE_CHANNEL_ACCESS_TOKEN', 'warn', 'ตรวจกับ LINE ไม่สำเร็จ (HTTP ' + info.code + ')');
      } catch (e) { add('LINE_CHANNEL_ACCESS_TOKEN', 'warn', 'เชื่อมต่อ LINE ไม่ได้: ' + e.message); }
    }
    // 2. APP_URL
    var appUrl = String(props.getProperty(CONFIG.PROPS.APP_URL) || '');
    var thisUrl = ''; try { thisUrl = ScriptApp.getService().getUrl() || ''; } catch (e) { thisUrl = ''; }
    if (!appUrl) add('APP_URL', 'warn', 'ยังไม่ได้ตั้ง — ลิงก์หน้าสต๊อกใช้ ' + short(stockBaseUrl_()));
    else if (!/^https:\/\/script\.google\.com\/(a\/[^/]+\/)?macros\/s\/[^/\s]+\/exec$/.test(appUrl)) add('APP_URL', 'error', 'รูปแบบไม่ถูกต้อง — ต้องเป็น https://script.google.com/macros/s/…/exec (ไม่มีช่องว่างหรือ / ต่อท้าย)');
    else add('APP_URL', 'ok', short(appUrl));
    // 3. the webhook registered in LINE
    if (channelToken) {
      try {
        var wh = line('channel/webhook/endpoint');
        if (wh.code !== 200) add('Webhook ใน LINE', 'warn', 'อ่านค่าจาก LINE ไม่ได้ (HTTP ' + wh.code + ')');
        else if (!wh.body.endpoint) add('Webhook ใน LINE', 'error', 'ยังไม่ได้ตั้ง Webhook URL ใน LINE Developers Console');
        else {
          var expected = appUrl || thisUrl, same = !expected || wh.body.endpoint === expected;
          add('Webhook ใน LINE', wh.body.active && same ? 'ok' : 'warn',
            (wh.body.active ? 'เปิด Use webhook แล้ว' : 'ยังไม่ได้เปิด Use webhook') + ' · ' + (same ? 'URL ตรงกับแอปนี้' : 'URL ไม่ตรงกับแอปนี้ (' + short(wh.body.endpoint) + ')'));
        }
      } catch (e) { add('Webhook ใน LINE', 'warn', 'ตรวจไม่สำเร็จ: ' + e.message); }
    }
    // 4. who gets the pushes
    var targets = getLineAdminTargets_();
    add('ผู้รับข้อความ (ติ๊ก "รับข้อมูลผ่าน LINE" และกรอก LINE ID)', targets.length ? 'ok' : 'error',
      targets.length ? targets.length + ' คน: ' + targets.map(function (t) { return t.name; }).join(', ') : 'ยังไม่มี — กรอก LINE ID แล้วติ๊ก "รับข้อมูลผ่าน LINE" ที่ ตั้งค่าคลินิก > ตั้งค่าพนักงาน (พิมพ์ "Line ID ของฉัน" ในแชทเพื่อดู ID)');
    var chatOnly = getRows_(getSheet_(CONFIG.SHEETS.STAFF)).filter(function (r) { return r.LineID && String(r.LineID).trim() && !staffLineNotify_(r); }).length;
    if (chatOnly) add('ใช้คำสั่งแชทได้ แต่ไม่รับข้อความแจ้งเตือนอัตโนมัติ', 'ok', chatOnly + ' คน (กรอก LINE ID แล้ว แต่ไม่ได้ติ๊ก "รับข้อมูลผ่าน LINE")');
    // 5. link secret + the daily trigger
    add('STOCK_LINK_SECRET', 'ok', props.getProperty(CONFIG.PROPS.STOCK_LINK_SECRET) ? 'มีแล้ว (สร้างอัตโนมัติ)' : 'จะสร้างอัตโนมัติตอนสร้างลิงก์ครั้งแรก — ไม่ต้องตั้งเอง');
    try {
      var trig = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'sendLineDailySummaryTrigger_'; });
      add('ส่งสรุปอัตโนมัติรายวัน', trig.length ? 'ok' : 'warn', trig.length ? 'ตั้งเวลาไว้แล้ว' : 'ยังไม่ได้ตั้งเวลา (ปุ่ม "ตั้งเวลาส่งอัตโนมัติ" ด้านล่าง)');
    } catch (e) { add('ส่งสรุปอัตโนมัติรายวัน', 'warn', 'อ่านตัวตั้งเวลาไม่ได้: ' + e.message); }
    return { ok: true, data: { checks: checks, ok: checks.every(function (c) { return c.status !== 'error'; }) } };
  });
}

/** Wrapper with no params, for use as a time-based trigger handler. */
function sendLineDailySummaryTrigger_() {
  sendLineDailySummary(null, todayStr_());
}

/** Admin utility: install/replace a daily time-based trigger that sends the summary automatically. */
function installDailyLineSummaryTrigger(token, hour) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'sendLineDailySummaryTrigger_') ScriptApp.deleteTrigger(t);
    });
    ScriptApp.newTrigger('sendLineDailySummaryTrigger_').timeBased().atHour(hour || 20).everyDays(1).create();
    return { ok: true, message: 'ตั้งเวลาส่งสรุปยอด LINE อัตโนมัติทุกวัน เวลา ' + (hour || 20) + ':00 แล้ว' };
  });
}

/* ======================================================================
   LINE — interactive webhook chat commands (Round 20 item 2).

   The client had previously written a standalone LINE bot script (a
   doPost webhook that answered "สรุปยอดวันนี้"/"สรุปยอดวันอื่น"/"สรุปยอดวันที่
   yyyy-MM-dd"/"Line ID ของฉัน" typed in LINE) against an older, unrelated
   raw spreadsheet layout (its own COL mapping, a "2-1 รายการรักษา" sheet,
   its own from-scratch getDailySummary()/generateFlexMessage() — none of
   which exist in or match this app's schema). This section ports the
   COMMAND HANDLING (which text triggers which reply) and the calendar
   day-picker idea over to run on THIS app's own data engine instead:
   every command below calls computeDailySummaryDetail_/getRows_ against
   the Records sheet and renders through buildLineSummaryMessage_ (the
   exact same function the push button uses), so the web app, the daily
   auto-push, and this chat bot can never disagree with each other.

   AUTHORIZATION: LINE webhook requests carry no Apps Script session token
   (the person is chatting from LINE, not logged into the web app), so
   there's no requireAuth_() to call. Instead, the summary commands (not
   "Line ID ของฉัน", which anyone can use to look up their own id) require
   the sender's LINE userId to match an ACTIVE Staff row's LineID column —
   the exact same field already editable from ตั้งค่า > ตั้งค่าพนักงาน (see
   client.js's staff modal, "LINE ID" field). This reuses the app's own
   staff roster instead of asking the client to maintain a second,
   separate "who's allowed" list the way the reference script's (disabled)
   isLineAdmin()/"LineID" sheet did — an admin registers a staff member's
   id there, and that's the one and only place access is granted. To learn
   their own id, a staff member messages the bot "Line ID ของฉัน" first.

   SETUP: after deploying, a web app /exec URL must be registered as this
   LINE Official Account's Webhook URL (LINE Developers Console > Messaging
   API > Webhook settings > "Use webhook" ON) — see คู่มือติดตั้ง.md for the
   full walkthrough. No new Script Property is needed; this reuses the
   same LINE_CHANNEL_ACCESS_TOKEN already set up for the push button (a
   Channel Access Token is valid for both the push and reply Messaging API
   endpoints).

   **(Round 23) Use a SEPARATE Web app deployment's URL for this, distinct
   from the URL staff use to log in** — create a second deployment via
   Deploy > Manage deployments > New deployment (same settings: Web app,
   Execute as "Me", access "Anyone") and give LINE that one's /exec URL
   instead. Both deployments execute the identical doGet/doPost code (a
   single Apps Script project cannot behave differently per deployment
   URL), so this doesn't change what runs — it only gives LINE its own
   address, separate from the one handed out to clinic staff. This means
   any future code push needs BOTH deployments re-pointed at the new
   version (Manage deployments > pencil icon on each > "Version: New
   version" > Deploy), or one of the two URLs will keep serving old code.

   NOTE ON SIGNATURE VERIFICATION: Apps Script's doPost(e) does not expose
   the incoming request's HTTP headers, so the X-Line-Signature check LINE
   recommends cannot be implemented here — this is a known Apps Script
   platform limitation, not an oversight (the reference script had the
   same gap). The Staff-roster authorization above is the practical
   safeguard for the data-returning commands instead.
   ====================================================================== */

/** Web app entry point for LINE's webhook. Always responds 200 (LINE's
 *  "Verify" button and any retry both just need a 2xx, not a particular
 *  body), and never lets one malformed/unexpected event stop the others in
 *  the same batch from being handled. */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) return ContentService.createTextOutput('OK');
    var json = JSON.parse(e.postData.contents);
    var events = json.events || [];
    events.forEach(function (event) {
      try { handleLineWebhookEvent_(event); } catch (err) { console.error('handleLineWebhookEvent_ error: ' + err); }
    });
  } catch (err) {
    console.error('doPost error: ' + err);
  }
  return ContentService.createTextOutput('OK');
}

/** Dispatches one LINE webhook event to the matching chat command, or does
 *  nothing for anything else (stickers, images, unrecognized text, etc.) —
 *  same "stay quiet unless it's a known command" behavior as the reference
 *  script, important for a bot that may sit in a shared group chat. */
function handleLineWebhookEvent_(event) {
  if (!event || event.type !== 'message' || !event.message || event.message.type !== 'text') return;
  var replyToken = event.replyToken;
  var userId = event.source && event.source.userId;
  var text = String(event.message.text || '').trim();

  if (text === 'Line ID ของฉัน') {
    replyLineMessage_(replyToken, { type: 'text', text: 'LINE ID ของคุณคือ\n' + (userId || '(ไม่พบ)') });
    return;
  }

  // "เช็ค stock ใกล้หมด" (spaces / สต๊อก / สต็อก / Stock all accepted)
  var isLowStockCmd = /^(เช็ค|เช็ก|check)?(stock|สต๊อก|สต็อก|สต็อค|สต๊อค)ใกล้หมด$/.test(text.replace(/\s+/g, '').toLowerCase());
  // "สต๊อกทั้งหมด" -> the overview card; "สต๊อก <ชื่อ>" -> a search (both accept สต็อก / stock, any spacing)
  var squeezed = text.replace(/\s+/g, ' ').trim();
  // "เช็คสต๊อก" (the rich menu button) and a bare "สต๊อก" open the same overview, which offers ใกล้หมด / ทั้งหมด
  var isStockAllCmd = /^(ดู|เช็ค|เช็ก)?\s*(สต๊อก|สต็อก|สต็อค|สต๊อค|stock)\s*(ทั้งหมด)?$/i.test(squeezed);
  var stockQuery = (isLowStockCmd || isStockAllCmd) ? null : (squeezed.match(/^(?:เช็ค|เช็ก)?\s*(?:สต๊อก|สต็อก|สต็อค|สต๊อค|stock)\s+(.+)$/i) || [])[1] || null;
  var isTodayCmd = text === 'สรุปยอดวันนี้';
  var isOtherDayCmd = text === 'สรุปยอดวันอื่น' || text.indexOf('สรุปยอดวันอื่น ') === 0;
  var isSpecificDateCmd = /^สรุปยอดวันที่ \d{4}-\d{2}-\d{2}$/.test(text);
  if (!isTodayCmd && !isOtherDayCmd && !isSpecificDateCmd && !isLowStockCmd && !isStockAllCmd && !stockQuery) return;

  var staff = findLineAuthorizedStaff_(userId);
  if (!staff) {
    replyLineMessage_(replyToken, { type: 'text', text: '⛔ LINE ID นี้ยังไม่ได้รับสิทธิ์ใช้งานคำสั่งนี้\nกรุณาแจ้งผู้ดูแลระบบให้เพิ่ม LINE ID นี้ในข้อมูลพนักงาน (ตั้งค่า > ตั้งค่าพนักงาน)' });
    return;
  }

  if (isLowStockCmd) {
    replyLineMessage_(replyToken, buildLowStockMessage_(lowStockItems_(), getClinicName_(), stockLinkSafe_()));
  } else if (isStockAllCmd) {
    replyLineMessage_(replyToken, buildStockOverviewMessage_(stockViewItems_(), getClinicName_(), stockLinkSafe_()));
  } else if (stockQuery) {
    var sq = stockQuery.slice(0, 60);
    replyLineMessage_(replyToken, buildStockSearchMessage_(sq, searchStockItems_(stockViewItems_(), sq), getClinicName_(), stockLinkSafe_(sq)));
  } else if (isTodayCmd) {
    replyLineDailySummary_(replyToken, todayStr_());
  } else if (isSpecificDateCmd) {
    replyLineDailySummary_(replyToken, text.replace('สรุปยอดวันที่', '').trim());
  } else {
    // "สรุปยอดวันอื่น" or "สรุปยอดวันอื่น yyyy-MM" -> show a tappable calendar
    // for that month (current month if none given); tapping a day sends
    // "สรุปยอดวันที่ yyyy-MM-dd" right back through this same webhook.
    var parts = text.split(' ');
    var tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
    var year, month;
    if (parts.length >= 2 && /^\d{4}-\d{2}$/.test(parts[1])) {
      var ym = parts[1].split('-');
      year = parseInt(ym[0], 10); month = parseInt(ym[1], 10);
    } else {
      var now = new Date();
      year = parseInt(Utilities.formatDate(now, tz, 'yyyy'), 10);
      month = parseInt(Utilities.formatDate(now, tz, 'M'), 10);
    }
    replyLineMessage_(replyToken, buildLineCalendarMessage_(year, month));
  }
}

function replyLineDailySummary_(replyToken, dateStr) {
  var summary = computeDailySummaryDetail_(dateStr);
  var clinicName = getClinicName_();
  replyLineMessage_(replyToken, buildLineSummaryMessage_(summary, clinicName));
}

function replyLineMessage_(replyToken, message) {
  if (!replyToken) return;
  var channelToken = PropertiesService.getScriptProperties().getProperty(CONFIG.PROPS.LINE_CHANNEL_ACCESS_TOKEN);
  if (!channelToken) return; // not configured yet — silently no-op, same as any other misconfigured-integration guard in this file
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post', contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    payload: JSON.stringify({ replyToken: replyToken, messages: [message] }),
    muteHttpExceptions: true
  });
}

/** Looks up the Staff row (if any) whose LineID column matches the given
 *  LINE userId AND is marked Active — the same "Active" flag that already
 *  gates that staff member's own web-app login. Returns null (unauthorized)
 *  for an empty/unregistered userId. */
function findLineAuthorizedStaff_(userId) {
  if (!userId) return null;
  var rows = getRows_(getSheet_(CONFIG.SHEETS.STAFF));
  var match = rows.filter(function (r) {
    return r.LineID && String(r.LineID).trim() === String(userId).trim() &&
      (r.Active === true || String(r.Active).toUpperCase() === 'TRUE');
  })[0];
  return match || null;
}

/** Which days in `year`-`month` have at least one paid Records row —
 *  powers the "●" markers on the webhook's calendar day-picker. */
function getDaysWithDataInMonth_(year, month) {
  var prefix = year + '-' + ('0' + month).slice(-2);
  var days = {};
  getRows_(getSheet_(CONFIG.SHEETS.RECORDS)).forEach(function (r) {
    if (r.Status !== 'paid') return;
    var ymd = dateStr_(r.Date);
    if (ymd && ymd.indexOf(prefix) === 0) days[Number(ymd.substring(8, 10))] = true;
  });
  return days;
}

/** A tappable month calendar Flex Message — ported from the reference
 *  script's generateCalendarFlexMessage, restyled to this app's own navy
 *  header (matching buildLineSummaryMessage_'s bubble) instead of the
 *  reference script's unrelated header color. Tapping a day fires a
 *  "message" action with the text "สรุปยอดวันที่ yyyy-MM-dd", which comes
 *  straight back through doPost/handleLineWebhookEvent_ like any other
 *  typed command. */
function buildLineCalendarMessage_(year, month) {
  var daysWithData = getDaysWithDataInMonth_(year, month);
  var daysInMonth = new Date(year, month, 0).getDate();
  var firstWeekday = new Date(year, month - 1, 1).getDay();
  var weekdayLabels = ['อา', 'จ', 'อ', 'พ', 'พฤ', 'ศ', 'ส'];
  var monthNamesTh = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];

  var headerRow = {
    type: 'box', layout: 'horizontal',
    contents: weekdayLabels.map(function (d) { return { type: 'text', text: d, size: 'xs', align: 'center', color: '#8891AC', weight: 'bold', flex: 1 }; })
  };

  var weekRows = [headerRow];
  var totalCells = firstWeekday + daysInMonth;
  var totalWeeks = Math.ceil(totalCells / 7);
  var dayCounter = 1;

  for (var w = 0; w < totalWeeks; w++) {
    var cells = [];
    for (var d = 0; d < 7; d++) {
      var cellIndex = w * 7 + d;
      if (cellIndex < firstWeekday || dayCounter > daysInMonth) {
        cells.push({ type: 'box', layout: 'vertical', flex: 1, contents: [{ type: 'text', text: ' ', size: 'xs' }] });
      } else {
        var day = dayCounter;
        var hasData = !!daysWithData[day];
        var dateStrForDay = year + '-' + ('0' + month).slice(-2) + '-' + ('0' + day).slice(-2);
        cells.push({
          type: 'box', layout: 'vertical', flex: 1, alignItems: 'center', spacing: 'xs', paddingAll: '4px', cornerRadius: 'sm',
          action: { type: 'message', label: 'เลือกวันที่ ' + dateStrForDay, text: 'สรุปยอดวันที่ ' + dateStrForDay },
          contents: [
            { type: 'text', text: String(day), size: 'sm', align: 'center', weight: hasData ? 'bold' : 'regular', color: hasData ? '#1E3A72' : '#1C2440' },
            { type: 'text', text: hasData ? '●' : ' ', size: 'xxs', align: 'center', color: '#AD8C46' }
          ]
        });
        dayCounter++;
      }
    }
    weekRows.push({ type: 'box', layout: 'horizontal', spacing: 'xs', margin: 'sm', contents: cells });
  }

  return {
    type: 'flex',
    altText: 'เลือกวันที่เพื่อดูสรุปยอด - ' + monthNamesTh[month - 1] + ' ' + (year + 543),
    contents: {
      type: 'bubble', size: 'mega',
      header: {
        type: 'box', layout: 'vertical', backgroundColor: '#1E3A72', paddingAll: '16px',
        contents: [
          { type: 'text', text: 'เลือกวันที่ต้องการสรุปยอด', color: '#FFFFFF', weight: 'bold', size: 'md' },
          { type: 'text', text: monthNamesTh[month - 1] + ' ' + (year + 543), color: '#E2E6EE', size: 'sm', margin: 'sm' }
        ]
      },
      body: { type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '12px', contents: weekRows },
      footer: {
        type: 'box', layout: 'vertical', paddingAll: '12px',
        contents: [{ type: 'text', text: '● = วันที่มียอดขาย  •  แตะวันที่เพื่อดูสรุป', size: 'xs', color: '#8891AC', align: 'center' }]
      }
    }
  };
}

/* ======================================================================
   BACKUP — ย้ายข้อมูลที่จบแล้วไปไฟล์ใหม่ (admin only)
   The finished part of the big sheets is copied into a NEW spreadsheet saved in the Drive folder "back up data" (inside the
   root folder), checked, and then removed from the main sheets so they stay fast. What the dashboard needs from those days
   is first written to DailySummary (see CONFIG.HEADERS.DailySummary), and every backup is listed in Backups.
   "จบแล้ว" before the cutoff date: paid / cancelled treatment records and the จัดยา-เบิกยา lines of them, ค่าใช้จ่าย,
   ใบสั่งซื้อ (+ lines), the AuditLog and the StockLog (each item's latest entry stays: it is the item's balance).
   Not moved: unfinished records, patients, stock, ยาฝาก lots, settings.
   ====================================================================== */
var BACKUP_FOLDER_NAME_ = 'back up data';
// [sheet name, headers key] in the order they are written to the backup file
var BACKUP_SHEETS_ = [
  ['Records', 'RECORDS'], ['MedWithdrawals', 'MED_WITHDRAWALS'], ['StockLog', 'STOCK_LOG'], ['Expenses', 'EXPENSES'],
  ['Orders', 'ORDERS'], ['OrderLines', 'ORDER_LINES'], ['AuditLog', 'AUDIT_LOG']
];

/** What would move for `cutoff` (rows dated before it): {move:{sheet:[rows]}, keep:{sheet:[rows]}, from, to}. Reads only. */
function backupPlan_(cutoff) {
  var S = CONFIG.SHEETS;
  var records = getRows_(getSheet_(S.RECORDS)), wds = getRows_(getSheet_(S.MED_WITHDRAWALS));
  var logs = getRows_(getSheet_(S.STOCK_LOG)), expenses = getRows_(getSheet_(S.EXPENSES));
  var orders = getRows_(getSheet_(S.ORDERS)), lines = getRows_(getSheet_(S.ORDER_LINES)), audit = getRows_(getSheet_(S.AUDIT_LOG));
  var plan = { move: {}, keep: {}, cutoff: cutoff };
  var split = function (name, rows, fn) {
    plan.move[name] = []; plan.keep[name] = [];
    rows.forEach(function (r) { (fn(r) ? plan.move[name] : plan.keep[name]).push(r); });
  };
  var rids = {}, movedRid = {};
  records.forEach(function (r) { rids[r.RID] = true; });
  split('Records', records, function (r) {
    var done = (r.Status === 'paid' || r.Status === 'cancelled') && dateStr_(r.Date) < cutoff;
    if (done) movedRid[r.RID] = true;
    return done;
  });
  // a line goes with its record; a line whose record is gone (or never had one) goes when it is old enough
  split('MedWithdrawals', wds, function (w) {
    if (w.RecordID && rids[w.RecordID]) return !!movedRid[w.RecordID];
    return dateStr_(w.Date) < cutoff;
  });
  var latest = {};
  logs.forEach(function (l) {
    var cur = latest[l.ItemID];
    if (!cur || dateStr_(l.Date) > dateStr_(cur.Date) || (dateStr_(l.Date) === dateStr_(cur.Date) && String(l.CreatedAt) > String(cur.CreatedAt))) latest[l.ItemID] = l;
  });
  split('StockLog', logs, function (l) { return dateStr_(l.Date) < cutoff && latest[l.ItemID] !== l; });
  split('Expenses', expenses, function (e) { return dateStr_(e.Date) < cutoff; });
  var movedPo = {};
  split('Orders', orders, function (o) { var m = orderStatusOf_(o) === 'received' && dateStr_(o.Date) < cutoff; if (m) movedPo[o.PoID] = true; return m; }); // รอตรวจรับ stays
  split('OrderLines', lines, function (l) { return !!movedPo[l.PoID]; });
  split('AuditLog', audit, function (a) { return dateStr_(a.Timestamp) < cutoff; });
  var from = '', to = '';
  [['Records', 'Date'], ['MedWithdrawals', 'Date'], ['StockLog', 'Date'], ['Expenses', 'Date'], ['Orders', 'Date'], ['AuditLog', 'Timestamp']].forEach(function (p) {
    plan.move[p[0]].forEach(function (r) {
      var d = dateStr_(r[p[1]]);
      if (!d) return;
      if (!from || d < from) from = d;
      if (!to || d > to) to = d;
    });
  });
  plan.from = from; plan.to = to;
  return plan;
}

function backupCounts_(plan) {
  var out = {};
  BACKUP_SHEETS_.forEach(function (b) { out[b[0]] = { move: plan.move[b[0]].length, keep: plan.keep[b[0]].length }; });
  // records that stay because they are not finished (not paid / cancelled) or not old enough
  out.RecordsUnfinished = plan.keep.Records.filter(function (r) { return r.Status !== 'paid' && r.Status !== 'cancelled'; }).length;
  return out;
}

/** Admin: what a backup up to `cutoff` (exclusive) would move, per kind of data. */
function getBackupPreview(token, cutoff) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    requireDateStr_(cutoff, 'วันที่ตัดยอด');
    if (cutoff > todayStr_()) throw ValidationError_('วันที่ตัดยอดต้องไม่เกินวันนี้');
    var plan = backupPlan_(cutoff);
    return { ok: true, data: { cutoff: cutoff, from: plan.from, to: plan.to, counts: backupCounts_(plan) } };
  });
}

function mapBackupOut_(b) {
  var counts = {};
  try { counts = JSON.parse(b.CountsJSON || '{}'); } catch (e) { counts = {}; }
  return {
    id: b.BackupID, createdAt: String(b.CreatedAt), createdBy: b.CreatedBy, from: dateStr_(b.FromDate), to: dateStr_(b.ToDate), cutoff: dateStr_(b.CutoffDate),
    fileName: b.FileName, spreadsheetId: b.SpreadsheetID, url: b.SpreadsheetUrl, status: b.Status, counts: counts
  };
}

/** Admin: every backup file made so far, newest first (name, sheet id, link, counts). */
function listBackups(token) {
  return safeCall_(function () {
    requireAuth_(token, 'admin');
    var rows = getRows_(getSheet_(CONFIG.SHEETS.BACKUPS)).map(mapBackupOut_);
    rows.sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); });
    return { ok: true, data: rows };
  });
}

/** The days moved to backups, summed for the dashboard: {m:{metric:total}, doctor, sales, promo, expense:{category:amount}, expenseTotal, patients:{id:true}}. */
function archiveSummary_(dateFrom, dateTo, rows) {
  var out = { m: { customerRevenue: 0, proc: 0, promo: 0, canula: 0, drug: 0, salesIncome: 0, doctorShareTotal: 0, salesShareTotal: 0, orders: 0 },
    doctor: {}, sales: {}, promo: {}, expense: {}, expenseTotal: 0, patients: {} };
  (rows || getRows_(getSheet_(CONFIG.SHEETS.DAILY_SUMMARY))).forEach(function (r) {
    var d = dateStr_(r.Date);
    if (d < dateFrom || d > dateTo) return;
    var amt = Number(r.Amount) || 0, key = String(r.Key || '');
    switch (r.Metric) {
      case 'doctorShare': out.doctor[key] = (out.doctor[key] || 0) + amt; break;
      case 'salesShare': out.sales[key] = (out.sales[key] || 0) + amt; break;
      case 'promoLine': out.promo[key] = (out.promo[key] || 0) + amt; break;
      case 'expense': out.expense[key] = (out.expense[key] || 0) + amt; out.expenseTotal += amt; break;
      case 'patient': out.patients[key] = true; break;
      default: if (out.m[r.Metric] !== undefined) out.m[r.Metric] += amt;
    }
  });
  return out;
}

/** Archived revenue / expense per month {yyyy-MM: {revenue, expense}} for the dashboard's monthly trend. */
function archiveMonthly_(rows) { // rows: the DailySummary rows when already read
  var out = {};
  (rows || getRows_(getSheet_(CONFIG.SHEETS.DAILY_SUMMARY))).forEach(function (r) {
    var m = monthKey_(dateStr_(r.Date)), amt = Number(r.Amount) || 0;
    var o = out[m] || (out[m] = { revenue: 0, expense: 0 });
    if (r.Metric === 'customerRevenue' || r.Metric === 'salesIncome') o.revenue += amt;
    else if (r.Metric === 'expense' || r.Metric === 'orders' || r.Metric === 'doctorShareTotal' || r.Metric === 'salesShareTotal') o.expense += amt;
  });
  return out;
}

/** DailySummary rows (objects) for what the plan moves — only paid records count as revenue, like the dashboard. */
function backupSummaryRows_(plan, backupId) {
  var acc = {}, order = [];
  var add = function (date, metric, key, amount, count) {
    var k = date + '|' + metric + '|' + key;
    if (!acc[k]) { acc[k] = { Date: date, Metric: metric, Key: key, Amount: 0, Count: 0, BackupID: backupId }; order.push(k); }
    acc[k].Amount = round2_(acc[k].Amount + amount);
    acc[k].Count += count || 0;
  };
  var paid = plan.move.Records.filter(function (r) { return r.Status === 'paid'; });
  paid.forEach(function (r) {
    var d = dateStr_(r.Date);
    add(d, 'customerRevenue', '', recordCollected_(r));
    add(d, 'proc', '', Number(r.Amount) || 0);
    add(d, 'promo', '', Number(r.PromoAmount) || 0);
    add(d, 'canula', '', isTrue_(r.UseCanula) ? (Number(r.CanulaAmount) || 0) : 0);
    add(d, 'drug', '', (Number(r.MedicineAmount) || 0) + (Number(r.OralMedAmount) || 0));
    add(d, 'doctorShareTotal', '', Number(r.DoctorShare) || 0);
    add(d, 'salesShareTotal', '', Number(r.SalesShare) || 0);
    if (r.SalesID) add(d, 'salesShare', r.SalesName || '', Number(r.SalesShare) || 0);
    recordDoctorShares_(r).forEach(function (x) { add(d, 'doctorShare', x.name || '', Number(x.share) || 0); });
    parseLineItems_(r.PromoJSON).forEach(function (p) { add(d, 'promoLine', p.name || 'ไม่ระบุ', Number(p.amount) || 0); });
    if (r.PatientID && !acc[d + '|patient|' + r.PatientID]) add(d, 'patient', r.PatientID, 0, 1);
  });
  plan.move.Expenses.forEach(function (e) { add(dateStr_(e.Date), 'expense', e.Category || '', Number(e.Amount) || 0); });
  plan.move.Orders.forEach(function (o) { add(dateStr_(o.Date), 'orders', '', Number(o.TotalAmount) || 0); });
  salesReportRows_(function () { return true; }, { withdrawals: plan.move.MedWithdrawals, records: plan.move.Records }).forEach(function (o) {
    add(o.date, 'salesIncome', '', o.rateAmount);
  });
  return order.map(function (k) { return acc[k]; });
}

/** Rows (objects from getRows_) -> 2-D values in header order; numbers read back as dates are written back as numbers. */
function backupValues_(sheetName, headers, rows) {
  var numCols = CONFIG.NUMBER_COLUMNS[sheetName] || [];
  return rows.map(function (o) {
    return headers.map(function (h) {
      var v = o[h] !== undefined && o[h] !== null ? o[h] : '';
      return isDate_(v) && numCols.indexOf(h) > -1 ? numOrNull_(v) : v;
    });
  });
}

/** Writes values below the header row of `sh` in blocks (a big block in one call can time out). */
function backupWriteBlocks_(sh, headers, values) {
  var BLOCK = 1000;
  for (var i = 0; i < values.length; i += BLOCK) {
    var part = values.slice(i, i + BLOCK);
    setValuesGrowing_(sh, 2 + i, part.length, headers.length, part);
  }
}

/**
 * Admin: moves the finished data dated before payload.cutoff to a new spreadsheet in the Drive folder "back up data", then
 * removes it from the main sheets. payload: {cutoff, username, password} — the username and password of the admin who is
 * logged in are asked again first. Returns the backup entry (name, sheet id, link, counts).
 */
function backupData(token, payload) {
  return safeCall_(function () {
    var session = requireAuth_(token, 'admin');
    payload = payload || {};
    requireDateStr_(payload.cutoff, 'วันที่ตัดยอด');
    var cutoff = payload.cutoff;
    if (cutoff > todayStr_()) throw ValidationError_('วันที่ตัดยอดต้องไม่เกินวันนี้');
    // confirm again: the logged-in admin's own username + password
    var user = findStaffRow_(getRows_(getSheet_(CONFIG.SHEETS.STAFF)), session.staffId, { username: session.username });
    if (String(payload.username || '').trim().toLowerCase() !== String(user.Username).toLowerCase()) throw ValidationError_('ชื่อผู้ใช้ไม่ตรงกับบัญชีที่เข้าสู่ระบบอยู่');
    if (hashPassword_(String(payload.password || ''), user.PasswordSalt) !== user.PasswordHash) throw ValidationError_('รหัสผ่านไม่ถูกต้อง');

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    var file = null;
    try {
      var bsheet = getSheet_(CONFIG.SHEETS.BACKUPS);
      var pending = getRows_(bsheet).filter(function (b) { return b.Status !== 'เสร็จสิ้น'; })[0];
      if (pending) throw ValidationError_('มี backup ' + pending.FileName + ' ที่ยังทำไม่เสร็จ (' + pending.Status + ') — ตรวจสอบไฟล์นั้นก่อนทำ backup ใหม่');
      var plan = backupPlan_(cutoff);
      var total = 0;
      BACKUP_SHEETS_.forEach(function (b) { total += plan.move[b[0]].length; });
      if (!total) throw ValidationError_('ไม่มีข้อมูลที่จบแล้วก่อนวันที่ ' + cutoff + ' ให้ย้าย');

      var props = PropertiesService.getScriptProperties();
      var rootId = props.getProperty(CONFIG.PROPS.ROOT_FOLDER_ID);
      var root = null;
      if (rootId) { try { root = DriveApp.getFolderById(rootId); } catch (e) { root = null; } }
      if (!root) root = DriveApp.getFolderById(ensureDriveFolders_().rootId);
      var folder = getOrCreateChildFolder_(root, BACKUP_FOLDER_NAME_);

      // 1. the new spreadsheet, filled and checked BEFORE anything is removed
      var fileName = 'ข้อมูลตั้งแต่ ' + plan.from + ' - ' + plan.to;
      var ss = SpreadsheetApp.create(fileName);
      file = DriveApp.getFileById(ss.getId());
      file.moveTo(folder);
      var first = true;
      BACKUP_SHEETS_.forEach(function (b) {
        var headers = CONFIG.HEADERS[b[0]], rows = plan.move[b[0]];
        var sh = first ? ss.getSheets()[0].setName(b[0]) : ss.insertSheet(b[0]);
        first = false;
        sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
        sh.setFrozenRows(1);
        (CONFIG.TEXT_COLUMNS[b[0]] || []).forEach(function (col) {
          var idx = headers.indexOf(col);
          if (idx > -1 && rows.length) sh.getRange(2, idx + 1, rows.length, 1).setNumberFormat('@');
        });
        if (rows.length) backupWriteBlocks_(sh, headers, backupValues_(b[0], headers, rows));
      });
      SpreadsheetApp.flush();
      BACKUP_SHEETS_.forEach(function (b) {
        var written = ss.getSheetByName(b[0]).getLastRow() - 1;
        if (written !== plan.move[b[0]].length) throw new Error('ตรวจสอบไฟล์ backup ไม่ผ่าน: ' + b[0] + ' เขียนได้ ' + written + ' จาก ' + plan.move[b[0]].length + ' แถว (ยังไม่ได้ลบข้อมูลเดิม)');
      });

      // 2. what the dashboard needs, then the registry entry
      var backupId = 'BK' + nextSeq_('BACKUP', 4);
      var counts = backupCounts_(plan);
      var summary = backupSummaryRows_(plan, backupId);
      if (summary.length) appendRows_(getSheet_(CONFIG.SHEETS.DAILY_SUMMARY), CONFIG.HEADERS.DailySummary, summary);
      var entry = {
        BackupID: backupId, CreatedAt: nowStr_(), CreatedBy: session.username, FromDate: plan.from, ToDate: plan.to, CutoffDate: cutoff,
        FileName: fileName, SpreadsheetID: ss.getId(), SpreadsheetUrl: ss.getUrl(), FolderID: folder.getId(), CountsJSON: JSON.stringify(counts), Status: 'กำลังล้างข้อมูลเดิม'
      };
      var entryRow = appendRow_(bsheet, CONFIG.HEADERS.Backups, entry);

      // 3. remove what was moved: each sheet is rewritten with only the rows that stay
      BACKUP_SHEETS_.forEach(function (b) {
        var headers = CONFIG.HEADERS[b[0]], sh = getSheet_(CONFIG.SHEETS[b[1]]);
        if (!plan.move[b[0]].length) return;
        var keep = backupValues_(b[0], headers, plan.keep[b[0]]);
        var last = sh.getLastRow();
        if (last > 1) sh.getRange(2, 1, last - 1, headers.length).clearContent();
        if (keep.length) {
          resetNumberFormats_(sh, headers, 2, keep.length);
          backupWriteBlocks_(sh, headers, keep);
        }
      });
      entry.Status = 'เสร็จสิ้น';
      updateRowByIndex_(bsheet, CONFIG.HEADERS.Backups, entryRow, entry);
      writeAudit_(session, 'BACKUP', 'Backup', backupId, fileName + ' · ' + total + ' แถว');
      bumpDashboardCacheVersion_();
      invalidateStockLiteCache_();
      return { ok: true, data: mapBackupOut_(entry) };
    } finally {
      lock.releaseLock();
    }
  });
}
