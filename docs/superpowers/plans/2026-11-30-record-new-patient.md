# บันทึกการรักษา: สร้างคนไข้ใหม่ในฟอร์ม — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Staff create a full new patient inside the new-record form; it is written to Patients by `saveRecord`, in the same lock, only when the record saves.

**Architecture:** One shared server helper validates and builds a Patients row (used by `savePatient` and `saveRecord`). The client keeps an inline `_newPatient` draft and sends it as `record.newPatient`.

**Tech Stack:** Google Apps Script (`gas/Code.js`), single-page `gas/index.html` (CRLF), node tests in `.test-harness/`.

**Spec:** `docs/superpowers/specs/2026-11-30-record-new-patient-design.md`

## Global Constraints
- Required: ชื่อ, นามสกุล, เบอร์โทร (9–10 digits after `normalizePhone_`); HN optional, unique (case-insensitive, trimmed).
- Inline form fields: HN, ชื่อ, นามสกุล, ชื่อเล่น, เบอร์โทร, วันเกิด, เพศ (no photo, no email).
- No name-only "(รออัพเดท)" patient from new saves; editing an existing รออัพเดท patient is unchanged.
- Test project only; no commits (user has not asked for git yet).

## Review Focus
- Record fails validation after the patient fields pass (e.g. payment without method) → no patient row written.
- HN typed in the inline form already belongs to someone → save refused with the same message as the patient page.
- Typing in the search again / pressing ยกเลิก after opening the box → box closes, nothing sent as `newPatient`.
- Editing an existing record (`d.id`) → no "เพิ่มคนไข้ใหม่" button; patient must be picked.
- An older client still sending only `patientName` → clear error asking to fill the new-patient form.

---

### Task 1: Server — shared patient builder + `saveRecord(record.newPatient)`

**Files:**
- Modify: `gas/Code.js` (`pendingPatient_`/`addPatient_` ~1354-1373, `savePatient` ~1386-1428, `saveRecord` ~3454-3502, 3639)
- Test: `.test-harness/dispense.test.js` (replace the test at ~132-140)

**Interfaces:**
- Produces: `patientRowFrom_(patient, patientRows, id) -> PatientsRow` — validates required fields, phone, dob, HN uniqueness against `patientRows` (skipping `id`); returns the row object `savePatient` builds today (new ID when `id` is empty).
- Produces: `saveRecord` accepts `record.newPatient = {hn, firstName, lastName, nickname, phone, dob, gender}` when `record.patientId` is empty.

- [ ] **Step 1: Write the failing test** `'a new patient from the record form is written with the record only'`:
  - `fails(saveRecord(recordPayload({patientId:'', newPatient:{firstName:'ใหม่', lastName:'ทดสอบ', phone:'0812345678'}, useWithdraw:false, payment:{status:'paid'}})), /วิธีชำระเงิน/)` then `Patients.length === 2`.
  - Same payload without payment → ok; `Patients.length === 3`; `rec.patientName === 'ใหม่ ทดสอบ'`; the new Patients row has `Phone '0812345678'`.
  - `newPatient` missing phone → fails `/เบอร์โทร/`; HN equal to an existing patient's HN → fails `/ซ้ำ/`.
  - `{patientId:'', patientName:'คุณใหม่'}` (no newPatient) → fails `/คนไข้/`.
- [ ] **Step 2:** `node .test-harness/dispense.test.js` → the new test FAILS.
- [ ] **Step 3:** Implement `patientRowFrom_`; `savePatient` uses it; `saveRecord` builds `newPatient = patientRowFrom_(record.newPatient, patientRows, '')` when no `patientId` (error `'กรุณาเลือกคนไข้ หรือกรอกข้อมูลคนไข้ใหม่'` when `newPatient` is absent), still written via `addPatient_` after everything else passes. Remove `pendingPatient_`.
- [ ] **Step 4:** `node .test-harness/dispense.test.js` → all PASS.

### Task 2: Client — inline new-patient box in the record form

**Files:**
- Modify: `gas/index.html` (record form patient block ~3919-3921, `onPatientSuggestSearch` ~2923, `saveRecordModal` ~4004-4026, action switch)

**Interfaces:**
- Consumes: `record.newPatient` from Task 1.
- Produces: draft field `_newPatient` (null or the object above); actions `rec-new-patient` (open, prefill ชื่อ = first word of `_patientQuery`, นามสกุล = rest) and `rec-new-patient-cancel`.

- [ ] **Step 1:** Render: when `!d.id && !d.patientId && _patientQuery` → button "เพิ่มคนไข้ใหม่" (replaces the amber รออัพเดท hint). When `_newPatient` is set → a bordered box titled "คนไข้ใหม่" with `bindInput('_newPatient.hn')` etc. in the patient page's 2-column grid, required marks on ชื่อ/นามสกุล/เบอร์โทร, and "ยกเลิก".
- [ ] **Step 2:** `saveRecordModal`: no `patientId` → require `_newPatient` with the three fields (toast `'กรุณากรอกชื่อ นามสกุล และเบอร์โทรศัพท์ให้ครบถ้วน'`), send `payload.newPatient`; drop the typed-name path. Typing in the search clears `_newPatient`.
- [ ] **Step 3:** `node .test-harness/build.js`; in the harness: new record → type an unknown name → เพิ่มคนไข้ใหม่ → fill → save → patient appears in ข้อมูลคนไข้ with phone; ยกเลิก closes the box; missing phone shows the toast.

### Task 3: Deploy to test
- [ ] Unchanged-check → copy → `clasp push -f` → `clasp deploy -i <test id>` → pull-verify (scratchpad routine). README: one line on the new flow.
