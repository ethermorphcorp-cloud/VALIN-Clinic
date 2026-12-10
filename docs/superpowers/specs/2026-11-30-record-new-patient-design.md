# บันทึกการรักษา: สร้างคนไข้ใหม่ในฟอร์ม (short design)

Approved in chat 2026-11-30 ("Same as patient page").

## Intent
Walk-in at the counter: staff fill a new patient's details inside the new-record form instead of leaving for ข้อมูลคนไข้; the patient is saved to ข้อมูลคนไข้ with the record.

## Goals / non-goals
- Goal: a full patient (not a name-only placeholder) from the record form.
- Required fields = the patient page: ชื่อ, นามสกุล, เบอร์โทร (9–10 digits); HN optional but unique.
- Non-goal: photo / email in the inline form (stay on the patient page).
- Anti-goal: a patient left behind when the record is cancelled or fails to save.

## Approaches
1. **Inline form, patient created by saveRecord in the same lock** (picked): one save, nothing orphaned, the server checks HN against the same rows.
2. Inline form with its own "save patient" button calling savePatient first: two saves; cancelling the record leaves a patient.
3. Open the existing patient modal on top: modal-over-modal, the record draft is lost/replaced.

## Decided
- Search finds nobody → "เพิ่มคนไข้ใหม่" button; it opens a box under the search with HN, ชื่อ, นามสกุล, ชื่อเล่น, เบอร์โทร, วันเกิด, เพศ; the typed query prefills ชื่อ/นามสกุล (first word / rest). "ยกเลิก" goes back to search.
- Client sends `record.newPatient`; saveRecord validates it like savePatient (shared helper) and writes it only after everything else has passed.
- The name-only "(รออัพเดท)" creation is removed for new saves; existing รออัพเดท patients still edit as before.

## Left to the builder
Exact layout of the box; error wording.
