# Staff user guide and handoff — portfolio demonstration

Adapted from the original MMSS Airport Matrix User Guide & Handoff Template. This example uses fictional records only; it is not an authorized production workflow.

## Workflow

1. Obtain an authorized local CSV export of travel responses (use the included fictional CSV for this demo). Do not make real student records public.
2. Run the Python script as shown in the README.
3. Open the Excel workbook; confirm the Summary counts.
4. Review every row in Review Flags and resolve any ambiguity against authorized source records.
5. Review the session-specific arrival and departure matrices.
6. Staff complete van assignments, check-in/check-out, departure shuttle timing, and flight status after verification.
7. Save any real reviewed workbook only in the approved staff-access location; do not commit it to Git.

## Review flags

| Flag | Staff action |
| --- | --- |
| Session needs review | Confirm the correct session |
| Missing flight number | Check the source record |
| Multi-leg flight needs review | Identify the actual DTW leg |
| Invalid flight number format | Verify the actual flight number |
| Carrier and flight number disagree | Confirm the operating airline and terminal |
| Terminal needs review | Check current airport and airline information |
| Missing or invalid date/time | Confirm the complete date and time |

## Manual fields

The original arrival matrices calculate campus departure 30 minutes before landing. Departure timing, van number, flight type, check-in/check-out, and tracker updates remain manual. Confirm current requirements and any date rollover before scheduling. Review all exceptions and never assume matching flight numbers or times are independently confirmed.

## Handoff checklist

- [ ] Confirm Summary counts.
- [ ] Resolve flags and check session assignments.
- [ ] Verify flight schedule, correct DTW leg and terminal.
- [ ] Confirm shuttle timing and assign vehicles.
- [ ] Complete check-in/check-out and update status as needed.
- [ ] Store real files securely with authorized staff only.

| Date | Updated by | Change / note |
| --- | --- | --- |
| | | |
