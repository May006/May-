# Internship Tracking Workflow Review (VBA Prototype)

## Pain points identified in a typical Excel-only internship tracker
1. **Manual updates are slow and error-prone**
   - Admins repeatedly trim/fix values and manually update statuses.
2. **Inconsistent status labels break reporting**
   - Examples like `Interview`, `interviewing`, `Interview Scheduled` are treated as different values.
3. **Duplicate entries cause confusion**
   - Same candidate can appear multiple times for the same company due to copy/paste.
4. **Messy data quality**
   - Leading/trailing spaces, non-breaking spaces, and blank/invalid status values reduce reliability.

## Feasibility of VBA automation
This is a good fit for VBA because:
- The workflow is already Excel-based (no platform switch required).
- VBA can automate repetitive cleaning and standardization tasks in one click.
- Built-in features (`RemoveDuplicates`, `Data Validation`) reduce custom complexity.
- It can produce a quick operational report (status counts) for admins and supervisors.

## Prototype scope delivered
The VBA module (`internship_tracking_prototype.bas`) provides:
- Data cleaning (trim spaces, normalize text artifacts)
- Status standardization to approved labels
- Duplicate removal using key fields (Candidate Name + Email + Company)
- Status validation dropdown and invalid highlighting
- A simple status count report on `Status_Report`

## How to use
1. Open Excel workbook and press `ALT + F11`.
2. Import `internship_tracking_prototype.bas` into VBA project.
3. Ensure data is in sheet named `Internship_Tracker` with headers in row 1:
   - `Candidate Name`, `Email`, `Company`, `Role`, `Status`, `Last Updated`
4. Run macro: `RunInternshipWorkflowPrototype`.
5. Review:
   - Cleaned and standardized tracker sheet.
   - Summary pop-up with totals.
   - `Status_Report` sheet for status counts.
