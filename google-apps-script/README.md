# Google Apps Script setup

This script is tailored to the observed structure of the spreadsheet
`弟兄姊妹之家統計表單`.

## Install

1. Open the Google Sheet.
2. Choose **Extensions → Apps Script**.
3. Replace the contents of `Code.gs` with the contents of this folder's
   `Code.gs`.
4. Save the project.
5. In **Project Settings**, set the time zone to **Asia/Taipei**.
6. Select `setupAutomation` and click **Run**.
7. Approve the requested spreadsheet and trigger permissions.
8. Reload the spreadsheet. The menu **生活操練自動化** will appear.

## Behavior

- At 23:59, the script recalculates all six week-to-date totals from
  `生活操練表!D3:J8`.
- It writes those totals to the week-matching column in `總表!5:10`.
- It matches and validates the labels in `生活操練表!C3:C8` and
  `總表!B5:B10` before writing.
- After the Sunday synchronization, it advances `生活操練表!D2:J2` by
  seven days and clears only `生活操練表!D3:J8`.
- If a weekly column is missing from `總表`, the script creates one, copies
  the preceding week's formatting, and writes a fixed week label such as
  `1/4~1/10`. This avoids the existing formulas' hard-coded-year problem.
- `總表` rows 1–2 and 11–15 are not changed by synchronization.

Use **生活操練自動化 → 立即同步本週（不換週）** to test the totals without
advancing dates or clearing entries.
