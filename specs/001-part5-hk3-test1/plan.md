# Technical Plan: TOEIC Part 5 Mini Test (HK3 Test 1)

## Architecture
- `index.html`: Two-tab SPA (`Làm bài` & `Admin`), student name modal, Reading Part 5 directions banner, sticky progress bar, result summary card (`X / 30`), questions list, and passcode-protected Admin dashboard.
- `styles.css`: Shared clean design system from `toeic-part7-minitest`, adapted with a comfortable single/two-column responsive card layout optimized for Part 5 sentence completion items.
- `config.js`: Central configuration (`TEST_TITLE`, `TOTAL_QUESTIONS: 30`, `ADMIN_PASSCODE: "<server-verified>"`, `SHEET_NAME: "650_Mini test Part 5_HK3 Test 1_30Qs"`, `APPS_SCRIPT_URL`).
- `data.js`: Complete verbatim dataset of Questions 101–130 (`DIRECTIONS`, `QUESTIONS`, and `ANSWER_KEY`).
- `app.js`: Quiz rendering, progress pills, submit-only grading without answer-key disclosure, `localStorage` persistence, Google Sheets sync (`?sheet=...` for GET and `sheet` field in POST payload), and Admin table/CSV export.
- `google-apps-script/Code.gs`: Backwards-compatible multi-tab Apps Script supporting `sheet` parameter in `doGet` and `doPost` while defaulting to `"650_Mini test Part 7 Đơn_ 29Qs"` when omitted so existing Part 7 mini test continues working seamlessly.
