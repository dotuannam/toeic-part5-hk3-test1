# Specification: TOEIC Part 5 Mini Test — HK3 Test 1 (Questions 101–130)

## 1. Goal & Context
Build and deploy a GitHub Pages web application for a 30-question TOEIC Reading Part 5 Mini Test (`HK3 TEST 1`, Questions 101–130), sharing the familiar UI/UX framework from `toeic-part7-minitest` and syncing results to a dedicated tab (`650_Mini test Part 5_HK3 Test 1_30Qs`) in the shared Google Sheet (`1XXzjtG_wcGkewVJnswNJz_WLQqipMdx0dIQKAyr1S1c`).

## 2. Functional Requirements
1. **Name Gate Modal**: Prompt the student to enter their full name (`Họ và tên`) upon visiting before accessing the test.
2. **Test Tab (`Làm bài`)**:
   - Display the official Reading Test & Part 5 Directions header block from page 1 of the PDF.
   - Render all 30 Incomplete Sentences questions (101–130) and all 4 answer choices `(A)`, `(B)`, `(C)`, `(D)` accurately.
   - Provide a sticky progress tracker and quick-jump question pills (`101`–`130`).
3. **Submission & Score Display**:
   - Only calculate and display the score when the student clicks **Nộp bài**.
   - Show total correct answers out of 30 (`X / 30 câu đúng` and `%`).
   - Lock all radio inputs upon submission and **hide detailed per-question right/wrong status and correct answers** so the answer key is not exposed.
4. **Persistence & Google Sheets Sync**:
   - Save each submission (`id`, `timestamp`, `name`, `score`, `total`, `percentage`) to `localStorage` and POST it (including `sheet: "650_Mini test Part 5_HK3 Test 1_30Qs"`) to the shared Google Apps Script Web App URL.
5. **Admin Tab (`Admin`)**:
   - Protected by passcode bảo mật xác thực qua máy chủ.
   - Display summary statistics (total submissions, average score `/ 30`, highest score `/ 30`), search by student name, CSV export, and merged Cloud + Local submission table.
