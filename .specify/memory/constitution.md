# Constitution — TOEIC Part 5 Mini Test (HK3 Test 1)

## 1. Tech Stack & Deployment
- Pure static HTML5, CSS3, and Vanilla JavaScript (ES6+), zero build step, compatible with GitHub Pages.
- Responsive layout across desktop, tablet, and mobile screens.
- Dual-layer persistence: browser `localStorage` + Google Sheets sync via shared Google Apps Script Web App (`sheet` routing parameter).

## 2. Exam Integrity & Security Conventions
- Students must enter their full name before starting the test.
- All 30 questions (101–130) and all 4 choices `(A)–(D)` must be transcribed verbatim from the exam PDF.
- On submit ("Nộp bài"), ONLY display the total correct count `X / 30` (and percentage); do NOT reveal individual right/wrong indicators or answer keys to prevent answer leakage.
- Admin tab is gated by passcode bảo mật xác thực qua máy chủ.
