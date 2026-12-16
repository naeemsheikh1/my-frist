# Online Exam — GitHub Pages

## What is included

- Student and Teacher pages, including the Student welcome message.
- A Question Bank organized by section, subject, and chapter.
- Teacher import from `.docx` and `.txt`; headings such as `Chapter 3: Motion`, `Unit 2 - Nouns`, and `অধ্যায় ৩: গতি` assign following questions to that chapter.
- Chapter numbers in an imported filename (for example, `Physics Chapter 3.docx`) or an AI topic (for example, `Chemistry Chapter 4`) are used when the questions do not include their own chapter headings. An explicitly selected chapter remains the fallback.
- Teacher profile and website-control settings are saved through the Apps Script backend, not only in the browser. The Teacher Settings page reloads the latest server-saved profile before editing.
- Students can filter the bank by chapter and start a practice test from the selected chapter.
- Questions already generated from PDFs continue to appear in the Question Bank, grouped by the chapter number available for that PDF.

The Word importer expects multiple-choice questions in a recognizable question/options/answer format. Check the import result before relying on imported answers.

## Upload the website to GitHub Pages

1. Extract `ONLINE-EXAM-UPDATED.zip` on your computer.
2. Upload the extracted website files and folders to the root of the correct GitHub repository. Keep `teacher/` and `icons/` as folders. Do not upload the ZIP as the only repository file.
3. Keep `.nojekyll`, `index.html`, `manifest.webmanifest`, `sw.js`, `teacher/`, and `icons/`.
4. In the repository, open **Settings → Pages**, choose branch `main` and folder `/ (root)`, then save.
5. After Pages finishes publishing, open the repository's Pages URL. The Student page is at the root and the Teacher page is at `/teacher/`.

Do **not** upload `Code.gs` to GitHub Pages. It is Apps Script server code, not a website file. The `Code.gs` copy in this folder came from a damaged pasted source and has not passed syntax validation; do not paste or deploy it. Keep using the valid source in your existing Apps Script project. If you need to change that backend, first get a clean copy from the Apps Script editor.

## Backend

Both website pages use the Apps Script `/exec` URL already configured in their HTML. GitHub Pages does not deploy or update that backend. Backend behavior depends on the currently deployed Apps Script version; the local `Code.gs` file is not a verified replacement.

If you change the Apps Script deployment URL, update it in both `index.html` and `teacher/index.html`, then upload those updated files to GitHub.
