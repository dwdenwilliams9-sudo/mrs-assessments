# MRS Assessments

Electronic written assessments for **Mines Rescue Services South Africa** – Rescue Team Members and Surface Fire Responders.

- Delegates log in with a unique login and PIN, register (name, surname, mine, team, cellphone, optional email), accept the MRS rules and POPIA declaration, and write the test as **monkey puzzles** (coded answer banks with deliberate distractors) and true/false questions.
- The assessor creates sessions, prints login slips, watches progress live and **marks every submitted test with one button**: Competent / Not Yet Competent, a printable result sheet and the full memo comparison.
- The MRS badge is the app icon and heading badge; Surface Fire Responder courses show the SFR badge.

## How it fits together

| Part | Where | What it holds |
|---|---|---|
| The app (this repository) | GitHub Pages – `https://dwdenwilliams9-sudo.github.io/mrs-assessments/` | Screens only. **No questions, no answers.** |
| The server | Google Apps Script, attached to the Google Sheet (`apps-script/Code.gs`) | Logins, marking, security. |
| The database | Your private Google Sheet | Courses (with answer keys), sessions, delegates, answers and results. |

Answer keys are **never** stored in this public repository. They are loaded into the Google Sheet from the private course pack (`MRS_Course_Pack.json`), which is kept off GitHub. Delegates only ever receive the questions and a coded answer bank; marking happens on the server.

## One-time set-up

1. **Google Sheet** – create a blank Google Sheet (e.g. "MRS Assessments – Database").
2. **Apps Script** – in the Sheet choose *Extensions → Apps Script*, replace the contents of `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs) and click *Save*.
3. **Run set-up** – choose `setup` in the function list and click *Run*. Allow the permissions (*Advanced → Go to project → Allow*). Four tabs are created: Settings, Courses, Sessions, Delegates.
4. **Deploy** – *Deploy → New deployment → Web app*, *Execute as: Me*, *Who has access: Anyone* → *Deploy*. Copy the **Web app URL** (ends in `/exec`).
5. **Connect the app** – in this repository open `config.js`, click the pencil (edit), paste the URL between the quotes of `apiUrl`, and *Commit changes*.
6. **GitHub Pages** – *Settings → Pages → Build and deployment → Source: Deploy from a branch → Branch: `main` / `(root)` → Save*. After a minute the app is live at the address above.
7. **First login** – open the app, choose *I am the assessor*, create the assessor password, then *Courses and settings → Choose course file or pack…* and load `MRS_Course_Pack.json`.

To install it as an app: open the link on a phone and choose *Install app* / *Add to Home screen* – it appears with the MRS badge.

## Updating

- **Screens** – change files in this repository; GitHub Pages republishes automatically.
- **Server** – paste the new `Code.gs` into Apps Script, then *Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy*. The URL stays the same.
- **Courses / memos** – load a new course pack in *Courses and settings*. Existing courses are only replaced after you confirm; pass marks and times you set are kept.

## Course file format

See *Courses and settings → Copy course template* in the app. Sections are `match` (monkey puzzle with a `bank`) or `tf` (true/false). Each question has `n`, `q`, `marks`, and either `slots` + `key` (bank ids) or a true/false `key`. Set `"badge": "SFR"` for Surface Fire Responder courses.
