<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="assets/pounce-wordmark-on-dark.svg">
    <img src="assets/pounce-wordmark.svg" alt="Pounce" width="340">
  </picture>
</p>

<h3 align="center">You apply. Pounce handles the rest.</h3>

<p align="center">
Take a breath. Pounce keeps watch while you get ready.<br>
It finds jobs, scores them against your resumes, tailors a copy of your own resume, and tracks replies,
all inside your own Google Sheet.<br>
<b>You review and submit every application. Pounce never applies for you.</b>
</p>

---

## Why this exists
Looking for a job meant 3 to 4 hours a day of searching, rewriting the same resume for each role, and
tracking replies by hand. Pounce automates the watching and the resume editing so the time goes to the
part only a person can do: choosing where to apply and applying well.

## What "the rest" means
| Pounce handles | You still do |
|---|---|
| Searching alerts and public job feeds | Choosing where to apply |
| Scoring every role against your resumes | Checking each tailored resume before you send it |
| Tailoring a copy of your resume | Pressing apply, interviews, decisions |
| Tracking employer replies | |

It saves the tiring legwork. It does not promise interviews or offers.

## What it does

| Step | What happens |
|---|---|
| **Collect** | Reads job alert emails (read-only Gmail), public Greenhouse, Lever and Ashby company boards, and the public feeds of four remote job boards. Extra alert senders can be added in a sheet. |
| **Score** | Removes duplicates and scores every job from 0 to 100 against your resumes with an AI model. |
| **Shortlist** | A clean **To Apply** sheet shows only jobs at or above your minimum score, with the link, the best resume and status. |
| **Tailor** | Copies your own Google Doc resume (same layout, fonts and bullets) and rewords only the summary, bullets and skills lines to match the job. Limited per role per day. |
| **Track** | Labels employer replies from your inbox. |
| **Run** | A time trigger runs it every 6 hours, even when your laptop is off. |

## Design choices
- **No scraping or bot automation** of LinkedIn, Naukri or Indeed. Their job alert emails are used instead.
- **Public feeds only** for company and remote boards, each linking back to the job's own page, at most once every 6 hours.
- **Narrow permissions.** Gmail is read-only. Everything runs inside your own Google account. There is no Pounce server.
- **Your data stays masked.** Emails, phone numbers and profile links are removed before text is sent to the AI. Name and contact lines of your resume are locked and never edited.
- **Job text is treated as data, never as instructions** (prompt-injection defence). Numbers the AI adds that are not in your resume are flagged for you to check.
- **Cost control.** Pay-as-you-go AI use, with a daily call cap. You decide whether to add credit; nothing is charged automatically unless you turn on auto-reload yourself.

## Quick start (allow an hour or two the first time)
1. Make a separate Gmail account for job hunting (keeps everything in one place and easy to check).
2. Put your resumes in Google Docs (one per target role) in one Drive folder.
3. Create a new Google Sheet, then **Extensions > Apps Script**. Paste `src/Code.gs` and `src/appsscript.json`
   (turn on *Show appsscript.json* in Project Settings).
4. Reload the Sheet and use the **Job Assistant** menu in this order:
   **1. Set up sheets**, **2. Save AI key**, **3. Run now**, **4. Turn on automatic runs**.
5. On the **Settings** and **Resumes** sheets add your locations, years of experience and your resume links.
6. Create job alerts on LinkedIn, Naukri and others, pointed at the job Gmail.

> Google will show an "unverified app" screen the first time, because it is your own script. Review the
> permissions it lists and continue only if you are happy with them.

## Key settings
| Setting | Default | Meaning |
|---|---|---|
| Minimum score to shortlist | 60 | Jobs below this stay out of **To Apply** |
| Resumes to tailor per day | 8 | Overall daily cap |
| Resumes to tailor per role per day | 2 | Spreads tailoring across your target roles |
| Maximum AI calls per day | 300 | Hard cost limit |
| AI provider | claude | `gemini` is a free-tier alternative |

## Honest limits
- Early version. Tested with mocked Google services and a practice form, not yet at scale.
- It saves searching, reading and resume editing. It does not apply for you or guarantee interviews.
- Alert emails arrive on the portals' own schedule, so "first" means within hours, not seconds.
- Defaults are set for India-based searches (locations, sources). Edit the Settings sheet for yours.

## Optional: form helper
`src/fill_form.py` is a Playwright script that fills a company's application form from `my_details.json`
and stops before **Submit**. Copy `my_details.example.json` and keep your own file private (it is git-ignored).

## Run the tests
    node tests/test_sheet.js
    python tests/test_fill_form.py

## Built with
Google Sheets, Google Apps Script, Claude API (or Gemini), Python, Playwright.
Developed with AI assistance (Claude).

## Brand
Wordmark, icon and colours are in [`assets/`](assets/). Fonts: Bricolage Grotesque, Instrument Serif and
Hanken Grotesk, all under the SIL Open Font License.

## Licence
Pounce is **free for personal and other noncommercial use** under the
[PolyForm Noncommercial License 1.0.0](LICENSE). You can use it for your own job search, study it, change it
for yourself and share it with others for free, as long as the licence text and the notice in
[`LICENSE`](LICENSE) stay with it.

**Not allowed without my written permission:** selling Pounce, putting it inside a paid product or service,
or using it for a business.

Want to use Pounce commercially (for example in a paid career-coaching service)? Open an issue on this repo.

Copyright (c) 2026 Datainsightsby-Ashish. This is a "source-available" licence, not an open-source one.
