<p align="center">
  <img src="assets/social-preview.png" alt="Pounce. You apply. Pounce handles the rest." width="100%">
</p>

<p align="center">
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

## Free or paid? Pick your AI (about 2 minutes)

Pounce runs on Google Sheets and Apps Script, which are free. The only possible cost is the AI that reads and scores jobs.
You can run Pounce **for free** with a Google Gemini key, or pay a few rupees a day for Claude.

| | **Free: Google Gemini** | **Paid: Claude** |
|---|---|---|
| Cost | ₹0 (Google's free tier) | about ₹0.46 per application in my own use, about ₹2-4 per tailored resume |
| Setup | free key from Google AI Studio | key from the Anthropic console, with a small prepaid balance |
| Limits | small daily limits that Google can change | none, you pay as you go |
| Privacy | Google may use what you send to improve its products | not used to train models on the paid API |
| Best for | trying Pounce, a few searches a day | heavier use, best resume quality |

**Free setup, 4 steps**
1. Go to [aistudio.google.com/apikey](https://aistudio.google.com/apikey), sign in and press **Create API key**. Copy it. Keep it private, never paste it in a chat, a post or a screenshot.
2. In your Pounce Sheet open the **Settings** sheet. Change **AI provider (claude or gemini)** to `gemini`. Leave **Gemini model** as it is (`gemini-3.5-flash-lite`).
3. Open **Pounce > Setup > 2. Save AI key** and paste the key.
4. Press **Pounce > Run now**.

**Good to know about the free route**
- Pounce hides emails and phone numbers before anything is sent to the AI, but your resume text and job text are still sent.
  Google's free tier may use them to improve its products. If that matters to you, use the paid route.
- Free limits are small and change, so look at your limits in AI Studio. If you see "limit" or "429" on the **Problems** sheet,
  lower **Maximum AI calls per day** in **Settings**. Pounce just scores fewer jobs per day and carries on.
- Pounce waits a few seconds between free calls on purpose, to stay inside Google's per-minute limit.
- I built and tested Pounce mostly with Claude. Gemini works, but I have not compared resume quality side by side.

## Quick start (allow an hour or two the first time)
1. Make a separate Gmail account for job hunting (keeps everything in one place and easy to check).
2. Put your resumes in Google Docs (one per target role) in one Drive folder.
3. Create a new Google Sheet, then **Extensions > Apps Script**. Paste `src/Code.gs` and `src/appsscript.json`
   (turn on *Show appsscript.json* in Project Settings).
4. Reload the Sheet and open **Pounce > Setup (first time only)**. Use it in this order:
   **1. Set up sheets**, **2. Save AI key** (the key from the free or paid choice above), then **Run now**, then **3. Turn on automatic runs**.
5. On the **Settings** and **Resumes** sheets add your locations, years of experience and your resume links.
6. Create job alerts on LinkedIn, Naukri and others, pointed at the job Gmail.

That is all. From then on Pounce runs by itself every few hours. The **Efficiency** sheet is built automatically and
updates on its own: jobs found, good matches, replies, and what the AI costs per job and per application. It reads a small
**Usage** sheet that logs token counts only (never job or resume text).

### Everyday use
- Open **To Apply**. Jobs are listed Fresh first (posted in the last 2 days), then this week, then older. Jobs you
  mark **Applied** drop to the bottom and turn grey.
- **Pounce > Tailor resume for selected job** makes an ATS-friendly resume for the row you click.
- **Pounce > Repair and health check** fills in missing dates, company names and locations from your alert emails,
  corrects any company that does not match its email, and writes a plain report on the **Health** sheet.
  It re-reads your alert emails with the AI, so it costs about ₹1-2 each time. Run it when you need it, not all day.

### Known limits (honest list)
- LinkedIn and Naukri do not give a real posting date to alert emails, so **Posted** is the date of the alert.
- Some jobs have no location or date because the source never prints one. Open the job link to see it.
- The AI can occasionally pair a job with the wrong company. Pounce checks this against the email and fixes
  or blanks it, but glance at the company before you apply.
- Pounce never applies for you. It finds, scores, tailors and tracks. You press Apply.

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
