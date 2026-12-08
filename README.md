# Feedback.java: daily training feedback

A one-page feedback form (your branding, your domain) that saves every answer
into a Google Sheet. Free: Google Apps Script + free static hosting.

```
site/index.html        the form students open (all design + code in one file)
apps-script/Code.gs    the backend: paste into your Google Sheet's Apps Script
```

## 1. Google Sheet + backend (10 minutes)

1. Go to sheets.new and name the sheet **Training Feedback**.
2. **Extensions → Apps Script**. Delete what's there, paste all of `apps-script/Code.gs`, press Save.
3. In the function dropdown at the top choose **setup**, press **Run**, and allow the permissions
   (Google shows "unverified app" because it's your own script: Advanced → Go to project → Allow).
   This creates the **Responses** and **Summary** tabs.
4. **Deploy → New deployment** → gear icon → **Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Deploy, then copy the **Web app URL** (ends in `/exec`).
5. Open that URL in a browser: it should say *"Exit ticket backend is running."*

> Changed Code.gs later? Use **Deploy → Manage deployments → Edit (pencil) → Version: New version**.
> That keeps the same URL. "New deployment" would give a new URL.

## 2. Connect the form

Open `site/index.html`, find `CONFIG` near the bottom and set:

```js
scriptUrl: 'https://script.google.com/macros/s/XXXX/exec',
startDate: '2026-12-08',   // Day 1 of training: the form picks today's day automatically
skipSundays: true,
```

Until `scriptUrl` is filled the page runs in **demo mode**: everything animates, nothing is saved.
The quick-pick topic chips for "fuzzy" are in `CONFIG.topics`, one list per day: edit them to match what you actually taught.
Test once with the real URL and check that a row appears in **Responses**.

## 3. Put it on training-feedback.thedurgesh.in (free)

**Netlify (easiest, no Git):**
1. Log in at app.netlify.com → **Add new site → Deploy manually** → drag the `site` folder in.
2. **Domain management → Add a domain** → `training-feedback.thedurgesh.in` → Verify.
3. At your domain's DNS (wherever thedurgesh.in is managed: GoDaddy, Hostinger, Cloudflare…) add:

   | Type  | Name / Host         | Value                         |
   |-------|---------------------|-------------------------------|
   | CNAME | `training-feedback` | `your-site-name.netlify.app`  |

4. Wait 5–30 minutes. Netlify issues the free HTTPS certificate on its own.

Already host thedurgesh.in on **Vercel**? Then do the same there: new project from the `site`
folder, add the domain, and Vercel tells you the exact CNAME (usually `cname.vercel-dns.com`).
On **Cloudflare** DNS, set the record to "DNS only" (grey cloud) until HTTPS is issued.

To update the form later: change `index.html` and drag the folder into Netlify again (Deploys tab).

## Reading the results

- **Responses**: one row per ticket, with ticket number, day, rating, understanding, pace and the 3 texts.
- **Summary**: tickets and average rating per day, understanding and pace counts per day,
  and the "still fuzzy" list (newest first): read this every evening and start the next class with it.
- Excel copy any time: **File → Download → Microsoft Excel (.xlsx)**.

## How it behaves

- Required: rating, understanding (Grasp), pace. Missing ones get a red squiggle and show up in a "Problems" panel, like a compile error.
- The run console starts the moment a student taps Run submit(); the network works in the background,
  so it never feels slow on college Wi-Fi.
- No signal? The ticket is saved on the phone and sent automatically when it's back online.
- A retry never creates a duplicate row (each ticket has an ID). Two students at the same second still
  get different ticket numbers (the script uses a lock).
- Spam bots fill a hidden field and are ignored. Text like `=SUM(...)` is stored as plain text.
- Name is optional, so students can stay anonymous and be honest.

## Change the words or look

Everything is in `index.html`: the questions are plain HTML in the middle, colours are at the top of
the `<style>` (`--red`, `--blue`, `--paper`), and your name, course and batch are in `CONFIG`.
If you change the answer choices for "understanding" or "pace", change the same words in
`ALLOWED` at the top of `Code.gs`.
