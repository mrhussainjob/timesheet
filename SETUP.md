# Timesheet — Sheet edition

The page is static and can sit on GitHub Pages. The data lives in a Google
Sheet that nobody but you can open. Free, and no accounts for anyone else.

## How it hangs together

```
  your people  →  the page (GitHub Pages)  →  Apps Script web app  →  your Sheet
                  public, holds no data       runs AS YOU             shared with nobody
```

The page never touches the Sheet. It calls the web app, which is deployed
**Execute as: Me** — so the script reads and writes the Sheet with *your*
permission, whoever is using it. Your people never see the Sheet, never see
its link, and never need a Google account.

Every call carries a token. Tokens are UUIDs, one per person, handed out in
invite links. The web app URL on its own returns an error and nothing else.

## Setting it up — about ten minutes, once

1. **New Sheet.** sheets.new — call it anything. Don't share it with anyone.
2. **Extensions → Apps Script.** Delete whatever is in `Code.gs` and paste in
   the `Code.gs` from this folder. Save.
3. **Deploy → New deployment → Web app.**
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Deploy, then authorise it (it will warn that the app is unverified —
     that is normal for your own script; choose Advanced → Go to …).
4. Copy the **web app URL**. It ends in `/exec`.
5. Put `index.html` in the repo, turn Pages on, open the page, and paste that
   URL into the Connect box.
6. Fill in your name — that makes you the administrator. **This only works
   once**, while the Sheet is empty, so nobody can come along later and make
   themselves a second admin.
7. Add your people on the **People** tab. Each one gets an invite link. Send
   it to them and nobody else.

Whenever you change the script, **Deploy → Manage deployments → edit → Version:
New version**. Saving alone does not update the live web app.

## What each person sees

| | You | Everyone else |
|---|---|---|
| Their own month | yes | yes |
| Anyone else's hours | yes | no |
| Rates | all | their own |
| Dashboard, People, Logs | yes | no tabs at all |
| The Sheet | yes | never |

Their invite link signs them in on that device and keeps them signed in.
Nothing to remember, no password, no account.

## Rules the script enforces, server-side

- A resource asking for someone else's month gets their own instead.
- A resource cannot add people, change any rate, mark anything paid, or read
  the log. The answer is *Administrators only*.
- A month marked paid is read-only for that person; you can still correct it,
  and every correction is logged.
- An out time earlier than the in time is a night shift (22:00 → 06:00 = 8.00).
- Amount is always hours × the rate **in your Sheet** — never one supplied by
  the person being paid.
- One row per person per day: editing a day overwrites it rather than piling up.

All of this is checked in the script, not in the page, so editing the page in
a browser gets nobody anything.

## If somebody's link gets out

**People tab → New link.** The old one stops working that instant. Deactivating
someone does the same.

## Things worth knowing

- **An invite link is a password.** Anyone holding it is that person. Send them
  one to one, not to a group chat.
- **The page is public** (Pages on a free plan serves only from public repos),
  but it holds no data and no tokens — just code.
- **The Sheet is the backup.** Download it whenever; it is ordinary rows.
- **Quotas** are far beyond a small team: a script runs up to 6 minutes, 30 at
  once per user, and there is no published cap on web app requests.
- **Two people editing the same day** — the later save wins. Each write takes a
  lock, so nothing interleaves badly.
- Times typed as `9:00`, `09:00`, `9:00 AM` or `930` all work.

## Tested

36 checks against the script's logic — isolation, the paid lock, token
revocation, night shifts, totals — plus the whole thing driven end to end in a
real browser across separate profiles, on both transports (see below).

## The CORS detail, in case it ever matters

Apps Script answers no `OPTIONS` request, so the page never sends one. It
probes once with a harmless read and then sticks to whichever works:

- **post** — `fetch` with `Content-Type: text/plain`, which the browser sends
  without a preflight.
- **jsonp** — a `<script>` tag, which same-origin rules don't apply to.

The probe happens *before* any write, deliberately. A cross-origin POST whose
reply the browser refuses to show has still been delivered and run — so falling
back after one would do every write twice. Probing first makes that impossible.
