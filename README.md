# Placement Tracker

Live site: https://vinitpatil519.github.io/placement/

The site reads the college inbox automatically and shows each placement opportunity in a table with:
stipend, PPO CTC, location, eligibility (worked out from the mail's criteria) and where to apply.
Mails that contain the NeoID — in the body or in an attached `.xlsx` / `.csv` sheet — appear under **Shortlisted**.

## How it works

```
College Gmail ──(every 1 min)──> Google Apps Script (apps-script/Code.gs)
                                   ├─ NeoID search in body + .xlsx/.csv attachments
                                   ├─ Claude API extracts company details (also reads PDF JDs)
                                   ├─ eligibility check against the profile in Code.gs
                                   └─ commits docs/data.json to this repo
GitHub Pages serves docs/ ──> website polls data.json every 60 s
```

There is no server to host. Apps Script runs free inside the Google account, and GitHub Pages hosts the site.
A new mail shows on the site within about 2–3 minutes: up to 1 minute for the trigger, plus about 1 minute for Pages to redeploy.

## One-time setup

1. **GitHub token.** Open https://github.com/settings/personal-access-tokens/new and create a fine-grained token.
   - Repository access: *Only select repositories* → `placement`.
   - Permissions: *Contents* → **Read and write**.
   - Copy the token.
2. **Claude API key.** Create one at https://console.anthropic.com/settings/keys. Add a few dollars of credit.
3. **Apps Script.** Sign in with the college account and open https://script.google.com.
   - Click *New project*. Name it "Placement Tracker".
   - Replace the contents of `Code.gs` with `apps-script/Code.gs` from this repo.
   - Open *Project Settings* (gear icon) → *Script Properties* and add:
     - `GITHUB_TOKEN` = the token from step 1
     - `ANTHROPIC_API_KEY` = the key from step 2
     - optional: `MODEL` (default is `claude-opus-5-5`; `claude-haiku-5-5` is much cheaper)
   - Back in the editor, select the `setup` function and click *Run*. Approve the Gmail and external request permissions.

`setup` installs the 1-minute trigger and scans the last 30 days of mail. Later runs only look at new mail.

## Changing things

- Profile (CGPA, 10th, 12th, NeoID): the `PROFILE` object at the top of `Code.gs`.
- Eligibility rules: `checkEligibility_` in `Code.gs`.
- Re-scan everything: run `resetAndRescan`. The next trigger run then reads the last 30 days again.
- Logs: Apps Script → *Executions*.

## Tests

`node tests/test.mjs` runs the NeoID, xlsx, eligibility and merge logic outside Apps Script.

## Privacy

The GitHub Pages site is public to anyone who has the link. It holds company details and the shortlist status, but no mail text and no NeoID.
Do not commit tokens or keys. They live only in the Apps Script properties.
