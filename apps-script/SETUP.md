# Kestrel repairs: setup (about 15 minutes)

1. Create a new Google Sheet called "Kestrel repair requests".
2. File > Import > Upload `client-files/kofi-request-sheet.csv` > "Insert new sheet(s)". Rename that tab to **Requests**.
3. File > Import > Upload `client-files/tenant-export-2026-11-27.csv` > "Insert new sheet(s)". Rename that tab to **Tenants**. Delete the empty "Sheet1".
4. Extensions > Apps Script. In the editor:
   - Project Settings (gear) > tick "Show appsscript.json". Replace its contents with `appsscript.json`.
   - Replace Code.gs with `Code.gs`.
   - Add HTML files (+ > HTML) with these exact names and paste each one in: Styles, Home, Report, Track, Gus, Marie, Kofi, Calls.
   - Save.
5. Back in the sheet, reload the page. A **Kestrel** menu appears. Click Kestrel > Set up (run once) and approve the permissions. (Google warns the app is unverified because it's yours; click Advanced > Go to project.)
6. In the new **Settings** tab, put your own email in DEMO_EMAIL if you want to see the tenant emails. Leave LIVE_SEND as "no".
7. Apps Script editor > Deploy > New deployment > type Web app > Execute as **Me**, Who has access **Anyone**. Copy the /exec link. That's the one link for Rishabh.
8. Test the link in a private browser window (no Google sign-in) before Friday.

After you change code: Deploy > Manage deployments > edit (pencil) > Version: New version > Deploy. The link stays the same.

## Sorting and the office inbox (added Dec 3)
1. In the Apps Script editor, add a script file (+ > Script) named **Sorting** and paste `Sorting.gs`. Replace Code.gs, Kofi, Gus and appsscript.json too.
2. In the sheet: Kestrel > **Set up** again. It adds the `triage` and `triage_why` columns, the new Settings rows, red rows for possible emergencies, and a trigger that checks the inbox every 5 minutes. Google asks for two new permissions (read Gmail, call the AI). Approve them.
3. Settings tab: put the office address in **OFFICE_EMAIL**. For the demo use your own Gmail with +kestrel, e.g. yourname+kestrel@gmail.com. Emails to that address become requests; replies to our updates are filed on the request.
4. AI (optional, free): get a key at aistudio.google.com > Get API key (no card). Kestrel > **Set the AI key**, paste it. It's stored in the script, not the sheet. Set AI_SORTING to "no" to use the word check only.
5. Kestrel > **Test the sorting**. Writes a "Sorting test" tab: how often the word check and the AI agree with Kofi's own priority on all 120 requests, plus 20 trick cases.
6. Deploy a new version.

How sorting works: Kofi's page opens with every open request, newest first, with all the details. **Sort by urgency** groups them into Urgent, Medium, Not urgent and Unsure. The tenant's "URGENT" is kept in tenant_said_urgent but never moves a request. The word check and the AI read what's actually wrong: urgent from either one wins, and when they disagree in a way that matters the request goes to Unsure so Kofi reads it. Kofi's own priority overrides the sorter (emergency puts it in Urgent; normal takes it out of Urgent). The tool never fills in priority.

Repeat reports: a new request for the same unit and the same kind of problem (or a "still waiting" with no new problem) is flagged "Follow-up to #N". The tenant automatically gets "We already have this as request #N" with where it stands, not a second "We've got it". On Kofi's sorted view the follow-up sits under the first request, and **Merge** closes it and copies what the tenant said into the first request's notes. Same unit but a different problem is flagged "Same unit as #N, different problem?" and left alone.

## Pages (one link, pick who you are)
- `?page=report` tenant reports a problem (lands as a new row, Kofi sets priority)
- `?page=track` tenant checks their repair (unit + last 4 of phone)
- `?page=kofi` the office: book Gus, choose "Tell tenant", the update sends
- `?page=gus` Gus's day: only jobs with 24h notice, Done / No one home / Dog
- `?page=marie` unit history with dates (Save as PDF) + every job waiting on an owner

## In the sheet (real Kofi)
- Choose a value in **tell_tenant** on any row and the update goes out the way that tenant can get it; **tenant_told** and **notice_sent** stamp themselves.
- Kestrel > Today's calls: landline tenants with a script to read out.
- Kestrel > Email Gus his list for tomorrow.

## Not connected (on purpose)
- Texting needs a paid service (a few dollars a month). Text updates are logged in the Log tab, not sent.
- Emails only go to DEMO_EMAIL until LIVE_SEND is "yes", which Marie has to approve.
