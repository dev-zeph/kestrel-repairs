# Kestrel repairs

Anchor Sprint 7 (Nov 30 to Dec 4, 2026). A repair tracker for Kestrel Property Management, a simulated client. It is built on Kofi's existing Google Sheet with Google Apps Script, so nothing moves and nothing is typed twice. It costs $0 and needs no card.

**Live link (one link, pick who you are):** https://script.google.com/macros/s/AKfycbxOgfvExOFMQxl4fbfbv14CZJlF2B_omg0gzAVs-FUJoG3ljKzQudWqhQjO9xKFXT5y/exec

**Demo recording:** _add link here_

## The problem in one paragraph

Repairs were slow after a request was logged, not before. Half of Gus's visits (95 of 190) failed because the tenant didn't know he was coming. Every visit with a notice sent first got in (18 of 18). Jobs waiting on a landlord had no deadline. Tenants were never told where things stood, so they chased. 29 of 120 rows were repeat reports, which added work for Kofi and calls for Marie.

## What's here

- `apps-script/`: the tool. `Code.gs` (sheet, web app, updates, notice, history), `Sorting.gs` (urgency sorting, office inbox, demo reset), one HTML file per page, `appsscript.json`, and `SETUP.md` (deploy in about 15 minutes).
- `transcripts/`: the group call, the one-on-ones with Kofi, Marie and Gus, and the Wednesday walkthrough.
- `problem-brief.md`, `solution-brief.md`, `updated-requirements.md`: what I found, the options I weighed, and what changed after the walkthrough.
- `mockups/`: the screens shown at the walkthrough.
- `friday-practice-script.md`: the three silent test tasks.

The client's data files (Kofi's request sheet and the tenant list) are not included. SETUP.md says where they go.

## One page per person

- **Tenants** (`?page=report`, `?page=track`): report a problem from any phone browser, then check where it stands with their unit and the last 4 digits of their phone. No app.
- **Kofi** (`?page=kofi`): every open request newest first. Sort by urgency groups them into Urgent, Medium, Not urgent and Unsure, and repeat reports sit under the first request with a one-click merge. Booking Gus and choosing "Tell tenant" sends the update and stamps the written notice. Check for new emails pulls in requests sent to the office address.
- **Gus** (`?page=gus`): only jobs whose written notice went out at least 24 hours ago, with pet and entry notes. Done, No one home and Dog update the sheet.
- **Marie** (`?page=marie`): any unit's full history with dates, ready to save as a PDF, plus every job waiting on an owner and for how long.
- **Landline tenants** like Earl: a call list in the sheet with words for Kofi to read out.

## Limits

Texts are logged, not sent (texting is paid). Real emails stay off until Marie sets LIVE_SEND to yes. The AI sorting uses Gemini's free tier, which may use the text for training, so a real rollout should use a paid key or the word check alone. The tool never sets priority; that stays with Kofi.
