# SE Storytelling Intake — SPFx web part

A SharePoint Framework web part for the SE Storytelling Bounty Program intake form: submitter info,
business unit, the eight "Presentation Expectations" answers, and a chunked video upload straight
into a SharePoint video library (Stream on SharePoint plays it automatically once it lands).

This was hand-authored against SPFx's documented patterns, then **actually build-verified**: Node 20
was installed via `nvm`, real current package versions were pulled from the npm registry (the
generator's own `common/dependencies.json` was extracted to get exact, current version pins — SPFx
had moved to 1.23.2 and TypeScript ~5.3.3 since this was first written), `npm install` ran for real
(2000 packages), and both `gulp bundle --ship` and `gulp package-solution --ship` complete clean
(exit 0), producing a real `sharepoint/solution/se-storytelling-intake.sppkg`. That process caught and
fixed two real bugs: a `File | null` vs `File | undefined` type mismatch on the file-picker handler,
and two unescaped apostrophes in JSX text that the lint step flags as errors.

What's **still unverified** because it needs a live tenant and a human browser login: the actual
SharePoint REST calls (list item creation, chunked upload against a real video library), the property
pane in a real page, and Stream playback of an uploaded file. See **Before go-live** below for that
checklist.

## What it does

- SE fills in their name (pre-filled from their SharePoint identity), org/region, manager, business
  unit, a brief story description, and a short answer for each of the 8 presentation-expectation
  elements.
- They attach their video file. The file name is generated for them
  (`BU_Region_LastFirst_v1.mp4`) — no manual naming convention to get wrong.
- Files over 8 MB upload in 8 MB chunks with a progress bar and automatic retry on a stalled chunk,
  so a flaky VPN connection doesn't force a restart from zero mid-upload.
- On submit, the video lands in a SharePoint video library and a matching item is created in a
  SharePoint list — that list is your system of record for judging.
- The form locks itself after the configured submission deadline.

## 1. SharePoint setup (do this first)

### Fast path: run the provisioning script

`scripts/Provision-SharePointAssets.ps1` creates the list, library, and all columns below in one
run (idempotent -- safe to re-run). Requires [PnP.PowerShell](https://pnp.github.io/powershell/):

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser   # once, if not already installed
./scripts/Provision-SharePointAssets.ps1 -SiteUrl "https://yourtenant.sharepoint.com/sites/YourSite" -RestrictReadToOwnItems
```

It'll open a browser for interactive login. Every cmdlet it uses was checked against the real
PnP.PowerShell 3.3.0 module signatures (not just written from memory) -- see the script's `.NOTES`
for exactly what that did and didn't cover. It has **not** been run against a live tenant, since
none was available to test against; try it on a test site first. If you'd rather create things by
hand (or the script hits something tenant-specific), the full schema is below.

### Video library

Create a standard **Document Library** — default name `SE Storytelling Videos` (configurable in the
web part's property pane). Nothing special to provision: any modern SharePoint document library
recognizes video files and renders the Stream player/transcoding automatically. No separate "Stream"
service to stand up.

### Submissions list

Create a **custom list** — default name `SE Storytelling Submissions` — with these columns:

| Internal name | Display name | Type | Notes |
|---|---|---|---|
| `Title` | SE Name | Single line of text | reuses the built-in Title column |
| `SEEmail` | SE Email | Single line of text | |
| `Org` | Org / Region | Single line of text | |
| `Manager` | Manager | Single line of text | |
| `BusinessUnit` | Business Unit | Choice | Values: `Routing`, `Data Center`, `Security`, `Campus (Wi-Fi & Edge Switching)` |
| `StoryDescription` | Story Description | Multiple lines of text (plain text) | |
| `Q1CustomerChallenge` … `Q8CallToAction` | matches the 8 presentation-expectation labels | Multiple lines of text (plain text) | one column per question, see `models/ISubmission.ts` for exact labels |
| `DurationConfirmed` | Duration Confirmed | Yes/No | |
| `NamingConfirmed` | Naming Confirmed | Yes/No | |
| `ConsentToFeature` | Consent To Feature | Yes/No | optional field, ok to omit |
| `VideoFileName` | Video File Name | Single line of text | |
| `VideoUrl` | Video URL | Hyperlink or Picture | |
| `VideoLibraryItemId` | Video Library Item Id | Number | links back to the library item |
| `SubmissionStatus` | Submission Status | Choice | Values: `Submitted`, `In Review`, `Judged`, `Winner` — default `Submitted` |

The exact internal-name ↔ model-key mapping lives in `SUBMISSION_LIST_FIELDS` in
`src/webparts/seStorytellingIntake/models/ISubmission.ts` — if your list's internal column names end
up different (SharePoint sometimes mangles internal names on creation), update that map rather than
the service code.

**Recommended permission setting:** on the submissions list, enable *item-level permissions →
"Read access: Read items that were created by the user"* (List Settings → Advanced Settings). That
keeps one SE from browsing or editing another SE's submission while still letting everyone submit.
Program admins/judges need Full Control or Design to see everything.

## 2. Local build

Prerequisites: Node.js **18.17.1–18.x or 22.14+** — that's what `@microsoft/sp-webpart-base@1.23.2`
officially declares support for. (In practice this was built and verified on Node 20.20.2 with only
`EBADENGINE` warnings, no failures — but stick to an officially-supported version for anything you'll
maintain long-term.) This targets **SPFx 1.23.2** (SharePoint Online). If you're on SharePoint Server
(on-prem), SPFx versions are capped much lower per SP release — check before building against 1.23.

```bash
npm install
npx gulp trust-dev-cert      # once, for local HTTPS workbench testing
npx gulp serve --nobrowser
```

The local workbench (`https://localhost:4321/temp/workbench.html`) can render the form but can't
reach real SharePoint data. To test against your actual list/library during development, use the
**hosted workbench** instead: `https://<your-tenant>.sharepoint.com/_layouts/15/workbench.aspx`,
with `gulp serve` still running locally.

## 3. Package and deploy

```bash
npx gulp bundle --ship
npx gulp package-solution --ship
```

This produces `sharepoint/solution/se-storytelling-intake.sppkg`. Upload it to your tenant **App
Catalog** (Site Contents → Apps). `skipFeatureDeployment` is set to `true` in
`config/package-solution.json`, so once it's in the catalog it's available tenant-wide without a
per-site "Add an app" step — but you still need to add the web part to a page:

1. Go to the page you want the form on → Edit → `+` → find "SE Storytelling Intake".
2. Open the web part's property pane (edit icon) and set:
   - **Submissions list name** — must match the list you created in step 1.
   - **Video library name** — must match the library you created in step 1.
   - **Submission deadline** — `2026-08-31` by default; the form auto-closes after this date.
   - **Max video size (MB)** — `4096` (4 GB) by default, generous for a 30-minute 1080p H.264 export.

## Known limitations & things to verify

- **No cross-session resume.** A chunk that fails mid-upload retries automatically (up to 4 attempts
  with backoff), but if the SE closes the tab or the browser crashes mid-upload, they restart from
  zero on that file. True resume-after-reload would mean persisting the upload session id and byte
  offset (e.g. in `localStorage`) and re-attaching to the same SharePoint upload session — a
  reasonable v2 if large-file reliability turns out to still be a problem after the recording-settings
  guidance in the form (1080p H.264, not 4K/ProRes) is in place.
- **No client-side video compression**, by design — see the reasoning from earlier in this project:
  SharePoint/Stream already transcodes on the server side for playback, and browser-side transcoding
  (ffmpeg.wasm etc.) is slower and heavier than just uploading. The one lever pulled here is upload
  *reliability* (chunking + retry), not file size.
- **PnPjs compiles clean, but its calls are untested against a live tenant.** `SubmissionService.ts`
  compiles without errors against `@pnp/sp@3.26.0` (the current 3.x release), so the TypeScript shapes
  are right. What's *not* verified is runtime behavior against a real SharePoint site — the chunked
  upload's `StartUpload`/`ContinueUpload`/`FinishUpload` REST sequence in particular, since that only
  a live tenant + a real large file can exercise. Test that path explicitly (see **Before go-live**).
- **File-name collisions**: `SubmissionService.ensureUniqueFileName` checks the library before
  upload and appends `-2`, `-3`, … so two SEs with the same name/region/BU never overwrite each
  other. Re-submissions from the same SE will also get a new suffixed file rather than overwriting —
  if you want "resubmit replaces the old file" behavior instead, that's a small change to that method.

## Connecting this to the Roster & Tracker dashboard

If you're also using the browser-based Roster & Tracker artifact from earlier in this project: export
`Name`, `Org` (as Region), and `BusinessUnit` from the submissions list (List → Export to Excel, or a
Power Automate flow) and bulk-paste those three columns into the tracker's importer. The tracker
doesn't currently have Manager or Org columns of its own — say the word if you want those added so a
straight export/import round-trips without reshaping.

## Before go-live

- [ ] Submit one real test video end-to-end, including one **larger than 8 MB** so the chunked path
      (not just the single-shot path) actually gets exercised.
- [ ] Confirm the deadline lock behaves as expected (temporarily set `submissionDeadlineIso` to a past
      date, verify the form shows the closed message, then set it back).
- [ ] Confirm item-level list permissions — log in as a test SE account and verify they can't see
      other SEs' rows.
- [ ] Spot-check the generated file names against the naming convention with a couple of real SE
      names (hyphenated last names, accented characters, etc.) — `utils.ts` strips non-alphanumeric
      characters, which may over-simplify some names; adjust `sanitize()` if that matters to you.
