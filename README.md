# Daily meeting notetaker

Teams transcript → Claude (Gemini as fallback) → per-participant recap emailed to everyone, every weekday.

## 1. Entra app registration

1. **App registrations → New registration**: name `Daily Notetaker`, single tenant.
2. **Certificates & secrets → New client secret**. Copy the value.
3. **API permissions → Microsoft Graph → Application permissions**:
   - `OnlineMeetings.Read.All`
   - `OnlineMeetingTranscript.Read.All`
   - `Sites.Selected`
4. **Grant admin consent**.
5. Do **not** add `Mail.Send` here. It is granted in step 3, scoped to one mailbox only.
6. `Sites.Selected` only lets the app see sites it's explicitly granted on. Grant it write access
   to the one SharePoint site holding the ATA folder:
   ```
   POST https://graph.microsoft.com/v1.0/sites/{siteId}/permissions
   {"roles":["write"],"grantedToIdentities":[{"application":{"id":"<client-id>","displayName":"Daily Notetaker"}}]}
   ```
   This needs a signed-in admin (delegated `Sites.FullControl.All`), not the app's own credentials.

Note these values:

- the Application (client) ID and the Directory (tenant) ID;
- the Object ID under **Enterprise applications → Daily Notetaker**, which is not the one shown in App registrations;
- the meeting organizer's Object ID under **Entra → Users**.

## 2. Mailbox and meeting

- Create a shared mailbox for sending, e.g. `daily-notes@yourdomain`.
- In the recurring daily, open **Meeting options** and turn on automatic recording and transcription. The wording depends on the Teams version, e.g. "Record and transcribe automatically".
- Copy the join link from the calendar invite: right-click "Join the meeting now" and choose Copy link. It must be copied exactly.

## 3. Access policies

```powershell
.\setup-access-policies.ps1 -AppId <client-id> -ServicePrincipalObjectId <enterprise-app-object-id> `
    -OrganizerUpn <organizer@domain> -SenderMailbox <daily-notes@domain> [-EnableTranscription]
```

Wait about 30 minutes for the changes to propagate.

## 4. GitHub repository

Use a **private** repository. Go to **Settings → Secrets and variables → Actions**.

**Secrets**

| Name | Value |
|---|---|
| `CLIENT_SECRET` | App client secret |
| `CLAUDE_CODE_OAUTH_TOKEN` | Output of `claude setup-token` (uses your Claude Pro/Max plan, no API credits) |
| `GEMINI_API_KEY` | Gemini API key (fallback; optional if Claude is set) |

**Variables**

| Name | Required | Example / default |
|---|---|---|
| `TENANT_ID` | yes | Directory (tenant) ID |
| `CLIENT_ID` | yes | Application (client) ID |
| `ORGANIZER_ID` | yes | Organizer's Entra object ID |
| `SENDER_UPN` | yes | `daily-notes@yourdomain` |
| `MEETING_JOIN_URL` | yes, on first run | Join link from the invite |
| `MEETING_ID` | no | Printed in the log on the first run; set it to skip the lookup |
| `RECIPIENTS` | no | Comma-separated list. Default: organizer + invited attendees |
| `SUMMARIZERS` | no | `claude,gemini` — providers tried in order; ones without credentials are skipped |
| `CLAUDE_MODEL` | no | `sonnet` |
| `CLAUDE_FALLBACK_MODELS` | no | `haiku` — used by the CLI if the main model is overloaded |
| `GEMINI_MODELS` | no | `gemini-3.5-flash,gemini-3.8-flash,gemini-flash-latest` — tried in order, first one that works is used |
| `GEMINI_ENDPOINT` | no | `https://generativelanguage.googleapis.com/v1beta` |
| `OUTPUT_LANGUAGE` | no | `Brazilian Portuguese` |
| `LABELS_LANG` | no | `pt` or `en` |
| `ATTACH_TRANSCRIPT` | no | `true` to attach the raw transcript as .txt |
| `SHAREPOINT_SITE_ID` | yes | Graph site ID of the SharePoint site holding the ATA folder |
| `SHAREPOINT_DRIVE_ID` | yes | Graph drive ID of the document library holding the ATA folder |
| `ATA_FOLDER` | no | Folder name for the editable ATA docs. Default: `Daily ATA` |

## 5. External trigger

GitHub's own `schedule` trigger is not used (see above). Instead, point a free external cron
service (e.g. cron-job.org, EasyCron) at the `workflow_dispatch` REST API:

1. Create a **fine-grained GitHub personal access token**, scoped only to this repository, with
   the "Actions: Read and write" repository permission. Nothing else. Do this yourself in
   GitHub's UI (Settings → Developer settings → Fine-grained tokens) — keep the token private,
   it is only pasted into the external scheduler's config, never into this repo or GitHub secrets.
2. In the scheduler, configure an HTTP **POST** request:
   - URL: `https://api.github.com/repos/patobytes/teams-daily-notetaker/actions/workflows/daily-recap.yml/dispatches`
   - Headers: `Authorization: Bearer <your token>`, `Accept: application/vnd.github+json`,
     `X-GitHub-Api-Version: 2022-11-28`
   - Body: `{"ref":"main","inputs":{"dry_run":"false"}}`
3. Schedule it to fire a few times in a window after the daily ends, e.g. 13:30, 14:00 and 14:30
   UTC (10:30/11:00/11:30 BRT), Monday to Friday. Repeated firing is safe: the script checks
   whether today's ATA already exists in SharePoint and skips (no duplicate email) if it does, so
   only the first run that finds a ready transcript actually sends anything.

## 6. Test

1. After a daily that was transcribed, go to **Actions → Daily meeting recap → Run workflow** with `dry_run` checked.
2. Download the `recap-preview` artifact and open `recap_preview.html`.
3. When it looks right, run it again with `dry_run` unchecked to send a real email. From then on the external scheduler (step 5) takes over.

## Troubleshooting

- **403 on onlineMeetings/transcripts**: the access policy has not propagated yet, was not granted to the organizer, or admin consent is missing.
- **"No online meeting matches"**: the join URL was altered when copied, or `ORGANIZER_ID` is not the meeting owner.
- **"No transcript in the last 12h"**: transcription was not on, or the job ran too soon after the meeting. Transcripts can take a few minutes to become available.
- **403 on sendMail**: check `Test-ServicePrincipalAuthorization` and that `SENDER_UPN` is exactly the scoped mailbox.
- **"All summarizers failed"**: Claude and every model in `GEMINI_MODELS` failed. Check the
  per-provider error lines just above it in the log. Nothing is sent, so the next scheduler firing
  retries automatically.
- **401 from Claude**: `CLAUDE_CODE_OAUTH_TOKEN` expired or was revoked. Run `claude setup-token`
  again and update the secret. A usage-limit error means the Pro plan's limit was hit that morning;
  Gemini takes over for that run.
- **401/403 from Gemini**: if the key comes from Vertex AI rather than Google AI Studio, set
  `GEMINI_ENDPOINT` to `https://aiplatform.googleapis.com/v1/publishers/google`.

## Privacy

Claude (Pro plan) follows the account's "Help improve Claude" privacy setting; turn it off so
transcripts are not used for training. The Gemini free tier (fallback only) may use the content you send to improve Google's products. Keep that in mind for anything sensitive said during the daily, and tell the team that transcripts are processed this way (LGPD).
