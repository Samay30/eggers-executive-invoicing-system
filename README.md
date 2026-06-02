# Eggers Executive Search — Invoice Review Portal

Internal multi-user invoice approval system for Eggers Executive Search. Turns a Candidate Placement Invoice Form (Excel) on SharePoint into a sent invoice email plus a row in the Master Placements and Invoice Tracker, with role-based approval.

This is **v4**. The major changes from earlier versions:

- **SMTP** for outbound email (replaces EmailJS — no paid subscription needed)
- **Real SharePoint folder walking** — fetches files from each submitter's subfolder under *EES Placements / New Placement Form Process / \<Submitter\>*
- **Automatic tracker population** — on approval, a row is appended to *Master Placements and Invoice Tracker.xlsx* via the Microsoft Graph Excel API
- **Three-user role-based auth** — Adrian (approver), Aaron and Jason (submitters), with username login

---

## Tech stack

- **Next.js 14** App Router on **Vercel**
- **TypeScript** end-to-end
- **Microsoft Graph API** for OneDrive/SharePoint read + Excel write
- **Nodemailer** for SMTP send (server-side, never in the browser)
- **Tailwind CSS** for styling
- **PBKDF2** password hashing, **HMAC-SHA256** session tokens

No database. Workflow state and the audit log live in JSON files inside the same SharePoint folder; the tracker row goes into Adrian's master Excel.

---

## What the system does

1. Aaron or Jason uploads a placement form (or it's already in *New Placement Form Process / <their name> /*)
2. The app extracts every field from the Excel form automatically
3. The submitter reviews/edits the auto-extracted data and sets recruiter commission %
4. They click **Submit** → workflow status flips to `submitted`, Adrian gets a notification email
5. Adrian opens it in the review queue, edits if needed, clicks **Approve**
6. On approval the system:
   - Sends the formal invoice email (TO = AP contact, CC = Jason + Aaron + recruiters + hiring officials)
   - Appends a row to the Master Placements and Invoice Tracker
   - Writes a record to the audit log
   - Marks the invoice approved (immutable from here)

---

## First-time setup

### 1. Microsoft Azure (one-time)

In the Azure portal → Microsoft Entra ID → App registrations:

1. Create a new app registration (e.g. *Eggers Invoice System*)
2. Under **API permissions**, add the Microsoft Graph **application** permissions:
   - `Files.ReadWrite.All`
   - `Sites.ReadWrite.All`
3. Click **Grant admin consent**
4. Under **Certificates & secrets**, create a new client secret — copy the *Value* immediately, it's only shown once
5. Note the **Application (client) ID**, **Directory (tenant) ID**, and the client secret value — paste into `AZURE_*` env vars

### 2. SharePoint IDs

Open Graph Explorer at <https://developer.microsoft.com/graph/graph-explorer>. Sign in with an account that has access to the EES site, then:

```
GET https://graph.microsoft.com/v1.0/sites/wowthisisdumb.sharepoint.com:/sites/EggersExecutiveSearch
```

→ The response gives the site `id`. Use that for `ONEDRIVE_SITE_ID`.

```
GET https://graph.microsoft.com/v1.0/sites/{site-id}/drives
```

→ Look for "Documents" in the list, copy its `id` to `ONEDRIVE_DRIVE_ID`.

If you want to skip the path resolution and point at the exact subfolder:

```
GET https://graph.microsoft.com/v1.0/drives/{drive-id}/root:/EES%20Placements/New%20Placement%20Form%20Process
```

→ Copy that `id` to `ONEDRIVE_PLACEMENTS_FOLDER_ID`.

### 3. Master tracker IDs

The tracker file lives in Adrian's *personal* OneDrive (`wowthisisdumb-my.sharepoint.com`), which is a different drive from the EES site documents. You need a separate set of IDs:

```
# In Graph Explorer signed in as Adrian:
GET https://graph.microsoft.com/v1.0/me/drive/root/search(q='Master Placements')
```

→ Copy `parentReference.driveId` to `TRACKER_DRIVE_ID` and `id` to `TRACKER_FILE_ID`.

If the tracker has a formatted Excel **Table** (not just a sheet of cells), set `TRACKER_TABLE` to the table's name — the code will then use the cleaner Tables API which preserves formulas and formatting. Otherwise leave it blank and the code falls back to appending the next free row.

### 4. SMTP

For Microsoft 365 SMTP:

```
SMTP_HOST=smtp.office365.com
SMTP_PORT=587
SMTP_USER=invoices@eggersesearch.com   (or any mailbox you can send from)
SMTP_PASSWORD=<that mailbox's password or app password if 2FA on>
SMTP_FROM="Eggers Invoicing" <invoices@eggersesearch.com>
```

> **Heads up:** Microsoft has been disabling basic SMTP AUTH for new M365 tenants since 2022. If you see a 535 authentication error on first send, either ask your M365 admin to re-enable SMTP AUTH for the sending mailbox, or swap to Resend / Postmark / SendGrid (any transactional service works — same `SMTP_*` variables, different host/port/credentials).

### 5. User password hashes

For each of Adrian, Aaron, Jason, run:

```bash
node scripts/hash-password.mjs "their-chosen-password"
```

…and paste the output into `AUTH_PASSWORD_HASH` (Adrian), `AUTH_AARON_PASSWORD_HASH`, and `AUTH_JASON_PASSWORD_HASH`.

---

## Tracker column mapping

**Important: the tracker column list in `lib/tracker.ts` is a best-effort guess.** Open Master Placements and Invoice Tracker, look at row 1, and adjust `TRACKER_COLUMNS` so its entries match the order and names of your actual columns. The mapping is in plain TypeScript so you can edit it without rebuilding anything fancy.

If your tracker uses a formatted Table object (recommended), set `TRACKER_TABLE` to the table name in your env vars. With a Table, columns match by NAME (the `header` field in each entry), so the order in the array doesn't matter — only the headers do.

If your tracker is a plain sheet, columns match by POSITION. The order in `TRACKER_COLUMNS` is the left-to-right write order, starting at column A.

---

## Health check

`GET /api/health` returns a status JSON showing which env vars are configured (boolean only — values aren't exposed). Useful for verifying deploy config:

```json
{
  "status": "ok",
  "checks": {
    "auth_jwt_secret":     true,
    "auth_password_hash":  true,
    "smtp_host":           true,
    "tracker_file_id":     true,
    ...
  }
}
```

---

## Things to test first

After deployment, in this order:

1. **Sign in as adrian / aaron / jason** — confirm all three log in successfully
2. **`GET /api/health`** — confirm all env var checks are `true`
3. **As aaron**: upload a placement form, save draft, submit — verify Adrian gets an email
4. **As adrian**: open the submitted invoice, click Approve — verify:
   - The invoice email arrives at the AP contact + CCs
   - A new row appears in the Master Tracker
   - The audit log JSON in SharePoint shows the new entry

If any of these fail, check the runtime logs in Vercel — every server route logs to `console.error` with a `[module]` prefix.

---

## Phase 3 — still open

- Calendar invite generation for candidate start date (in spec, not built)
- Optimistic concurrency on the workflow JSON (race-conditions if two users edit simultaneously — currently last-write-wins)
- A `/review` page that's separate from `/invoices` (today's single page handles both roles via the `useAuth` hook)
- OAuth2 SMTP support for tenants with basic auth disabled

---

Maintained by Samay Bhojwani, based on spec by Adrian Rider, COO.

---

## Loxo Integration (auto-fill invoices from placements)

When a recruiter marks a candidate as "Placed" in Loxo, the system automatically fetches all the placement data and creates a pre-filled invoice draft in the review queue — no manual form-filling needed.

### How it works

```
Loxo: candidate marked "Placed"
  → POST /api/loxo/webhook  (Loxo fires this automatically)
    → Fetches: placement → job → person → company (4 API calls)
      → Maps fields to PlacementInvoice
        → Appends draft to OneDrive log
          → Appears in /invoices dashboard for review
```

### Loxo setup (one-time, ~5 minutes)

#### 1. Get your Loxo API key
Loxo → Settings → API Keys → Create key → copy the value

#### 2. Add environment variables
```
LOXO_AGENCY_SLUG=your-agency-slug        # the subdomain before .app.loxo.co
LOXO_API_KEY=your-api-key
LOXO_WEBHOOK_SECRET=make-up-a-secret     # optional but recommended
```

#### 3. Register the webhook in Loxo
In Loxo → Settings → Webhooks → Add webhook:
- **Event**: Placement Created
- **URL**: `https://your-vercel-domain.vercel.app/api/loxo/webhook`
- **Secret**: same value as `LOXO_WEBHOOK_SECRET`

Or use the Loxo API directly:
```bash
curl -X POST https://{slug}.app.loxo.co/api/webhooks \
  -H "Authorization: Bearer YOUR_API_KEY" \
  -H "Content-Type: application/json" \
  -d '{"webhook":{"item_type":"placement","action":"create","endpoint_url":"https://your-domain.vercel.app/api/loxo/webhook"}}'
```

#### 4. Map your custom fields
Each Loxo account stores fee percentage, contract type, etc. in custom fields with account-specific slugs.

1. Sign in to the app
2. Visit `GET /api/loxo/fields` in your browser
3. Find the slugs for: contract type, fee percentage, fee basis, out-of-building date
4. Update the `SLUG_*` constants at the top of `lib/loxoMapper.ts`

#### 5. Test manually
Without waiting for a real placement, test with any existing placement ID:
```
GET /api/loxo/generate?placementId=12345
```

### New API routes

| Route | Method | Purpose |
|-------|--------|---------|
| `/api/loxo/webhook` | POST | Loxo fires this on placement created |
| `/api/loxo/generate` | GET/POST | Manual trigger by placement ID |
| `/api/loxo/fields` | GET | Discover your custom field slugs |

### Field mapping (Loxo → Invoice form)

| Invoice field | Loxo source |
|---|---|
| Recruiter 1/2/3 | `job.job_owners[0-2]` |
| Institution name | `company.name` |
| HQ address | `company.company_addresses[0]` |
| AP contact | `company.company_people` (billing/AP title) |
| Hiring officials | `job.job_contacts` |
| Candidate name | `person.full_name` |
| Previous employer | `person.person_job_profiles[0]` |
| Start date | `placement.start_date` |
| New title | `job.title` |
| Bank location | `job.location` |
| Base salary | `placement.salary` |
| Year 1 bonus | `placement.bonus` |
| Contract type | `placement.dynamic_fields[contract_type]` |
| Fee percentage | `placement.dynamic_fields[fee_percentage]` |
