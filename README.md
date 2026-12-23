# feastowebsiteleads

Website leads, delivered automatically to a Google Sheet.


A free, serverless webhook (Google Apps Script) that appends every incoming lead to a Google Sheet.

## Setup (about 5 minutes)

1. Create or open a Google Sheet, then go to **Extensions → Apps Script**.
2. Delete the sample code and paste in everything from `Code.gs`.
3. Change `CONFIG.SECRET` to a long random string, for example from https://www.uuidgenerator.net.
   Optional settings:
   - `DEDUPE_FIELD: 'email'` skips leads whose email is already in the sheet.
   - `NOTIFY_EMAIL: 'you@domain.com'` sends you an email for each new lead.
4. Save. Choose **`setup`** in the function dropdown, click **Run** and approve the permissions.
   This creates **Leads** (every lead), **Settings** (source, sub-source and salespeople), and one tab per salesperson (**Gillian** and **Sherilyn**).
   (If Google shows "unverified app", click Advanced → Go to project. It's your own script.)
5. Optional: run **`testWebhook`**. A test row should appear in the `Leads` tab.
6. Click **Deploy → New deployment → ⚙ → Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).

Your webhook URL is:

```
https://script.google.com/macros/s/XXXX/exec?token=YOUR_SECRET
```

Open it in a browser. If you see `{"ok":true,...}`, it's live.

> **After editing the code:** click Deploy → Manage deployments → ✏ → Version: *New version* → Deploy.
> This keeps the same URL. Choosing "New deployment" instead creates a new URL.

## Sheet columns

Running `setup` on an empty sheet creates this header row:

| source | sub-source | received at | client name | phone | email | event type | event date | event venue | guests | budget | additional message | assigned to |
|---|---|---|---|---|---|---|---|---|---|---|---|---|

- **source** and **sub-source** come from the **Settings** tab (see below). Out of the box, source is `Feasto` and sub-source is the form's name.
- **received at** is filled in by the script with the time the lead arrived.
- **assigned to** is the salesperson the lead was given to (see [Salespeople](#salespeople-and-round-robin)).
- **The other columns** are filled from the lead's fields.

### Field names your forms can send

Send each field with its column name, or with one of the other common names below. Capitals, spaces, `-` and `_` are ignored, so `Guest Count`, `guest_count` and `guestCount` are all the same.

| Column | Also accepted |
|---|---|
| client name | name, full name, client, customer name, your name |
| phone | phone number, mobile, mobile number, contact number, tel, telephone, cell |
| email | email address, e-mail |
| event type | type of event, occasion, event |
| event date | date, date of event |
| event venue | venue, location, event location, venue name, address |
| guests | guest count, number of guests, no of guests, pax, headcount, attendees |
| budget | estimated budget, budget range, price range |
| additional message | message, comments, notes, additional info, details, inquiry |

The full list is `CONFIG.ALIASES` in `Code.gs`, which you can add to.
A field that matches no column (for example `page_url`) still gets saved, in a new column at the far right.
A field the lead doesn't send is left blank.

### Sub-source

| Form | sub-source value |
|---|---|
| General inquiry form | `website-general inquiry` |
| InstaQuote form | `website-instaquote` |

Each form sets its sub-source in one of two ways:

1. **In the lead data** (best for your own website forms): include a field named `sub-source`, for example `{"client name":"Jane","email":"jane@x.com","sub-source":"website-instaquote"}`.
2. **In the webhook URL** (best for Wix, Zapier or anything where you can't add a field): give each form its own URL.
   ```
   .../exec?token=YOUR_SECRET&sub_source=website-general%20inquiry
   .../exec?token=YOUR_SECRET&sub_source=website-instaquote
   ```
   (`%20` is how a URL writes a space.)

A lead with no sub-source is still saved, with that cell left blank.

### Settings tab

`setup` creates a **Settings** tab where you control what goes in the source and sub-source columns, without touching the code:

| form sends | source | sub-source |
|---|---|---|
| (default) | Feasto | |
| website-general inquiry | Feasto | website-general inquiry |
| website-instaquote | Feasto | website-instaquote |

- **form sends** is the `sub_source` in that form's webhook URL (or the `sub-source` field it sends). It's how the script recognises the form. Capitals, spaces and `-` don't matter.
- **source** and **sub-source** are what get written to the Leads tab for that form. Edit them any time. For example, change `website-instaquote` to `Website - InstaQuote` in the sub-source column, and your Wix URL stays the same.
- **Leave sub-source blank** to save what the form sends, unchanged. **Leave source blank** to use the (default) row's source.
- **The (default) row** is used for leads that match no row, or that send no sub-source.
- **To add a form**, add a row, then use its **form sends** value as `sub_source` in the new form's webhook URL.
- **Changes apply to the next lead.** You don't need to redeploy.

If a lead sends its own `source`, that wins over the Settings tab.
`setup` only creates the Settings tab if it doesn't exist, so running it again never undoes your edits.

### Salespeople and round robin

New leads are shared out between the salespeople in turn: Gillian, Sherilyn, Gillian, Sherilyn, and so on.

- **Leads** keeps every lead, with the salesperson's name in **assigned to**.
- **Each salesperson has their own tab**, named after them, with a copy of just their leads. `setup` creates these with the same headers and header style as the Leads tab.
- **The list is in the Settings tab**, in columns G and H:

  | salesperson | active |
  |---|---|
  | Gillian | ☑ |
  | Sherilyn | ☑ |

- **Pause someone** (for example on leave) by unticking **active**. Their turns go to the others until you tick it again.
- **Add someone** by adding their name with **active** ticked. Their tab is created with their first lead, or run `setup` to create it right away.
- **Duplicate leads** that are skipped don't take anyone's turn.
- **Renaming someone** in the list starts a new tab under the new name; their old tab is left as it is.
- If nobody is ticked, leads still go to the Leads tab, with **assigned to** left blank.

The rotation is remembered between leads, in the script's own storage (Apps Script → Project Settings → Script Properties, `lastAssignedSalesperson`).
Deleting that property starts the rotation again from the top of the list.

#### Sharing out leads that arrived before round robin

Leads already in the Leads tab with **assigned to** blank aren't shared out automatically. To share them out, run **`assignExistingLeads`** once from the Apps Script editor (choose it in the function dropdown, then **▶ Run**). It:

- gives each unassigned lead the next salesperson in turn, carrying on the rotation,
- fills in **assigned to** on the Leads tab, and
- copies each lead to that salesperson's tab, keeping its original **received at** time.

The **Execution log** says how many leads went to each person. Leads that already have someone assigned are skipped, so running it again is safe.

## What it accepts

- **JSON**: `{"client name":"Jane","email":"jane@x.com","phone":"+1555..."}`
- **JSON array** (several leads at once): `[{...},{...}]`
- **Form-encoded**: a standard HTML form POST
- **Nested objects** are flattened: `{"utm":{"source":"google"}}` becomes the column `utm.source`
- **Field lists** such as `[{"name":"email","value":"..."}]` (Facebook, Wix and similar) are expanded into columns

Any field the sheet doesn't have yet is added as a new column automatically.
Each row gets a `received at` timestamp.

## Test from a terminal

```bash
curl -L -X POST "https://script.google.com/macros/s/XXXX/exec?token=YOUR_SECRET" \
  -H "Content-Type: application/json" \
  -d '{"client name":"Jane Doe","phone":"+15551234567","email":"jane@example.com","event type":"Wedding","event date":"2027-06-12","event venue":"Grand Ballroom","guests":150,"budget":"$10,000","additional message":"Looking for a quote","sub-source":"website-instaquote"}'
```

(`-L` is required because Google answers a POST with a redirect. Most webhook tools follow it automatically.)

## Connecting lead sources

| Source | How |
|---|---|
| **Your website form** | See the snippet below |
| **Wix** | Automations → Trigger: *Form submitted* → Action: *Send HTTP request* → POST JSON to the URL |
| **Shopify / CRM / Typeform / Jotform / Calendly** | Their "Webhooks" setting → paste the URL |
| **Zapier / Make / n8n** | "Webhooks → POST" action pointing at the URL |
| **Facebook / Meta Lead Ads** | Meta's webhooks send only a lead ID, so route them through Zapier/Make (Facebook Lead Ads → Webhook POST), or use Meta's native Google Sheets integration |

### Website form snippet

Use one copy per form and set `SUB_SOURCE` to that form's value.

```html
<form id="lead-form">
  <input name="client name" placeholder="Name" required>
  <input name="phone" type="tel" placeholder="Phone">
  <input name="email" type="email" placeholder="Email" required>
  <input name="event type" placeholder="Event type (e.g. Wedding, Corporate)">
  <input name="event date" type="date">
  <input name="event venue" placeholder="Event venue">
  <input name="guests" type="number" min="1" placeholder="Number of guests">
  <input name="budget" placeholder="Budget">
  <textarea name="additional message" placeholder="Additional message"></textarea>
  <button type="submit">Send</button>
</form>
<script>
  const WEBHOOK = "https://script.google.com/macros/s/XXXX/exec?token=YOUR_SECRET";
  const SUB_SOURCE = "website-general inquiry"; // or "website-instaquote" on the InstaQuote form
  document.getElementById("lead-form").addEventListener("submit", async (e) => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(e.target));
    data["sub-source"] = SUB_SOURCE;
    data.page_url = location.href;
    // text/plain avoids a CORS preflight, which Apps Script doesn't support
    await fetch(WEBHOOK, { method: "POST", mode: "no-cors",
      headers: { "Content-Type": "text/plain" }, body: JSON.stringify(data) });
    e.target.reset();
    alert("Thanks! We'll be in touch.");
  });
</script>
```

> Note: a token placed in front-end code is visible to anyone who views the page source. It's fine for a basic
> contact form, but for high-value use, send leads through your backend or Zapier so the token stays hidden.

## Security notes

- Requests without the correct `?token=` are rejected.
- Cell values that start with `= + - @` are stored as plain text, so a spammer can't inject spreadsheet formulas.
- Concurrent submissions are queued with a lock, so rows never overwrite each other.

## Testing locally

`test/mock-test.js` runs `Code.gs` against a mocked Google Sheet (no Google account needed):

```bash
node test/mock-test.js
```
