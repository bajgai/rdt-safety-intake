# HANDOFF — finishing the RDT Safety Intake pilot

Forked 2026-06-17 from `bajgai/carewest-safety-intake`. The **front end is done**: the form
(`docs/index.html`) is RDT-branded with the 11 Bethany buildings, and `flow/flow-definition.json`
is generated. What remains is the **backend** (SharePoint list + live flow) plus wiring the
trigger URL into the form. All of that needs a fresh interactive `az login` (the cached token
expires under Conditional Access) and one ~30 s browser step.

```bash
az login --tenant b1519f0f-2dbf-4e21-bf34-a686ce97588a --allow-no-subscriptions
```

Key infra (same tenant + dev env as the Carewest pilot — **the two OAuth connections already
exist there and are reused**, no new connections needed):

| Thing | Value |
|---|---|
| Tenant | `b1519f0f-2dbf-4e21-bf34-a686ce97588a` |
| Dev env (HTTP-trigger flow lives here) | `c67b47bb-593f-e85f-8afb-a541c31aba17` (`PowerPagesDeveloper-052126-141619`) |
| SharePoint site | `https://aramark365-my.sharepoint.com/personal/bajgai-niranjan_aramark_ca` |
| New register | `RDT Hazard Reports` (created in Step 0) |
| Pages URL | `https://bajgai.github.io/rdt-safety-intake/` |
| Short URL | `https://bajgai.cloud/rdt` |

---

## Step 0 — Create the `RDT Hazard Reports` SharePoint list

Unlike the Carewest pilot (which reused an existing list), RDT gets its **own** register. The
flow's `Create item` writes to the column **internal names** in `CONTRACT.json → columns`.
Those defaults mirror the Carewest list; if SharePoint generates different internal names
(e.g. a different 32-char truncation), the flow will silently drop those fields — so **verify
the internal names after creating the list** and overwrite `columns` if needed.

Two ways to create it:

**A. Clone the Carewest list structure (most reliable for matching internal names).**
In the SharePoint UI: open the Carewest list → **List settings** → *Save list as template*
(include content = No) → create a new list `RDT Hazard Reports` from that template. Identical
display names ⇒ identical internal names ⇒ `CONTRACT.json → columns` is already correct.
Then edit the **Site** choice column's allowed values to the 11 Bethany buildings
(`CONTRACT.json → sites_exact`), and the **Status** choice to include
`Sent to Site Manager` / `Routing Review Required`.

**B. Provision via Microsoft Graph** (if Save-as-template is unavailable). Create the list and
each column from the display names in `CONTRACT.json → payload_fields[].target`, plus
`Bethany Manager` (Text). Then read the columns back:
```bash
SITE=$(az rest --resource https://graph.microsoft.com/ \
  --url "https://graph.microsoft.com/v1.0/sites/aramark365-my.sharepoint.com:/personal/bajgai-niranjan_aramark_ca" \
  | python3 -c "import sys,json;print(json.load(sys.stdin)['id'])")
az rest --resource https://graph.microsoft.com/ \
  --url "https://graph.microsoft.com/v1.0/sites/$SITE/lists/RDT%20Hazard%20Reports/columns?\$select=name,displayName" \
  | python3 -c "import sys,json;[print(c['displayName'],'->',c['name']) for c in json.load(sys.stdin)['value']]"
```
Map each `displayName -> name` into `CONTRACT.json → columns`.

**Then capture the list GUID and put it in the contract:**
```bash
az rest --resource https://graph.microsoft.com/ \
  --url "https://graph.microsoft.com/v1.0/sites/$SITE/lists/RDT%20Hazard%20Reports?\$select=id,name" 
# set infra.listGuid in CONTRACT.json to the returned id, then regenerate:
cd flow && python3 build_http_flow.py
```

Choice-column values that must exist on the list (from `CONTRACT.json`):
- **Site** = the 11 buildings in `sites_exact`.
- **Report Type** = `report_types_exact`.
- **Urgency** = `1 - Low`, `2 - Medium`, `3 - High`, `5 - Emergency` (the form's 4-point scale maps here).
- **Hazard Category** = `choices.hazardCategory_exact`.
- **Injury/Illness Flag** = `choices.injuryFlag_exact`.
- **Area Safe Now** = `choices.areaSafeNow_exact`.
- **Status** = `Sent to Site Manager`, `Routing Review Required`.

## Step 1 — Create the flow shell (browser, ~30 s)

The two OAuth connections (SharePoint + Office 365 Outlook) already live in the dev env from
the Carewest build — **reuse them, don't recreate.** At <https://make.powerautomate.com> →
environment picker → **PowerPagesDeveloper-052126-141619** → **+ Create → Instant cloud flow →
skip trigger → "When an HTTP request is received" → Create → Save once**. Copy the **flow ID**
from the URL (`…/flows/<FLOW_ID>/…`).

## Step 2 — PATCH the logic + get the trigger URL

```bash
cd flow
./patch_flow.sh <FLOW_ID>
```
This auto-discovers the dev-env connection ids, regenerates `flow-definition.json` with them
(and the list GUID from `CONTRACT.json`), PATCHes the flow, and prints the **trigger POST URL**.

> If the curl in Step 3 returns 200 but no row/email, the PATCHed `connectionReferences`
> didn't bind: in the maker UI open the flow → open the `Create item` and `Send email` actions
> once so they bind to the dev-env connections → Save → re-run `patch_flow.sh`.

## Step 3 — curl-test BEFORE touching the page

```bash
curl -i -X POST "<TRIGGER_URL>" -H "Content-Type: text/plain" --data '{
  "reportType":"Hazard","site":"Lion'\''s Village","reporterName":"",
  "location":"TEST - delete me","description":"curl smoke test","urgency":"High",
  "areaSafeNow":"No - site manager help needed","evidenceAvailable":"No",
  "injuryFlag":"No","hazardCategory":"Housekeeping","helpNeeded":"",
  "honeypot":"","intakeKey":"rdtsi-pilot-c4iHXZ8rqR","submissionId":"curl-test-1"}'
```
Expect `200` + `{"reportId":"RDT-…","status":"received"}`. Confirm a row in **RDT Hazard
Reports** and an email to Niranjan (Cc Henry). Spam-guard check: same body with
`"intakeKey":"wrong"` must return `{"status":"ok"}` and create **no** row. **Delete test rows after.**

## Step 4 — Wire the page + publish

```bash
cd ..
sed -i '' 's#__REPLACE_WITH_FLOW_TRIGGER_URL__#<TRIGGER_URL>#' docs/index.html
git add docs/index.html && git commit -m "wire trigger URL" && git push
```
Load <https://bajgai.github.io/rdt-safety-intake/>, submit one of each report type, confirm
row + email + the success screen's Report ID. Watch the console for CORS errors. **Delete test rows.**

## Step 5 — QR + pilot
The site-specific RDT posters (per building, three formats) are generated by the vault script
`1_Knowledge/Hazard/Microsoft_Forms/qr/rdt/gen_rdt_qr_package.py` and encode
`https://bajgai.cloud/rdt`. Decode-verify, then phone-test on cellular (off corporate wifi)
before posting.

## Redirect
`bajgai.cloud/rdt` → 302 → the Pages URL is served by nginx on the VPS (`ssh vps`), mirroring
the existing `/safety` block. Added 2026-06-17.

## Rollback
Nothing here touches the Carewest form, flows, or register. To stop the RDT pilot: turn off
(or delete) the RDT dev-env flow and take down the QR posters. Keep the dev env alive
(touch ≥ every ~90 days) and export the flow periodically.
