# RDT Safety Intake

A custom GitHub Pages safety-intake form for **RDT / Bethany Housing** housekeeping staff,
backed by a Power Automate HTTP flow that writes to a SharePoint register and emails the
report to the supervisor. Forked 2026-06-17 from the proven Carewest Safety Intake pilot
(`bajgai/carewest-safety-intake`) — same architecture, separate endpoint.

- **Live form:** https://bajgai.github.io/rdt-safety-intake/
- **Short URL (QR target):** https://bajgai.cloud/rdt → 302 → the Pages form
- **Buildings:** 11 Bethany Housing buildings (see `CONTRACT.json` → `sites_exact`)
- **Routing:** every report emails **Niranjan** (To) + **Henry Li** (Cc); the responsible
  Bethany building manager's *name* is shown in the email body (no external email).
- **Register:** its own SharePoint list `RDT Hazard Reports` (separate from the Carewest one).

## Architecture
```
QR → bajgai.cloud/rdt → GitHub Pages form (this repo's docs/)
   → on submit: fetch() POST, Content-Type:text/plain (no CORS preflight), body = JSON
   → Power Automate "When an HTTP request is received" flow  [DEV env c67b47bb…, premium HTTP trigger]
        • parse JSON · generate RDT-… Report ID · honeypot + shared-key spam guard
        • Switch on building → site code + Bethany manager name (all → Niranjan, Cc Henry)
        • Create item in "RDT Hazard Reports"
        • Send email (type-aware body, urgency-first subject, Importance High for High/Emergency)
        • Response 200 {reportId} + Access-Control-Allow-Origin:*
   → page shows success screen with the returned Report ID
```

## Single source of truth
`CONTRACT.json` — buildings, routing, choice-column strings, the SharePoint column map
(`columns`), and the payload contract. The form (`docs/index.html`) and the flow
(`flow/build_http_flow.py`) both conform to it. Change a building or a column name there,
regenerate the flow, and re-deploy.

## Repo layout
| Path | What |
|---|---|
| `docs/index.html` | The form (GitHub Pages serves `/docs`). Holds `TRIGGER_URL` + `INTAKE_KEY`. |
| `docs/assets/` | Aramark FM logo. |
| `flow/build_http_flow.py` | Generates `flow-definition.json` from `CONTRACT.json`. |
| `flow/flow-definition.json` | Generated PATCH body for the Power Automate API. |
| `flow/patch_flow.sh` | Discovers dev-env connections, regenerates + PATCHes the flow, prints the trigger URL. |
| `qr/` | Carewest single-QR helper, retained for reference. Site-specific RDT posters are generated from the vault — see `HANDOFF.md`. |
| `CONTRACT.json` | Single source of truth. |
| `HANDOFF.md` | Step-by-step deploy / re-deploy runbook. |

## Status
- ✅ Front end (form, branding, 11 buildings) + flow definition built 2026-06-17.
- ⏳ Backend (SharePoint list + live flow + trigger URL) — pending; needs an interactive
  `az login` and a one-time flow-shell creation. See `HANDOFF.md`.

## Security (pilot)
The `TRIGGER_URL` sits in public JS; protection is a honeypot + a weak shared key
(`INTAKE_KEY`, in the JSON body so the POST stays a CORS simple request). Not a real
secret. Runs on a free Developer-plan environment = pilot / non-production.
