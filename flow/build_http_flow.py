#!/usr/bin/env python3
"""
Build the Power Automate "When an HTTP request is received" flow definition for the
RDT (Bethany Housing) Safety Intake pilot. Forked from the Carewest pilot 2026-06-17.

Differences from Carewest:
  * 11 Bethany buildings (CONTRACT.json sites_exact) drive the routing Switch.
  * Every report routes To Niranjan (varSiteManagerEmail) + Cc Henry Li (constant).
  * The responsible Bethany building manager's NAME (varBethanyManager) is shown in the
    email body and written to the 'Bethany Manager' text column. No external email is sent.
  * Writes to the separate 'RDT Hazard Reports' SharePoint list (its own GUID).
  * Report IDs use the 'RDT-' prefix.
  * SharePoint column internal names come from CONTRACT['columns'] (so a list whose
    internal names differ -- e.g. a different truncation -- only needs a contract edit).

Output: flow-definition.json  (a PATCH/PUT body for the Power Automate management API).

Connection names are placeholders until filled (these reuse the SAME two dev-env OAuth
connections the Carewest flow uses):
    __SHAREPOINT_CONN__   -> shared_sharepointonline connection "name" (unique id)
    __OFFICE365_CONN__    -> shared_office365 connection "name" (unique id)
Fill them with:  python3 build_http_flow.py --sp <id> --o365 <id>

Usage:
    python3 build_http_flow.py [--sp <sharepoint_conn_id>] [--o365 <office365_conn_id>]
"""
import json, sys, os, argparse, re

HERE = os.path.dirname(os.path.abspath(__file__))
CONTRACT = json.load(open(os.path.join(HERE, "..", "CONTRACT.json")))

INFRA = CONTRACT["infra"]
ROUTING = CONTRACT["site_routing"]
CONST = CONTRACT["constants"]
COL = CONTRACT["columns"]
SP_SITE = INFRA["sharepointSiteUrl"]
LIST_GUID = INFRA["listGuid"]
INTAKE_KEY = "rdtsi-pilot-c4iHXZ8rqR"   # MUST equal INTAKE_KEY in ../docs/index.html
HENRY = CONST["generalManagerEmail"]    # Cc on every RDT report

DISPLAY_NAME = "RDT Safety Intake - Web Intake (HTTP)"

# ---- expression shorthands -------------------------------------------------
P  = "outputs('Compose_payload')"
RT = "outputs('Compose_reportType')"
ST = "outputs('Compose_site')"

def f(name):           # coalesced payload string field
    return f"coalesce({P}?['{name}'],'')"

def auth():
    return "@parameters('$authentication')"

def short_name(site):  # PascalCase token used in action names
    return re.sub(r"[^A-Za-z0-9]", "", site)

# ---- email body (one big @concat expression) -------------------------------
def trow(label, value_expr):
    """A table row that disappears entirely when its value is blank."""
    html_open = ('<tr><td style="padding:3px 14px 3px 0;color:#54565A;font-weight:600;'
                 'vertical-align:top;white-space:nowrap">' + label + '</td>'
                 '<td style="padding:3px 0;color:#1c1c1e">')
    return (f"if(empty(trim({value_expr})),'',"
            f"concat('{html_open}',{value_expr},'</td></tr>'))")

def email_body_expr():
    urgency = f("urgency")
    urg_color = (f"if(equals({urgency},'Emergency'),'#D8002A',"
                 f"if(equals({urgency},'High'),'#C75300',"
                 f"if(equals({urgency},'Medium'),'#B26A00','#3f7a3f')))")
    # safety / injury line: always for Incident; for injury-flagged Hazard
    safety = (f"if(equals({RT},'Incident'),"
              "'<p style=\"margin:0 0 14px;padding:11px 14px;background:#FCEEF1;border-left:4px solid #D8002A;color:#7a0a22\">"
              "<strong>Incident report.</strong> Serious incidents and any injury or illness must also be filed in the "
              "official Aramark injury/illness + WCB process. This form does not replace it.</p>',"
              f"if(or(equals({f('injuryFlag')},'Yes - tell supervisor now'),equals({f('injuryFlag')},'Not sure')),"
              "'<p style=\"margin:0 0 14px;padding:11px 14px;background:#FCEEF1;border-left:4px solid #D8002A;color:#7a0a22\">"
              "<strong>Possible injury or illness reported.</strong> Please follow the official Aramark injury/illness "
              "reporting process in parallel. Do not collect medical details in this channel.</p>',''))")

    # plain-English lead line (good inbox preview)
    lead = (f"concat('<p style=\"margin:0 0 14px;font-size:15px\"><strong>',{RT},"
            f"'</strong> at ',{ST},"
            f"if(empty(trim({f('location')})),'',concat(' &mdash; ',{f('location')})),"
            f"if(empty(trim({urgency})),'',concat(' &mdash; ',{urgency},' urgency')),"
            f"if(equals({f('areaSafeNow')},'No - site manager help needed'),' &mdash; <span style=\"color:#D8002A;font-weight:700\">AREA NOT SAFE</span>',''),"
            "'.</p>')")

    glance_rows = ",".join([
        trow("Report ID", "variables('varReportId')"),
        trow("Report type", RT),
        trow("Building", ST),
        trow("Bethany manager", "variables('varBethanyManager')"),
        trow("Site code", "variables('varSiteCode')"),
        ("if(empty(trim(" + urgency + ")),'',concat('<tr><td style=\"padding:3px 14px 3px 0;color:#54565A;font-weight:600\">Urgency</td>"
         "<td style=\"padding:3px 0\"><span style=\"display:inline-block;padding:1px 9px;border-radius:10px;color:#fff;font-weight:700;font-size:12px;background:'," + urg_color + ",'\">'," + urgency + ",'</span></td></tr>'))"),
        trow("Area safe now", f("areaSafeNow")),
        trow("Injury / illness", f("injuryFlag")),
        trow("Reporter", "if(empty(trim(" + f("reporterName") + ")),'(anonymous)'," + f("reporterName") + ")"),
        trow("Submitted (UTC)", "formatDateTime(utcNow(),'yyyy-MM-dd HH:mm')"),
    ])

    type_rows = ",".join([
        trow("Hazard category", f("hazardCategory")),
        trow("Incident date/time", f("incidentDateTime")),
        trow("Incident type", f("incidentType")),
        trow("Body part injured", "trim(concat(" + f("bodyPart") + ",' '," + f("side") + "))"),
        trow("Witness present", f("witnessPresent")),
        trow("Witness name", f("witnessName")),
        trow("Witness contact", f("witnessContact")),
        trow("Product / chemical", f("productName")),
        trow("Issue type", f("issueType")),
        trow("Concern type", f("concernType")),
        ("if(equals(" + RT + ",'Cleaning Quality Concern'),concat('<tr><td style=\"padding:3px 14px 3px 0;color:#54565A;font-weight:600\">Repeat issue</td>"
         "<td style=\"padding:3px 0\">',if(equals(" + f("repeatIssue") + ",'Yes'),'Yes &mdash; keeps happening','No &mdash; first time'),'</td></tr>'),'')"),
        trow("Evidence available", f("evidenceAvailable")),
    ])

    desc = ("if(empty(trim(" + f("description") + ")),'',concat('<p style=\"margin:16px 0 4px;color:#54565A;font-weight:600\">Description</p>"
            "<blockquote style=\"margin:0;padding:10px 14px;background:#F4F7FA;border-left:3px solid #01426A;color:#1c1c1e;white-space:pre-wrap\">',"
            + f("description") + ",'</blockquote>'))")

    helpx = ("if(empty(trim(" + f("helpNeeded") + ")),'',concat('<p style=\"margin:14px 0 4px;color:#54565A;font-weight:600\">Anything else / help needed</p>"
             "<p style=\"margin:0;white-space:pre-wrap\">'," + f("helpNeeded") + ",'</p>'))")

    feedback_sugg = ("if(empty(trim(" + f("feedbackSuggestion") + ")),'',concat('<p style=\"margin:14px 0 4px;color:#54565A;font-weight:600\">Suggestion</p>"
                     "<p style=\"margin:0;white-space:pre-wrap\">'," + f("feedbackSuggestion") + ",'</p>'))")

    link = ("concat('<p style=\"margin:18px 0 6px\"><a href=\"',outputs('Create_list_item')?['body/{Link}'],"
            "'\" style=\"display:inline-block;background:#01426A;color:#ffffff;text-decoration:none;font-weight:700;"
            "padding:10px 18px;border-radius:6px\">Open report ',variables('varReportId'),'</a></p>"
            "<p style=\"margin:0;color:#54565A;font-size:12px\">Can&#39;t open the link? Just reply to this email. "
            "The RDT Safety Intake list is the source of truth; this email is the routing channel.</p>')")

    glance_table = ("concat('<table cellpadding=\"0\" cellspacing=\"0\" style=\"border-collapse:collapse;font-size:14px;margin:0 0 10px\">',"
                    + glance_rows + ",'</table>')")
    type_table = ("concat('<table cellpadding=\"0\" cellspacing=\"0\" style=\"border-collapse:collapse;font-size:14px;margin:0 0 4px\">',"
                  + type_rows + ",'</table>')")

    # Logic Apps caps a SINGLE expression at 8192 chars; split the body across two Compose actions.
    p1 = ("@concat("
          "'<div style=\"font-family:Segoe UI,Arial,sans-serif;color:#1c1c1e;max-width:640px\">',"
          + safety + "," + lead + "," + glance_table + ")")
    p2 = ("@concat("
          + type_table + "," + desc + "," + helpx + "," + feedback_sugg + "," + link + ",'</div>')")
    joined = "@concat(outputs('Compose_email_p1'),outputs('Compose_email_p2'))"
    return {"Compose_email_p1": p1, "Compose_email_p2": p2, "_body": joined}

# ---- subject / cc / importance --------------------------------------------
def subject_expr():
    label = ("if(equals(" + RT + ",'Hazard'),'New Hazard Report',"
             "if(equals(" + RT + ",'Incident'),'New Incident Report',"
             "if(equals(" + RT + ",'Maintenance'),'New Maintenance Report',"
             "if(equals(" + RT + ",'Feedback'),'New Feedback',"
             "if(equals(" + RT + ",'Chemical/Product Issue'),'New Chemical/Product Issue',"
             "if(equals(" + RT + ",'Cleaning Quality Concern'),'New Cleaning Quality Concern','New Report'))))))")
    urgent = "if(or(equals(" + f("urgency") + ",'High'),equals(" + f("urgency") + ",'Emergency')),'[URGENT] ','')"
    routing = "if(empty(variables('varSiteManagerEmail')),'Routing Review Required - ','')"
    # subject: "[URGENT] New X - RDT: <Building> - <ReportId>"
    return ("@{concat(" + routing + "," + urgent + "," + label + ",' - RDT: '," + ST + ",' - ',variables('varReportId'))}")

def cc_expr():
    # RDT: Cc Henry Li on every report, regardless of type.
    return "@{'" + HENRY + "'}"

def importance_expr():
    return ("@{if(or(equals(" + f("urgency") + ",'High'),equals(" + f("urgency") + ",'Emergency'),equals(" + RT + ",'Incident')),'High','Normal')}")

# ---- urgency mapping (form 4-point -> SharePoint 1-5 choice) ----------------
def urgency_value_expr():
    u = f("urgency")
    return ("@if(equals(" + u + ",'Low'),'1 - Low',"
            "if(equals(" + u + ",'Medium'),'2 - Medium',"
            "if(equals(" + u + ",'High'),'3 - High',"
            "if(equals(" + u + ",'Emergency'),'5 - Emergency',null))))")

# ---- Switch cases ----------------------------------------------------------
def switch_cases():
    cases = {}
    for site, r in ROUTING.items():
        s = short_name(site)
        cases["Case_"+s] = {
            "case": site,
            "actions": {
                "Set_email_"+s:   {"type":"SetVariable","inputs":{"name":"varSiteManagerEmail","value":r["manager"]},"runAfter":{}},
                "Set_code_"+s:    {"type":"SetVariable","inputs":{"name":"varSiteCode","value":r["code"]},"runAfter":{"Set_email_"+s:["Succeeded"]}},
                "Set_bethany_"+s: {"type":"SetVariable","inputs":{"name":"varBethanyManager","value":r.get("bethanyManager","")},"runAfter":{"Set_code_"+s:["Succeeded"]}},
            }
        }
    return cases

# ---- Create item parameters ------------------------------------------------
def col(key):
    return "item/" + COL[key]

def create_item_params():
    return {
        "dataset": SP_SITE,
        "table": LIST_GUID,
        col("title"): "@{variables('varReportId')}",
        col("reportType")+"/Value": "@if(empty("+RT+"),null,"+RT+")",
        col("site")+"/Value": "@if(empty("+ST+"),null,"+ST+")",
        col("siteCode"): "@variables('varSiteCode')",
        col("siteManagerEmail"): "@variables('varSiteManagerEmail')",
        col("bethanyManager"): "@variables('varBethanyManager')",
        col("status")+"/Value": "@if(equals(variables('varSiteManagerEmail'),''),'Routing Review Required','Sent to Site Manager')",
        col("reporterName"): "@"+f("reporterName"),
        col("location"): "@"+f("location"),
        col("description"): "@"+f("description"),
        col("helpNeeded"): "@if(equals("+RT+",'Feedback'),"+f("feedbackSuggestion")+","+f("helpNeeded")+")",
        col("evidenceProvided"): "@equals("+P+"?['evidenceAvailable'],'Yes')",
        col("urgency")+"/Value": urgency_value_expr(),
        col("areaSafeNow")+"/Value": "@if(empty("+f("areaSafeNow")+"),null,"+P+"?['areaSafeNow'])",
        col("injuryFlag")+"/Value": "@if(empty("+f("injuryFlag")+"),null,"+P+"?['injuryFlag'])",
        col("hazardCategory")+"/Value": "@if(equals("+RT+",'Hazard'),if(empty("+f("hazardCategory")+"),null,"+P+"?['hazardCategory']),null)",
        # noon-anchor the DateTime column so an offset-less local datetime can't roll to the adjacent date.
        col("incidentDate"): "@if(empty("+f("incidentDateTime")+"),null,concat(first(split("+P+"?['incidentDateTime'],'T')),'T12:00:00'))",
        col("incidentTime"): "@if(empty("+f("incidentDateTime")+"),'',last(split("+P+"?['incidentDateTime'],'T')))",
        col("incidentType"): "@"+f("incidentType"),
        col("bodyPart"): "@"+f("bodyPart"),
        col("bodySide"): "@"+f("side"),
        col("witnessPresent"): "@"+f("witnessPresent"),
        col("witnessName"): "@"+f("witnessName"),
        col("witnessContact"): "@"+f("witnessContact"),
        col("productName"): "@"+f("productName"),
        col("issueType"): "@"+f("issueType"),
        col("concernType"): "@"+f("concernType"),
        col("repeatIssue"): "@equals("+P+"?['repeatIssue'],'Yes')",
        col("maintenanceUrgency"): "@if(equals("+RT+",'Maintenance'),"+f("urgency")+",'')",
        col("formResponseId"): "@if(empty("+f("submissionId")+"),'"+CONST["sourceMarker"]+"',concat('web-',"+P+"?['submissionId']))",
        col("submittedDateTime"): "@utcNow()",
        col("generalManagerEmail"): CONST["generalManagerEmail"],
        col("operationsVisibility"): CONST["operationsVisibilityEmail"],
    }

# ---- assemble definition ---------------------------------------------------
def build():
    _EMAIL = email_body_expr()
    real_actions = {
        "Compose_site": {"type":"Compose","inputs":"@trim(string(coalesce("+P+"?['site'],'')))","runAfter":{}},
        "Compose_reportType": {"type":"Compose","inputs":"@trim(string(coalesce("+P+"?['reportType'],'')))","runAfter":{"Compose_site":["Succeeded"]}},
        "Switch_on_Site": {
            "type":"Switch","expression":"@"+ST,
            "cases": switch_cases(),
            "default": {"actions": {}},
            "runAfter":{"Compose_reportType":["Succeeded"]}
        },
        "Create_list_item": {
            "type":"OpenApiConnection",
            "inputs":{
                "host":{"apiId":"/providers/Microsoft.PowerApps/apis/shared_sharepointonline","connectionName":"shared_sharepointonline","operationId":"PostItem"},
                "parameters": create_item_params(),
                "authentication": auth()
            },
            "runAfter":{"Switch_on_Site":["Succeeded"]}
        },
        "Compose_email_p1": {"type":"Compose","inputs":_EMAIL["Compose_email_p1"],"runAfter":{"Create_list_item":["Succeeded"]}},
        "Compose_email_p2": {"type":"Compose","inputs":_EMAIL["Compose_email_p2"],"runAfter":{"Compose_email_p1":["Succeeded"]}},
        "Compose_email_body": {"type":"Compose","inputs":_EMAIL["_body"],"runAfter":{"Compose_email_p2":["Succeeded"]}},
        "Send_email_to_manager": {
            "type":"OpenApiConnection",
            "inputs":{
                "host":{"apiId":"/providers/Microsoft.PowerApps/apis/shared_office365","connectionName":"shared_office365","operationId":"SendEmailV2"},
                "parameters":{
                    "emailMessage/To":"@{if(empty(variables('varSiteManagerEmail')),variables('varFallbackEmail'),variables('varSiteManagerEmail'))}",
                    "emailMessage/Cc":cc_expr(),
                    "emailMessage/Subject":subject_expr(),
                    "emailMessage/Body":"@outputs('Compose_email_body')",
                    "emailMessage/Importance":importance_expr()
                },
                "authentication": auth()
            },
            "runAfter":{"Compose_email_body":["Succeeded"]}
        },
        "Response_success": {
            "type":"Response","kind":"Http",
            "inputs":{
                "statusCode":200,
                "headers":{"Content-Type":"application/json","Access-Control-Allow-Origin":"*"},
                "body":{"reportId":"@variables('varReportId')","status":"received"}
            },
            "runAfter":{"Send_email_to_manager":["Succeeded","Failed"]}
        },
        "Send_email_failure": {
            "type":"OpenApiConnection",
            "inputs":{
                "host":{"apiId":"/providers/Microsoft.PowerApps/apis/shared_office365","connectionName":"shared_office365","operationId":"SendEmailV2"},
                "parameters":{
                    "emailMessage/To": CONST["operationsVisibilityEmail"],
                    "emailMessage/Subject":"@{concat('[ACTION] RDT safety intake write FAILED - ',"+ST+",' - ',variables('varReportId'))}",
                    "emailMessage/Body":"@{concat('<p>An RDT web safety-intake submission could not be written to the register. Raw payload below.</p><pre>',string("+P+"),'</pre>')}",
                    "emailMessage/Importance":"High"
                },
                "authentication": auth()
            },
            "runAfter":{"Create_list_item":["Failed","TimedOut"]}
        },
        "Response_pending": {
            "type":"Response","kind":"Http",
            "inputs":{
                "statusCode":200,
                "headers":{"Content-Type":"application/json","Access-Control-Allow-Origin":"*"},
                "body":{"reportId":"@variables('varReportId')","status":"pending"}
            },
            "runAfter":{"Send_email_failure":["Succeeded","Failed","TimedOut"]}
        }
    }

    actions = {
        "Init_varReportId": {"type":"InitializeVariable","inputs":{"variables":[{"name":"varReportId","type":"String",
            "value":"@concat('RDT-', formatDateTime(utcNow(), 'yyyyMMdd-HHmm'), '-', take(replace(guid(), '-', ''), 4))"}]},"runAfter":{}},
        "Init_varSiteManagerEmail": {"type":"InitializeVariable","inputs":{"variables":[{"name":"varSiteManagerEmail","type":"String","value":""}]},"runAfter":{"Init_varReportId":["Succeeded"]}},
        "Init_varSiteCode": {"type":"InitializeVariable","inputs":{"variables":[{"name":"varSiteCode","type":"String","value":""}]},"runAfter":{"Init_varSiteManagerEmail":["Succeeded"]}},
        "Init_varBethanyManager": {"type":"InitializeVariable","inputs":{"variables":[{"name":"varBethanyManager","type":"String","value":""}]},"runAfter":{"Init_varSiteCode":["Succeeded"]}},
        "Init_varFallbackEmail": {"type":"InitializeVariable","inputs":{"variables":[{"name":"varFallbackEmail","type":"String","value":CONST["fallbackEmail"]}]},"runAfter":{"Init_varBethanyManager":["Succeeded"]}},
        "Compose_payload": {"type":"Compose","inputs":"@json(triggerBody())","runAfter":{"Init_varFallbackEmail":["Succeeded"]}},
        "Condition_spam_guard": {
            "type":"If",
            "expression":{"and":[
                {"equals":["@empty(trim(coalesce("+P+"?['honeypot'],'')))", True]},
                {"equals":["@trim(coalesce("+P+"?['intakeKey'],''))", INTAKE_KEY]}
            ]},
            "actions": real_actions,
            "else":{"actions":{
                "Response_spam":{
                    "type":"Response","kind":"Http",
                    "inputs":{"statusCode":200,"headers":{"Content-Type":"application/json","Access-Control-Allow-Origin":"*"},
                              "body":{"status":"ok"}},
                    "runAfter":{}
                }
            }},
            "runAfter":{"Compose_payload":["Succeeded"]}
        }
    }

    definition = {
        "$schema":"https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#",
        "contentVersion":"1.0.0.0",
        "parameters":{
            "$authentication":{"defaultValue":{},"type":"SecureObject"},
            "$connections":{"defaultValue":{},"type":"Object"}
        },
        "triggers":{
            "manual":{
                "type":"Request","kind":"Http",
                # EMPTY schema: the page POSTs Content-Type:text/plain (dodges CORS preflight), so
                # triggerBody() is a STRING. A {type:object} schema would 400; Compose_payload = json(...) parses it.
                "inputs":{"schema":{}}
            }
        },
        "actions": actions,
        "outputs":{}
    }

    connection_refs = {
        "shared_sharepointonline":{
            "apiName":"sharepointonline","displayName":"SharePoint",
            "connectionName":"__SHAREPOINT_CONN__",
            "id":"/providers/Microsoft.PowerApps/apis/shared_sharepointonline",
            "source":"Embedded","tier":"Standard"
        },
        "shared_office365":{
            "apiName":"office365","displayName":"Office 365 Outlook","brandColor":"#0078D4",
            "connectionName":"__OFFICE365_CONN__",
            "id":"/providers/Microsoft.PowerApps/apis/shared_office365",
            "source":"Embedded","tier":"Standard"
        }
    }

    return {"properties":{"displayName":DISPLAY_NAME,"definition":definition,"connectionReferences":connection_refs}}

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sp", help="shared_sharepointonline connection id")
    ap.add_argument("--o365", help="shared_office365 connection id")
    ap.add_argument("-o","--out", default=os.path.join(HERE,"flow-definition.json"))
    args = ap.parse_args()

    body = build()
    s = json.dumps(body, indent=2)
    if args.sp:   s = s.replace("__SHAREPOINT_CONN__", args.sp)
    if args.o365: s = s.replace("__OFFICE365_CONN__", args.o365)
    with open(args.out,"w") as fh:
        fh.write(s)
    json.loads(s)  # validate it parses
    print("wrote", args.out, "(", len(s), "bytes )")
    if "__RDT_LIST_GUID__" in s:
        print("NOTE: list GUID placeholder still present -- set infra.listGuid in CONTRACT.json after creating the RDT list.")
    if "__SHAREPOINT_CONN__" in s or "__OFFICE365_CONN__" in s:
        print("NOTE: connection placeholders still present -- fill with --sp/--o365 before PATCH.")

if __name__ == "__main__":
    main()
