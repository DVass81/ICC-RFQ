import json
import math
import os
import re
import smtplib
import subprocess
import tempfile
from csv import DictReader
from datetime import datetime
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path
from urllib.parse import quote

import msal
from openpyxl import load_workbook
import requests
import streamlit as st


st.set_page_config(page_title="RFQ Builder", page_icon="RFQ", layout="wide")

APP_DIR = Path(__file__).parent
DATA_DIR = APP_DIR / "data"
SUPPLIERS_PATH = DATA_DIR / "suppliers.json"
RFQ_HISTORY_PATH = DATA_DIR / "rfq_history.json"
ERP_LOOKUP_PATH = DATA_DIR / "erp_lookup.json"
GRAPH_SCOPES = ["Mail.Read", "offline_access", "openid", "profile"]


def load_json_list(path: Path) -> list[dict]:
    if not path.exists():
        return []
    with path.open("r", encoding="utf-8") as file:
        data = json.load(file)
    if isinstance(data, list):
        return data
    return []


def save_json_list(path: Path, records: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as file:
        json.dump(records, file, indent=2)


def load_suppliers() -> list[dict]:
    return load_json_list(SUPPLIERS_PATH)


def save_suppliers(suppliers: list[dict]) -> None:
    save_json_list(SUPPLIERS_PATH, suppliers)


def load_rfq_history() -> list[dict]:
    return load_json_list(RFQ_HISTORY_PATH)


def save_rfq_history(history: list[dict]) -> None:
    save_json_list(RFQ_HISTORY_PATH, history)


def load_erp_lookup() -> list[dict]:
    return load_json_list(ERP_LOOKUP_PATH)


def save_erp_lookup(records: list[dict]) -> None:
    save_json_list(ERP_LOOKUP_PATH, records)


def sanitize_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    return str(value).strip()


def can_use_outlook_desktop() -> bool:
    return os.name == "nt"


def can_use_excel_desktop() -> bool:
    return os.name == "nt"


def get_secret_value(name: str, default: str = "") -> str:
    value = os.environ.get(name)
    if value:
        return value
    try:
        secret_value = st.secrets[name]
    except Exception:  # noqa: BLE001
        return default
    return sanitize_text(secret_value) or default


def get_graph_config() -> dict:
    tenant_id = get_secret_value("MS_TENANT_ID")
    client_id = get_secret_value("MS_CLIENT_ID")
    client_secret = get_secret_value("MS_CLIENT_SECRET")
    redirect_uri = get_secret_value("MS_REDIRECT_URI")
    return {
        "tenant_id": tenant_id,
        "client_id": client_id,
        "client_secret": client_secret,
        "redirect_uri": redirect_uri,
        "authority": f"https://login.microsoftonline.com/{tenant_id}" if tenant_id else "",
    }


def graph_is_configured() -> bool:
    config = get_graph_config()
    return all(config[field] for field in ("tenant_id", "client_id", "client_secret", "redirect_uri"))


def get_graph_token_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    serialized = st.session_state.get("graph_token_cache", "")
    if serialized:
        cache.deserialize(serialized)
    return cache


def persist_graph_token_cache(cache: msal.SerializableTokenCache) -> None:
    if cache.has_state_changed:
        st.session_state["graph_token_cache"] = cache.serialize()


def get_graph_app(cache: msal.SerializableTokenCache | None = None) -> msal.ConfidentialClientApplication:
    config = get_graph_config()
    token_cache = cache or get_graph_token_cache()
    return msal.ConfidentialClientApplication(
        client_id=config["client_id"],
        authority=config["authority"],
        client_credential=config["client_secret"],
        token_cache=token_cache,
    )


def clear_graph_auth_state() -> None:
    for key in ("graph_token_cache", "graph_auth_flow", "graph_auth_result"):
        st.session_state.pop(key, None)


def get_graph_user_label() -> str:
    auth_result = st.session_state.get("graph_auth_result", {})
    claims = auth_result.get("id_token_claims", {}) if isinstance(auth_result, dict) else {}
    return (
        sanitize_text(claims.get("preferred_username"))
        or sanitize_text(claims.get("email"))
        or sanitize_text(claims.get("name"))
        or "Signed in"
    )


def start_graph_auth_flow() -> str:
    cache = get_graph_token_cache()
    app = get_graph_app(cache)
    config = get_graph_config()
    flow = app.initiate_auth_code_flow(scopes=GRAPH_SCOPES, redirect_uri=config["redirect_uri"])
    persist_graph_token_cache(cache)
    if "auth_uri" not in flow:
        error_text = sanitize_text(flow.get("error_description")) or sanitize_text(flow.get("error"))
        raise RuntimeError(error_text or "Could not start Microsoft sign-in.")
    st.session_state["graph_auth_flow"] = flow
    return flow["auth_uri"]


def complete_graph_auth_flow_if_needed() -> None:
    if not graph_is_configured():
        return

    query_params = dict(st.query_params)
    if "error" in query_params:
        error_text = sanitize_text(query_params.get("error_description")) or sanitize_text(
            query_params.get("error")
        )
        st.session_state["graph_auth_error"] = error_text or "Microsoft sign-in failed."
        st.query_params.clear()
        return

    if "code" not in query_params:
        return

    flow = st.session_state.get("graph_auth_flow")
    if not flow:
        st.session_state["graph_auth_error"] = "Sign-in callback received, but the login session expired."
        st.query_params.clear()
        return

    cache = get_graph_token_cache()
    app = get_graph_app(cache)
    try:
        result = app.acquire_token_by_auth_code_flow(flow, query_params)
    except ValueError:
        st.session_state["graph_auth_error"] = "Microsoft sign-in was rejected because the state did not match."
        st.query_params.clear()
        return

    persist_graph_token_cache(cache)
    st.session_state.pop("graph_auth_flow", None)
    st.query_params.clear()
    if "access_token" in result:
        st.session_state["graph_auth_result"] = result
        st.session_state.pop("graph_auth_error", None)
        return

    error_text = sanitize_text(result.get("error_description")) or sanitize_text(result.get("error"))
    st.session_state["graph_auth_error"] = error_text or "Microsoft sign-in failed."


def get_graph_access_token() -> str:
    if not graph_is_configured():
        raise RuntimeError("Microsoft Graph is not configured yet.")

    cache = get_graph_token_cache()
    app = get_graph_app(cache)
    accounts = app.get_accounts()
    if not accounts:
        raise RuntimeError("Sign in with Microsoft to search your mailbox.")

    result = app.acquire_token_silent(GRAPH_SCOPES, account=accounts[0])
    persist_graph_token_cache(cache)
    if not result:
        raise RuntimeError("Your Microsoft session expired. Sign in again to search mailbox history.")
    if "access_token" not in result:
        error_text = sanitize_text(result.get("error_description")) or sanitize_text(result.get("error"))
        raise RuntimeError(error_text or "Could not acquire Microsoft Graph access token.")

    st.session_state["graph_auth_result"] = result
    return result["access_token"]


def parse_graph_recipients(recipients: list[dict] | None) -> str:
    cleaned = []
    for recipient in recipients or []:
        email = recipient.get("emailAddress", {}) if isinstance(recipient, dict) else {}
        name = sanitize_text(email.get("name"))
        address = sanitize_text(email.get("address"))
        cleaned.append(name or address)
    return ", ".join(value for value in cleaned if value)


def normalize_subcategories(raw_value: object) -> list[str]:
    text = sanitize_text(raw_value)
    if not text:
        return []
    normalized = text.replace(";", ",").replace("|", ",")
    return [part.strip().lower() for part in normalized.split(",") if part.strip()]


def format_contact_block(supplier: dict) -> str:
    lines = [
        f"Contact: {supplier.get('contact_name', '')}",
        f"Email: {supplier.get('email', '')}",
        f"Location: {supplier.get('location') or 'Not listed'}",
    ]
    if supplier.get("work_phone"):
        lines.append(f"Work Phone: {supplier['work_phone']}")
    if supplier.get("cell_phone"):
        lines.append(f"Cell Phone: {supplier['cell_phone']}")
    if supplier.get("subcategories"):
        lines.append(f"Capabilities: {', '.join(supplier['subcategories'])}")
    if supplier.get("notes"):
        lines.append(f"Notes: {supplier['notes']}")
    return "\n\n".join(lines)


def filter_suppliers(
    suppliers: list[dict], supplier_type: str, subcategory: str
) -> list[dict]:
    filtered = [supplier for supplier in suppliers if supplier.get("type") == supplier_type]
    if subcategory != "All":
        filtered = [
            supplier
            for supplier in filtered
            if subcategory in supplier.get("subcategories", [])
        ]
    return filtered


def steel_tube_weight_lbs_per_piece(
    outer_diameter_in: float, wall_thickness_in: float, length_in: float
) -> float:
    inner_diameter_in = max(outer_diameter_in - (2 * wall_thickness_in), 0)
    area_sq_in = (math.pi / 4) * (outer_diameter_in**2 - inner_diameter_in**2)
    volume_cu_in = area_sq_in * length_in
    density_lb_per_cu_in = 0.283
    return volume_cu_in * density_lb_per_cu_in


def build_email_subject(rfq_details: dict) -> str:
    base = f"RFQ - {rfq_details['job_name']}"
    if rfq_details.get("part_number"):
        base += f" - {rfq_details['part_number']}"
    if rfq_details.get("revision"):
        base += f" Rev {rfq_details['revision']}"
    base += f" - Need By {rfq_details['needed_by']}"
    return base


def attachment_lines(rfq_details: dict) -> list[str]:
    lines = []
    if rfq_details.get("attach_print"):
        lines.append("- Print / drawing attached")
    if rfq_details.get("attach_spec_sheet"):
        lines.append("- Specification sheet attached")
    if rfq_details.get("attach_photos"):
        lines.append("- Reference photos attached")
    if rfq_details.get("attach_terms"):
        lines.append("- Terms or requirements attached")
    if rfq_details.get("attachment_notes"):
        lines.append(f"- Attachment notes: {rfq_details['attachment_notes']}")
    return lines


def build_email_body(supplier: dict, rfq_details: dict, rough_stock_summary: str) -> str:
    attachment_section = attachment_lines(rfq_details)
    attachment_text = "\n".join(attachment_section) if attachment_section else "- No attachment notes listed"

    return f"""Hello {supplier['contact_name']},

Please provide a quote for the following request:

Job Name: {rfq_details['job_name']}
RFQ Number: {rfq_details['rfq_number']}
Part Number: {rfq_details['part_number']}
Revision: {rfq_details['revision']}
Supplier Type: {supplier['type'].title()}
Sub-Category: {rfq_details['subcategory']}
Process / Scope: {rfq_details['process_scope']}
Quantity: {rfq_details['quantity']}

Material / Service Description:
{rfq_details['description']}

Specifications:
{rfq_details['specifications']}

Rough Stock Estimate:
{rough_stock_summary}

Attachment Checklist:
{attachment_text}

Needed By: {rfq_details['needed_by']}
Ship To / Service Location: {rfq_details['location']}

Additional Notes:
{rfq_details['notes']}

Please include lead time, pricing, freight terms, and any exceptions with your quote.

Thank you,
{rfq_details['requestor_name']}
{rfq_details['requestor_email']}
"""


def build_mailto_link(recipient: str, subject: str, body: str) -> str:
    return f"mailto:{recipient}?subject={quote(subject)}&body={quote(body)}"


def send_email_via_smtp(
    smtp_host: str,
    smtp_port: int,
    smtp_username: str,
    smtp_password: str,
    sender_email: str,
    recipient_email: str,
    subject: str,
    body: str,
) -> tuple[bool, str]:
    message = EmailMessage()
    message["From"] = sender_email
    message["To"] = recipient_email
    message["Subject"] = subject
    message.set_content(body)

    try:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=20) as server:
            server.starttls()
            server.login(smtp_username, smtp_password)
            server.send_message(message)
        return True, "Email sent successfully."
    except Exception as exc:  # noqa: BLE001
        return False, f"Email send failed: {exc}"


def send_email_via_outlook(
    recipient_email: str,
    subject: str,
    body: str,
    send_immediately: bool,
) -> tuple[bool, str]:
    powershell_script = """
$outlook = New-Object -ComObject Outlook.Application
$mail = $outlook.CreateItem(0)
$mail.To = $env:CODEX_TO
$mail.Subject = $env:CODEX_SUBJECT
$mail.Body = $env:CODEX_BODY
if ($env:CODEX_SEND_NOW -eq "1") {
    $mail.Send()
} else {
    $mail.Display()
}
"""
    env = os.environ.copy()
    env.update(
        {
            "CODEX_TO": recipient_email,
            "CODEX_SUBJECT": subject,
            "CODEX_BODY": body,
            "CODEX_SEND_NOW": "1" if send_immediately else "0",
        }
    )
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", powershell_script],
            check=True,
            capture_output=True,
            text=True,
            env=env,
        )
        return True, "Email sent through Outlook." if send_immediately else "Draft opened in Outlook."
    except subprocess.CalledProcessError as exc:
        error_text = exc.stderr.strip() or exc.stdout.strip() or str(exc)
        return False, f"Outlook action failed: {error_text}"


def fetch_graph_attachment_names(message_id: str, access_token: str) -> list[str]:
    response = requests.get(
        f"https://graph.microsoft.com/v1.0/me/messages/{message_id}/attachments",
        headers={"Authorization": f"Bearer {access_token}"},
        params={"$select": "name"},
        timeout=30,
    )
    if response.status_code >= 400:
        return []
    payload = response.json()
    return [
        sanitize_text(item.get("name"))
        for item in payload.get("value", [])
        if sanitize_text(item.get("name"))
    ]


def search_outlook_by_subject_graph(subject_query: str, max_results: int = 12) -> list[dict]:
    query = sanitize_text(subject_query)
    if not query:
        return []

    access_token = get_graph_access_token()
    response = requests.get(
        "https://graph.microsoft.com/v1.0/me/messages",
        headers={"Authorization": f"Bearer {access_token}"},
        params={
            "$search": f'"subject:{query}"',
            "$top": min(max_results, 25),
            "$select": ",".join(
                [
                    "id",
                    "subject",
                    "from",
                    "toRecipients",
                    "ccRecipients",
                    "sentDateTime",
                    "receivedDateTime",
                    "bodyPreview",
                    "hasAttachments",
                    "isRead",
                    "webLink",
                ]
            ),
        },
        timeout=30,
    )
    if response.status_code >= 400:
        detail = sanitize_text(response.text)
        raise RuntimeError(f"Microsoft Graph mail search failed: {detail}")

    payload = response.json()
    results = []
    for item in payload.get("value", []):
        attachments = (
            fetch_graph_attachment_names(item.get("id", ""), access_token)
            if item.get("hasAttachments")
            else []
        )
        sender = item.get("from", {}).get("emailAddress", {}) if isinstance(item.get("from"), dict) else {}
        sent_at = sanitize_text(item.get("sentDateTime")) or sanitize_text(item.get("receivedDateTime"))
        results.append(
            {
                "folder": "Microsoft 365",
                "subject": sanitize_text(item.get("subject")),
                "sender": sanitize_text(sender.get("name")),
                "sender_email": sanitize_text(sender.get("address")),
                "to": parse_graph_recipients(item.get("toRecipients")),
                "cc": parse_graph_recipients(item.get("ccRecipients")),
                "sent_at": sent_at.replace("T", " ").replace("Z", ""),
                "unread": not bool(item.get("isRead", True)),
                "attachment_count": len(attachments),
                "attachments": attachments,
                "body_preview": sanitize_text(item.get("bodyPreview")),
                "web_link": sanitize_text(item.get("webLink")),
            }
        )
    return results


def search_outlook_by_subject(subject_query: str, max_results: int = 12) -> list[dict]:
    query = sanitize_text(subject_query)
    if not query:
        return []
    if not can_use_outlook_desktop():
        raise RuntimeError(
            "Outlook desktop search is only available on a Windows machine with Outlook installed. "
            "For Streamlit Cloud, the next step is a Microsoft Graph integration."
        )

    powershell_script = """
function Get-MailPreview($text) {
    if ([string]::IsNullOrWhiteSpace($text)) {
        return ""
    }
    $singleLine = (($text -replace "\\r\\n|\\r|\\n", " ") -replace "\\s+", " ").Trim()
    if ($singleLine.Length -gt 500) {
        return $singleLine.Substring(0, 500)
    }
    return $singleLine
}

function Add-FolderMatches($folder, $query, $results, $maxResults) {
    if ($results.Count -ge $maxResults) {
        return
    }

    $items = $folder.Items
    try {
        $items.Sort("[ReceivedTime]", $true)
    } catch {
    }

    foreach ($item in $items) {
        if ($results.Count -ge $maxResults) {
            break
        }

        if ($null -eq $item -or $item.Class -ne 43) {
            continue
        }

        $subject = [string]$item.Subject
        if ([string]::IsNullOrWhiteSpace($subject)) {
            continue
        }

        if (-not $subject.ToLowerInvariant().Contains($query.ToLowerInvariant())) {
            continue
        }

        $attachmentNames = @()
        foreach ($attachment in $item.Attachments) {
            $attachmentNames += [string]$attachment.FileName
        }

        $timestamp = ""
        if ($item.SentOn) {
            $timestamp = (Get-Date $item.SentOn).ToString("yyyy-MM-dd HH:mm")
        } elseif ($item.ReceivedTime) {
            $timestamp = (Get-Date $item.ReceivedTime).ToString("yyyy-MM-dd HH:mm")
        }

        $results.Add([pscustomobject]@{
            folder = [string]$folder.FolderPath
            subject = $subject
            sender = [string]$item.SenderName
            sender_email = [string]$item.SenderEmailAddress
            to = [string]$item.To
            cc = [string]$item.CC
            sent_at = $timestamp
            unread = [bool]$item.UnRead
            attachment_count = [int]$item.Attachments.Count
            attachments = $attachmentNames
            body_preview = Get-MailPreview([string]$item.Body)
        })
    }

    foreach ($childFolder in $folder.Folders) {
        if ($results.Count -ge $maxResults) {
            break
        }
        Add-FolderMatches -folder $childFolder -query $query -results $results -maxResults $maxResults
    }
}

$query = [string]$env:CODEX_SUBJECT_QUERY
if ([string]::IsNullOrWhiteSpace($query)) {
    throw "Subject query is blank."
}

$maxResults = [int]$env:CODEX_MAX_RESULTS
if ($maxResults -le 0) {
    $maxResults = 12
}

$outlook = New-Object -ComObject Outlook.Application
$namespace = $outlook.GetNamespace("MAPI")
$results = New-Object System.Collections.Generic.List[object]

$rootFolders = @(
    $namespace.GetDefaultFolder(6),
    $namespace.GetDefaultFolder(5)
)

foreach ($rootFolder in $rootFolders) {
    if ($results.Count -ge $maxResults) {
        break
    }
    Add-FolderMatches -folder $rootFolder -query $query -results $results -maxResults $maxResults
}

$results | ConvertTo-Json -Depth 6
"""

    env = os.environ.copy()
    env.update(
        {
            "CODEX_SUBJECT_QUERY": query,
            "CODEX_MAX_RESULTS": str(max_results),
        }
    )
    try:
        completed = subprocess.run(
            ["powershell", "-NoProfile", "-Command", powershell_script],
            check=True,
            capture_output=True,
            text=True,
            env=env,
        )
    except subprocess.CalledProcessError as exc:
        error_text = exc.stderr.strip() or exc.stdout.strip() or str(exc)
        raise RuntimeError(f"Outlook search failed: {error_text}") from exc

    payload = completed.stdout.strip()
    if not payload:
        return []

    results = json.loads(payload)
    if isinstance(results, dict):
        return [results]
    if isinstance(results, list):
        return results
    return []


def collect_quote_signals(messages: list[dict]) -> dict[str, list[str]]:
    amounts: set[str] = set()
    lead_times: set[str] = set()
    senders: set[str] = set()
    attachment_names: set[str] = set()

    for message in messages:
        text = " ".join(
            [
                sanitize_text(message.get("subject")),
                sanitize_text(message.get("body_preview")),
            ]
        )
        for amount in re.findall(r"\$\s?\d[\d,]*(?:\.\d{2})?", text):
            amounts.add(amount.replace(" ", ""))
        for lead_time in re.findall(
            r"\b\d+\s*(?:business\s*)?(?:day|days|week|weeks|wk|wks)\b",
            text,
            flags=re.IGNORECASE,
        ):
            lead_times.add(lead_time)
        sender = sanitize_text(message.get("sender")) or sanitize_text(message.get("sender_email"))
        if sender:
            senders.add(sender)
        for attachment_name in message.get("attachments", []):
            clean_name = sanitize_text(attachment_name)
            if clean_name:
                attachment_names.add(clean_name)

    return {
        "amounts": sorted(amounts),
        "lead_times": sorted(lead_times),
        "senders": sorted(senders),
        "attachments": sorted(attachment_names),
    }


def render_outlook_search() -> None:
    st.subheader("Outlook RFQ Search")
    st.caption("Search mailbox history by RFQ subject line and pull back recent quote context.")

    complete_graph_auth_flow_if_needed()

    graph_error = sanitize_text(st.session_state.get("graph_auth_error"))
    if graph_error:
        st.error(graph_error)

    use_graph = graph_is_configured()
    if use_graph:
        identity_col, action_col = st.columns([1.4, 1.0])
        identity_col.caption(f"Microsoft 365 status: {get_graph_user_label()}")
        if action_col.button("Sign out of Microsoft", key="graph_sign_out"):
            clear_graph_auth_state()
            st.query_params.clear()
            st.rerun()
    elif not can_use_outlook_desktop():
        st.warning(
            "Microsoft Graph is not configured yet. Add Microsoft app credentials in Streamlit secrets "
            "to enable mailbox search in the cloud."
        )
        st.code(
            'MS_TENANT_ID = "your-tenant-id"\n'
            'MS_CLIENT_ID = "your-app-client-id"\n'
            'MS_CLIENT_SECRET = "your-app-client-secret"\n'
            'MS_REDIRECT_URI = "https://your-app-name.streamlit.app/"',
            language="toml",
        )
        return

    if use_graph and "graph_auth_result" not in st.session_state:
        st.info("Sign in with Microsoft 365 to search your mailbox from Streamlit Cloud.")
        try:
            auth_url = start_graph_auth_flow()
        except Exception as exc:  # noqa: BLE001
            st.error(f"Could not start Microsoft sign-in: {exc}")
            return
        st.link_button("Sign in with Microsoft", auth_url)
        st.caption("Your Azure app registration must allow the same redirect URI shown in secrets.")
        return

    default_query = st.session_state.get("draft_subject") or st.session_state.get("rfq_number", "")
    with st.form("outlook_search_form"):
        subject_query = st.text_input(
            "Subject line contains",
            value=default_query,
            help="Use part numbers, RFQ numbers, or a distinctive subject fragment.",
        )
        max_results = st.number_input("Max emails", min_value=1, max_value=25, value=10, step=1)
        submitted = st.form_submit_button("Search Outlook")

    if not submitted:
        return

    if not sanitize_text(subject_query):
        st.warning("Enter at least part of the RFQ subject line to search Outlook.")
        return

    try:
        if use_graph:
            matches = search_outlook_by_subject_graph(subject_query, int(max_results))
        else:
            matches = search_outlook_by_subject(subject_query, int(max_results))
    except Exception as exc:  # noqa: BLE001
        st.error(str(exc))
        return

    if not matches:
        st.info("No Outlook emails matched that subject search.")
        return

    signals = collect_quote_signals(matches)
    metric_col1, metric_col2, metric_col3, metric_col4 = st.columns(4)
    metric_col1.metric("Matches", len(matches))
    metric_col2.metric("Senders", len(signals["senders"]))
    metric_col3.metric("Amounts found", len(signals["amounts"]))
    metric_col4.metric("Attachments mentioned", len(signals["attachments"]))

    st.markdown("#### Helpful Signals")
    summary_col1, summary_col2 = st.columns(2)
    summary_col1.write(
        "Possible pricing: "
        + (", ".join(signals["amounts"][:6]) if signals["amounts"] else "None detected yet")
    )
    summary_col1.write(
        "Possible lead times: "
        + (", ".join(signals["lead_times"][:6]) if signals["lead_times"] else "None detected yet")
    )
    summary_col2.write(
        "People involved: "
        + (", ".join(signals["senders"][:6]) if signals["senders"] else "None detected yet")
    )
    summary_col2.write(
        "Attachments seen: "
        + (", ".join(signals["attachments"][:6]) if signals["attachments"] else "None detected yet")
    )

    st.markdown("#### Matching Emails")
    st.dataframe(
        [
            {
                "Sent": message.get("sent_at", ""),
                "Folder": message.get("folder", ""),
                "From": message.get("sender", ""),
                "Subject": message.get("subject", ""),
                "Attachments": message.get("attachment_count", 0),
                "Unread": "Yes" if message.get("unread") else "No",
            }
            for message in matches
        ],
        use_container_width=True,
        hide_index=True,
    )

    for index, message in enumerate(matches, start=1):
        with st.expander(f"{index}. {message.get('subject', '(no subject)')}"):
            st.write(f"Folder: {message.get('folder', '')}")
            st.write(f"Sent: {message.get('sent_at', '')}")
            st.write(f"From: {message.get('sender', '')} | {message.get('sender_email', '')}")
            st.write(f"To: {message.get('to', '')}")
            if sanitize_text(message.get("cc")):
                st.write(f"CC: {message.get('cc', '')}")
            attachments = message.get("attachments", [])
            st.write("Attachments: " + (", ".join(attachments) if attachments else "None"))
            if sanitize_text(message.get("web_link")):
                st.markdown(f"[Open Message in Outlook Web]({message['web_link']})")
            st.text_area(
                "Body preview",
                value=message.get("body_preview", ""),
                height=140,
                disabled=True,
                key=f"outlook_preview_{index}",
            )


def preview_rows_as_table(rows: list[dict], limit: int = 10) -> list[dict]:
    return rows[:limit]


def load_supplier_rows(uploaded_file) -> list[dict]:
    suffix = Path(uploaded_file.name).suffix.lower()
    file_bytes = uploaded_file.getvalue()

    if suffix == ".csv":
        text = file_bytes.decode("utf-8-sig", errors="replace")
        return list(DictReader(text.splitlines()))

    if suffix == ".xlsx":
        workbook = load_workbook(filename=BytesIO(file_bytes), data_only=True, read_only=True)
        sheet = workbook.worksheets[0]
        rows = list(sheet.iter_rows(values_only=True))
        if not rows:
            return []

        headers = [sanitize_text(value) for value in rows[0]]
        parsed_rows: list[dict] = []
        for row in rows[1:]:
            record = {}
            for index, header in enumerate(headers):
                if not header:
                    continue
                value = row[index] if index < len(row) else ""
                record[header] = sanitize_text(value)
            if any(sanitize_text(value) for value in record.values()):
                parsed_rows.append(record)
        workbook.close()
        return parsed_rows

    if suffix != ".xls":
        raise ValueError("Unsupported file type.")

    if not can_use_excel_desktop():
        raise RuntimeError(
            "Legacy .xls import needs Windows Excel desktop. For Streamlit Cloud, convert the file to "
            ".xlsx or .csv first."
        )

    with tempfile.TemporaryDirectory() as temp_dir:
        input_path = Path(temp_dir) / uploaded_file.name
        output_path = Path(temp_dir) / "supplier_import.json"
        input_path.write_bytes(file_bytes)

        powershell_script = """
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$workbook = $excel.Workbooks.Open($env:CODEX_IMPORT_PATH)
$sheet = $workbook.Worksheets.Item(1)
$usedRange = $sheet.UsedRange
$rowCount = $usedRange.Rows.Count
$colCount = $usedRange.Columns.Count
$headers = @()
for ($col = 1; $col -le $colCount; $col++) {
    $headers += [string]$sheet.Cells.Item(1, $col).Text
}
$rows = @()
for ($row = 2; $row -le $rowCount; $row++) {
    $record = [ordered]@{}
    for ($col = 1; $col -le $colCount; $col++) {
        $header = $headers[$col - 1]
        if (-not [string]::IsNullOrWhiteSpace($header)) {
            $record[$header] = [string]$sheet.Cells.Item($row, $col).Text
        }
    }
    if ($record.Count -gt 0) {
        $rows += [pscustomobject]$record
    }
}
$workbook.Close($false)
$excel.Quit()
$rows | ConvertTo-Json -Depth 4 | Set-Content -Path $env:CODEX_OUTPUT_PATH -Encoding UTF8
"""

        env = os.environ.copy()
        env.update(
            {
                "CODEX_IMPORT_PATH": str(input_path),
                "CODEX_OUTPUT_PATH": str(output_path),
            }
        )

        try:
            subprocess.run(
                ["powershell", "-NoProfile", "-Command", powershell_script],
                check=True,
                capture_output=True,
                text=True,
                env=env,
            )
        except subprocess.CalledProcessError as exc:
            error_text = exc.stderr.strip() or exc.stdout.strip() or str(exc)
            raise RuntimeError(
                f"Excel import needs the Excel desktop app on this PC. Details: {error_text}"
            ) from exc

        parsed = json.loads(output_path.read_text(encoding="utf-8-sig"))
        if isinstance(parsed, dict):
            return [parsed]
        return parsed


def coerce_supplier_record(raw_record: dict) -> dict | None:
    name = sanitize_text(
        raw_record.get("name") or raw_record.get("supplier") or raw_record.get("supplier_name")
    )
    supplier_type = sanitize_text(
        raw_record.get("type") or raw_record.get("supplier_type") or raw_record.get("material/service")
    ).lower()
    email = sanitize_text(raw_record.get("email") or raw_record.get("email_address"))
    contact_name = sanitize_text(
        raw_record.get("contact_name") or raw_record.get("contact") or raw_record.get("buyer_contact")
    )
    subcategories = normalize_subcategories(
        raw_record.get("subcategories")
        or raw_record.get("subcategory")
        or raw_record.get("category")
        or raw_record.get("sub type")
    )

    if supplier_type not in {"materials", "services"}:
        material_tags = {"bronze", "copper", "mica", "tube", "plate", "casting"}
        supplier_type = "materials" if set(subcategories) & material_tags else "services"

    if not name or not email or not contact_name or not subcategories:
        return None

    return {
        "name": name,
        "type": supplier_type,
        "subcategories": subcategories,
        "contact_name": contact_name,
        "email": email,
        "location": sanitize_text(raw_record.get("location")),
        "work_phone": sanitize_text(
            raw_record.get("work_phone") or raw_record.get("phone") or raw_record.get("office_phone")
        ),
        "cell_phone": sanitize_text(raw_record.get("cell_phone") or raw_record.get("mobile_phone")),
        "notes": sanitize_text(raw_record.get("notes")),
    }


def merge_supplier_records(
    existing_suppliers: list[dict], imported_suppliers: list[dict]
) -> tuple[list[dict], int, int]:
    supplier_map = {
        (supplier["name"].strip().lower(), supplier["email"].strip().lower()): supplier
        for supplier in existing_suppliers
    }
    added = 0
    updated = 0
    for supplier in imported_suppliers:
        key = (supplier["name"].strip().lower(), supplier["email"].strip().lower())
        if key in supplier_map:
            supplier_map[key].update(supplier)
            updated += 1
        else:
            existing_suppliers.append(supplier)
            supplier_map[key] = supplier
            added += 1

    existing_suppliers.sort(key=lambda item: (item["type"], item["name"].lower()))
    return existing_suppliers, added, updated


def normalize_text_key(value: object) -> str:
    return sanitize_text(value).strip().lower()


def coerce_erp_lookup_record(raw_record: dict) -> dict | None:
    part_number = sanitize_text(
        raw_record.get("part_number")
        or raw_record.get("part")
        or raw_record.get("part no")
        or raw_record.get("part_no")
        or raw_record.get("item")
        or raw_record.get("item_number")
        or raw_record.get("item number")
        or raw_record.get("pn")
    )
    vendor_name = sanitize_text(
        raw_record.get("vendor_name")
        or raw_record.get("vendor")
        or raw_record.get("supplier")
        or raw_record.get("supplier_name")
    )

    if not part_number or not vendor_name:
        return None

    return {
        "part_number": part_number,
        "revision": sanitize_text(raw_record.get("revision") or raw_record.get("rev")),
        "description": sanitize_text(
            raw_record.get("description")
            or raw_record.get("part_description")
            or raw_record.get("item_description")
            or raw_record.get("desc")
        ),
        "vendor_name": vendor_name,
        "vendor_code": sanitize_text(
            raw_record.get("vendor_code")
            or raw_record.get("vendor id")
            or raw_record.get("vendor_id")
            or raw_record.get("supplier_id")
        ),
        "vendor_contact": sanitize_text(
            raw_record.get("vendor_contact")
            or raw_record.get("contact")
            or raw_record.get("buyer_contact")
        ),
        "vendor_email": sanitize_text(
            raw_record.get("vendor_email")
            or raw_record.get("email")
            or raw_record.get("email_address")
        ),
        "vendor_phone": sanitize_text(
            raw_record.get("vendor_phone")
            or raw_record.get("phone")
            or raw_record.get("work_phone")
        ),
        "vendor_location": sanitize_text(
            raw_record.get("vendor_location")
            or raw_record.get("location")
            or raw_record.get("city_state")
        ),
        "status": sanitize_text(
            raw_record.get("status")
            or raw_record.get("approval_status")
            or raw_record.get("approved")
        )
        or "Approved",
        "lead_time": sanitize_text(
            raw_record.get("lead_time")
            or raw_record.get("lead time")
            or raw_record.get("quoted_lead_time")
        ),
        "last_price": sanitize_text(
            raw_record.get("last_price")
            or raw_record.get("price")
            or raw_record.get("quoted_price")
            or raw_record.get("unit_price")
        ),
        "uom": sanitize_text(raw_record.get("uom") or raw_record.get("unit_of_measure")),
        "notes": sanitize_text(raw_record.get("notes") or raw_record.get("comments")),
        "source": sanitize_text(raw_record.get("source")) or "ERP import",
        "updated_at": sanitize_text(raw_record.get("updated_at"))
        or datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def merge_erp_lookup_records(
    existing_records: list[dict], imported_records: list[dict]
) -> tuple[list[dict], int, int]:
    lookup_map = {
        (
            normalize_text_key(record.get("part_number")),
            normalize_text_key(record.get("revision")),
            normalize_text_key(record.get("vendor_name")),
        ): record
        for record in existing_records
    }
    added = 0
    updated = 0
    for record in imported_records:
        key = (
            normalize_text_key(record.get("part_number")),
            normalize_text_key(record.get("revision")),
            normalize_text_key(record.get("vendor_name")),
        )
        if key in lookup_map:
            lookup_map[key].update(record)
            updated += 1
        else:
            existing_records.append(record)
            lookup_map[key] = record
            added += 1

    existing_records.sort(
        key=lambda item: (
            item.get("part_number", "").lower(),
            item.get("vendor_name", "").lower(),
            item.get("revision", "").lower(),
        )
    )
    return existing_records, added, updated


def filter_erp_lookup_records(
    records: list[dict],
    search_text: str,
    vendor_filter: str,
    status_filter: str,
) -> list[dict]:
    filtered = records
    if vendor_filter != "All":
        filtered = [
            record for record in filtered if record.get("vendor_name", "") == vendor_filter
        ]
    if status_filter != "All":
        filtered = [record for record in filtered if record.get("status", "") == status_filter]
    if search_text.strip():
        needle = search_text.strip().lower()
        filtered = [
            record
            for record in filtered
            if needle in record.get("part_number", "").lower()
            or needle in record.get("revision", "").lower()
            or needle in record.get("description", "").lower()
            or needle in record.get("vendor_name", "").lower()
            or needle in record.get("vendor_code", "").lower()
            or needle in record.get("notes", "").lower()
        ]
    return filtered


def erp_lookup_table_rows(records: list[dict]) -> list[dict]:
    return [
        {
            "Part Number": record.get("part_number", ""),
            "Rev": record.get("revision", ""),
            "Description": record.get("description", ""),
            "Vendor": record.get("vendor_name", ""),
            "Vendor Code": record.get("vendor_code", ""),
            "Status": record.get("status", ""),
            "Lead Time": record.get("lead_time", ""),
            "Last Price": record.get("last_price", ""),
            "Updated": record.get("updated_at", ""),
        }
        for record in records
    ]


def validate_rfq_inputs(rfq_details: dict) -> list[str]:
    issues: list[str] = []
    required_fields = {
        "job_name": "Job / Part Name",
        "rfq_number": "RFQ Number",
        "part_number": "Part Number",
        "needed_by": "Needed By",
        "location": "Ship To / Service Location",
        "requestor_name": "Your Name",
        "requestor_email": "Your Email",
        "description": "Material / Service Description",
    }
    for key, label in required_fields.items():
        if not sanitize_text(rfq_details.get(key)):
            issues.append(f"{label} is blank.")

    if "@" not in sanitize_text(rfq_details.get("requestor_email")):
        issues.append("Your Email does not look complete.")
    if len(sanitize_text(rfq_details.get("description"))) < 20:
        issues.append("Material / Service Description is very short.")
    return issues


def supplier_match_score(supplier: dict, selected_subcategory: str) -> int:
    score = 0
    supplier_tags = supplier.get("subcategories", [])
    if selected_subcategory != "All" and selected_subcategory in supplier_tags:
        score += 5
    if supplier.get("email"):
        score += 1
    if supplier.get("contact_name"):
        score += 1
    if supplier.get("location"):
        score += 1
    if supplier.get("notes"):
        score += 1
    return score


def build_supplier_summary_rows(suppliers: list[dict], selected_subcategory: str) -> list[dict]:
    rows = []
    for supplier in suppliers:
        rows.append(
            {
                "Supplier": supplier["name"],
                "Match": supplier_match_score(supplier, selected_subcategory),
                "Capabilities": ", ".join(supplier.get("subcategories", [])),
                "Location": supplier.get("location") or "Not listed",
                "Contact": supplier.get("contact_name") or "Not listed",
                "Email": supplier.get("email") or "Not listed",
            }
        )
    rows.sort(key=lambda row: (-row["Match"], row["Supplier"]))
    return rows


def inject_styles() -> None:
    st.markdown(
        """
        <style>
            .stApp {
                background:
                    radial-gradient(circle at top right, rgba(15, 118, 110, 0.10), transparent 28%),
                    linear-gradient(180deg, #f5f8fa 0%, #e8eff4 100%);
            }
            .hero-card {
                background: linear-gradient(135deg, #12364b 0%, #25516a 100%);
                color: white;
                border-radius: 18px;
                padding: 1.25rem 1.4rem;
                margin-bottom: 1rem;
                box-shadow: 0 16px 36px rgba(18, 54, 75, 0.18);
            }
            .hero-card h1 {
                margin: 0 0 0.3rem 0;
                font-size: 2rem;
            }
            .hero-card p {
                margin: 0;
                color: #d8e8f2;
            }
            .mini-card {
                background: rgba(255,255,255,0.92);
                border: 1px solid #d7e0e7;
                border-radius: 16px;
                padding: 0.9rem 1rem;
                margin-bottom: 0.75rem;
            }
            .helper-card {
                background: rgba(255,255,255,0.92);
                border: 1px solid #d7e0e7;
                border-radius: 16px;
                padding: 0.95rem 1rem;
                margin-top: 0.75rem;
            }
            .helper-card h4 {
                margin: 0 0 0.35rem 0;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_hero(suppliers: list[dict], history: list[dict]) -> None:
    material_count = len([supplier for supplier in suppliers if supplier.get("type") == "materials"])
    service_count = len([supplier for supplier in suppliers if supplier.get("type") == "services"])
    quoted_count = len([item for item in history if item.get("quote_status") == "Quoted"])
    st.markdown(
        """
        <div class="hero-card">
            <h1>RFQ Builder</h1>
            <p>Build supplier-ready RFQs, track quote progress, estimate rough stock, and send requests without leaving the dashboard.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    cols = st.columns(4)
    cards = [
        (len(suppliers), "Suppliers loaded"),
        (material_count, "Material sources"),
        (service_count, "Service sources"),
        (quoted_count, "Quoted RFQs"),
    ]
    for col, (value, label) in zip(cols, cards):
        col.markdown(
            f'<div class="mini-card"><strong>{value}</strong><br>{label}</div>',
            unsafe_allow_html=True,
        )


def initialize_state() -> None:
    defaults = {
        "draft_subject": "",
        "draft_body": "",
        "draft_recipient": "",
        "draft_sender": "",
        "job_name": "Commutator Tube Assembly",
        "rfq_number": "RFQ-2026-001",
        "part_number": "CT-1001",
        "revision": "A",
        "process_scope": "Bronze tube rough stock and finish machining quote",
        "quantity": 100,
        "needed_by": "2026-05-15",
        "location": "Moline, IL",
        "requestor_name": "Daniel Vass",
        "requestor_email": "your.email@company.com",
        "description": "Bronze tube rough stock for machining into finished commutator part.",
        "specifications": "OD 2.000 in, wall 0.125 in, cut length 12.000 in, alloy per print.",
        "notes": "Please quote material certs and standard lead time.",
        "attachment_notes": "",
        "attach_print": True,
        "attach_spec_sheet": False,
        "attach_photos": False,
        "attach_terms": False,
    }
    for key, value in defaults.items():
        st.session_state.setdefault(key, value)


def apply_rfq_to_state(record: dict) -> None:
    for key in [
        "job_name",
        "rfq_number",
        "part_number",
        "revision",
        "process_scope",
        "quantity",
        "needed_by",
        "location",
        "requestor_name",
        "requestor_email",
        "description",
        "specifications",
        "notes",
        "attachment_notes",
        "attach_print",
        "attach_spec_sheet",
        "attach_photos",
        "attach_terms",
    ]:
        if key in record:
            st.session_state[key] = record[key]


def create_rfq_record(
    rfq_details: dict,
    supplier: dict,
    rough_stock_summary: str,
    subject: str,
    body: str,
) -> dict:
    return {
        "id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
        "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "quote_status": "Drafted",
        "follow_up_date": rfq_details["needed_by"],
        "quoted_price": "",
        "lead_time": "",
        "part_number": rfq_details["part_number"],
        "revision": rfq_details["revision"],
        "job_name": rfq_details["job_name"],
        "rfq_number": rfq_details["rfq_number"],
        "supplier_name": supplier["name"],
        "supplier_email": supplier["email"],
        "supplier_type": supplier["type"],
        "subcategory": rfq_details["subcategory"],
        "process_scope": rfq_details["process_scope"],
        "quantity": rfq_details["quantity"],
        "needed_by": rfq_details["needed_by"],
        "location": rfq_details["location"],
        "requestor_name": rfq_details["requestor_name"],
        "requestor_email": rfq_details["requestor_email"],
        "description": rfq_details["description"],
        "specifications": rfq_details["specifications"],
        "notes": rfq_details["notes"],
        "attach_print": rfq_details["attach_print"],
        "attach_spec_sheet": rfq_details["attach_spec_sheet"],
        "attach_photos": rfq_details["attach_photos"],
        "attach_terms": rfq_details["attach_terms"],
        "attachment_notes": rfq_details["attachment_notes"],
        "rough_stock_summary": rough_stock_summary,
        "subject": subject,
        "body": body,
    }


def save_current_rfq(record: dict) -> None:
    history = load_rfq_history()
    history.insert(0, record)
    save_rfq_history(history)


def render_supplier_manager(suppliers: list[dict]) -> None:
    st.subheader("Supplier Manager")
    st.caption("Keep your supplier list live inside the app and pull in new vendors from Excel or CSV.")

    entry_col, import_col = st.columns([1.05, 1.35])

    with entry_col:
        with st.form("supplier_form", clear_on_submit=True):
            name = st.text_input("Supplier Name")
            supplier_type = st.selectbox("Type", ["materials", "services"])
            subcategories = st.text_input("Sub-categories", placeholder="bronze, tube, machining")
            contact_name = st.text_input("Contact Name")
            email = st.text_input("Email")
            location = st.text_input("Location")
            work_phone = st.text_input("Work Phone")
            cell_phone = st.text_input("Cell Phone")
            notes = st.text_area("Notes", height=90)
            add_supplier = st.form_submit_button("Add Supplier")

        if add_supplier:
            cleaned_subcategories = normalize_subcategories(subcategories)
            if not name or not contact_name or not email or not cleaned_subcategories:
                st.error("Name, contact, email, and at least one sub-category are required.")
            else:
                suppliers.append(
                    {
                        "name": name.strip(),
                        "type": supplier_type,
                        "subcategories": cleaned_subcategories,
                        "contact_name": contact_name.strip(),
                        "email": email.strip(),
                        "location": location.strip(),
                        "work_phone": work_phone.strip(),
                        "cell_phone": cell_phone.strip(),
                        "notes": notes.strip(),
                    }
                )
                suppliers.sort(key=lambda item: (item["type"], item["name"].lower()))
                save_suppliers(suppliers)
                st.success(f"Added supplier: {name}")

    with import_col:
        st.markdown("#### Import Suppliers")
        st.caption(
            "Upload `.csv`, `.xlsx`, or `.xls`. `.xlsx` works in local and cloud deployments. "
            "Legacy `.xls` still needs Excel desktop on Windows."
        )
        uploaded_file = st.file_uploader(
            "Supplier file",
            type=["csv", "xlsx", "xls"],
            key="supplier_upload",
        )
        if uploaded_file is not None:
            try:
                rows = load_supplier_rows(uploaded_file)
                st.dataframe(preview_rows_as_table(rows), use_container_width=True, hide_index=True)
                if st.button("Import Supplier File"):
                    imported_records = []
                    skipped_rows = 0
                    for row in rows:
                        cleaned = coerce_supplier_record(row)
                        if cleaned:
                            imported_records.append(cleaned)
                        else:
                            skipped_rows += 1
                    if not imported_records:
                        st.error("No usable supplier rows were found in that file.")
                    else:
                        merged, added, updated = merge_supplier_records(suppliers, imported_records)
                        save_suppliers(merged)
                        st.success(
                            f"Imported suppliers. Added: {added}. Updated: {updated}. Skipped: {skipped_rows}."
                        )
            except Exception as exc:  # noqa: BLE001
                st.error(f"Could not read that file: {exc}")

    st.divider()
    st.dataframe(
        [
            {
                "Supplier": supplier["name"],
                "Type": supplier["type"],
                "Sub-categories": ", ".join(supplier["subcategories"]),
                "Contact": supplier["contact_name"],
                "Email": supplier["email"],
                "Location": supplier.get("location", ""),
            }
            for supplier in suppliers
        ],
        use_container_width=True,
        hide_index=True,
    )


def history_table_rows(history: list[dict]) -> list[dict]:
    return [
        {
            "Saved At": item.get("saved_at", ""),
            "RFQ Number": item.get("rfq_number", ""),
            "Part": item.get("part_number", ""),
            "Rev": item.get("revision", ""),
            "Supplier": item.get("supplier_name", ""),
            "Status": item.get("quote_status", ""),
            "Quoted Price": item.get("quoted_price", ""),
            "Lead Time": item.get("lead_time", ""),
            "Follow Up": item.get("follow_up_date", ""),
        }
        for item in history
    ]


def render_rfq_history() -> None:
    st.subheader("RFQ History")
    history = load_rfq_history()
    if not history:
        st.info("No RFQs have been saved yet.")
        return

    metric_col1, metric_col2, metric_col3 = st.columns(3)
    metric_col1.metric("Saved RFQs", len(history))
    metric_col2.metric(
        "Quoted",
        len([item for item in history if item.get("quote_status") == "Quoted"]),
    )
    metric_col3.metric(
        "Need Follow-Up",
        len([item for item in history if item.get("quote_status") in {"Drafted", "Sent"}]),
    )

    filter_col1, filter_col2 = st.columns(2)
    status_filter = filter_col1.selectbox(
        "Filter by quote status",
        ["All", "Drafted", "Sent", "Quoted", "Closed"],
    )
    text_filter = filter_col2.text_input("Search RFQ / supplier / part")

    filtered = history
    if status_filter != "All":
        filtered = [item for item in filtered if item.get("quote_status") == status_filter]
    if text_filter.strip():
        needle = text_filter.strip().lower()
        filtered = [
            item
            for item in filtered
            if needle in item.get("rfq_number", "").lower()
            or needle in item.get("supplier_name", "").lower()
            or needle in item.get("part_number", "").lower()
            or needle in item.get("job_name", "").lower()
        ]

    st.dataframe(history_table_rows(filtered), use_container_width=True, hide_index=True)
    if not filtered:
        return

    labels = [
        f"{item['saved_at']} | {item['rfq_number']} | {item['supplier_name']}"
        for item in filtered
    ]
    selected_label = st.selectbox("Select saved RFQ", labels)
    selected_item = filtered[labels.index(selected_label)]

    action_col1, action_col2 = st.columns([1.15, 1.25])

    with action_col1:
        st.markdown("#### Reload RFQ")
        if st.button("Load Into Form"):
            apply_rfq_to_state(selected_item)
            st.session_state["draft_subject"] = selected_item.get("subject", "")
            st.session_state["draft_body"] = selected_item.get("body", "")
            st.session_state["draft_recipient"] = selected_item.get("supplier_email", "")
            st.session_state["draft_sender"] = selected_item.get("requestor_email", "")
            st.success("Saved RFQ loaded into the form.")

    with action_col2:
        st.markdown("#### Update Quote Status")
        new_status = st.selectbox(
            "Quote status",
            ["Drafted", "Sent", "Quoted", "Closed"],
            index=["Drafted", "Sent", "Quoted", "Closed"].index(
                selected_item.get("quote_status", "Drafted")
            ),
            key=f"status_{selected_item['id']}",
        )
        follow_up_date = st.text_input(
            "Follow-up date",
            value=selected_item.get("follow_up_date", ""),
            key=f"follow_{selected_item['id']}",
        )
        quoted_price = st.text_input(
            "Quoted price",
            value=selected_item.get("quoted_price", ""),
            key=f"price_{selected_item['id']}",
        )
        lead_time = st.text_input(
            "Lead time",
            value=selected_item.get("lead_time", ""),
            key=f"lead_{selected_item['id']}",
        )
        if st.button("Save Status Update"):
            all_history = load_rfq_history()
            for item in all_history:
                if item.get("id") == selected_item.get("id"):
                    item["quote_status"] = new_status
                    item["follow_up_date"] = follow_up_date
                    item["quoted_price"] = quoted_price
                    item["lead_time"] = lead_time
                    break
            save_rfq_history(all_history)
            st.success("RFQ history updated.")


def render_erp_lookup() -> None:
    st.subheader("ERP Part / Vendor Lookup")
    st.caption(
        "Search approved vendors by part number, revision, description, or vendor. "
        "Import CSV or Excel exports to refresh the lookup table."
    )

    records = load_erp_lookup()
    metric_col1, metric_col2, metric_col3 = st.columns(3)
    metric_col1.metric("ERP rows", len(records))
    metric_col2.metric(
        "Unique parts",
        len(
            {
                normalize_text_key(record.get("part_number"))
                for record in records
                if record.get("part_number")
            }
        ),
    )
    metric_col3.metric(
        "Unique vendors",
        len(
            {
                normalize_text_key(record.get("vendor_name"))
                for record in records
                if record.get("vendor_name")
            }
        ),
    )

    import_col, manual_col = st.columns([1.2, 1.0])
    with import_col:
        st.markdown("#### Import ERP Export")
        st.caption(
            "Recommended columns: `part_number`, `revision`, `description`, `vendor_name`, "
            "`vendor_code`, `status`, `lead_time`, `last_price`, `notes`. `.xlsx` works in cloud; "
            "legacy `.xls` still needs Windows Excel desktop."
        )
        uploaded_file = st.file_uploader(
            "ERP file",
            type=["csv", "xlsx", "xls"],
            key="erp_lookup_upload",
        )
        if uploaded_file is not None:
            try:
                rows = load_supplier_rows(uploaded_file)
                st.dataframe(preview_rows_as_table(rows), use_container_width=True, hide_index=True)
                if st.button("Import ERP Lookup File"):
                    imported_records = []
                    skipped_rows = 0
                    for row in rows:
                        cleaned = coerce_erp_lookup_record(row)
                        if cleaned:
                            imported_records.append(cleaned)
                        else:
                            skipped_rows += 1
                    if not imported_records:
                        st.error("No usable part/vendor rows were found in that file.")
                    else:
                        merged, added, updated = merge_erp_lookup_records(records, imported_records)
                        save_erp_lookup(merged)
                        st.success(
                            f"Imported ERP lookup rows. Added: {added}. Updated: {updated}. Skipped: {skipped_rows}."
                        )
                        records = merged
            except Exception as exc:  # noqa: BLE001
                st.error(f"Could not read that ERP file: {exc}")

    with manual_col:
        st.markdown("#### Add One Record")
        with st.form("erp_manual_entry", clear_on_submit=True):
            part_number = st.text_input("Part Number")
            revision = st.text_input("Revision")
            description = st.text_input("Description")
            vendor_name = st.text_input("Vendor Name")
            vendor_code = st.text_input("Vendor Code")
            status = st.selectbox("Status", ["Approved", "Preferred", "Conditional", "Inactive"])
            lead_time = st.text_input("Lead Time")
            last_price = st.text_input("Last Price")
            notes = st.text_area("Notes", height=80)
            add_record = st.form_submit_button("Add ERP Record")

        if add_record:
            cleaned = coerce_erp_lookup_record(
                {
                    "part_number": part_number,
                    "revision": revision,
                    "description": description,
                    "vendor_name": vendor_name,
                    "vendor_code": vendor_code,
                    "status": status,
                    "lead_time": lead_time,
                    "last_price": last_price,
                    "notes": notes,
                    "source": "Manual entry",
                }
            )
            if not cleaned:
                st.error("Part Number and Vendor Name are required.")
            else:
                merged, added, updated = merge_erp_lookup_records(records, [cleaned])
                save_erp_lookup(merged)
                st.success(
                    "ERP lookup record saved."
                    if added
                    else f"ERP lookup record updated. Rows updated: {updated}."
                )
                records = merged

    st.divider()
    filter_col1, filter_col2, filter_col3 = st.columns([1.4, 1.0, 0.9])
    search_text = filter_col1.text_input("Search part / vendor / description")
    vendor_options = sorted(
        {record.get("vendor_name", "") for record in records if record.get("vendor_name")}
    )
    vendor_filter = filter_col2.selectbox("Vendor", ["All", *vendor_options])
    status_options = sorted({record.get("status", "") for record in records if record.get("status")})
    status_filter = filter_col3.selectbox("Status", ["All", *status_options])

    filtered = filter_erp_lookup_records(records, search_text, vendor_filter, status_filter)
    st.dataframe(erp_lookup_table_rows(filtered), use_container_width=True, hide_index=True)

    if not filtered:
        st.info("No ERP lookup rows match those filters yet.")
        return

    labels = [
        f"{record.get('part_number', '')} | Rev {record.get('revision', '-') or '-'} | {record.get('vendor_name', '')}"
        for record in filtered
    ]
    selected_label = st.selectbox("Select part/vendor record", labels)
    selected_record = filtered[labels.index(selected_label)]

    detail_col1, detail_col2 = st.columns([1.05, 1.15])
    with detail_col1:
        st.markdown("#### Part Details")
        st.write(f"**Part Number:** {selected_record.get('part_number', '')}")
        st.write(f"**Revision:** {selected_record.get('revision') or 'Not listed'}")
        st.write(f"**Description:** {selected_record.get('description') or 'Not listed'}")
        st.write(f"**Status:** {selected_record.get('status') or 'Not listed'}")
        st.write(f"**Lead Time:** {selected_record.get('lead_time') or 'Not listed'}")
        st.write(f"**Last Price:** {selected_record.get('last_price') or 'Not listed'}")
        st.write(f"**UOM:** {selected_record.get('uom') or 'Not listed'}")

    with detail_col2:
        st.markdown("#### Vendor Details")
        st.write(f"**Vendor:** {selected_record.get('vendor_name', '')}")
        st.write(f"**Vendor Code:** {selected_record.get('vendor_code') or 'Not listed'}")
        st.write(f"**Contact:** {selected_record.get('vendor_contact') or 'Not listed'}")
        st.write(f"**Email:** {selected_record.get('vendor_email') or 'Not listed'}")
        st.write(f"**Phone:** {selected_record.get('vendor_phone') or 'Not listed'}")
        st.write(f"**Location:** {selected_record.get('vendor_location') or 'Not listed'}")
        st.write(f"**Source:** {selected_record.get('source') or 'Not listed'}")
        st.write(f"**Updated:** {selected_record.get('updated_at') or 'Not listed'}")
        st.write(f"**Notes:** {selected_record.get('notes') or 'None'}")


def main() -> None:
    initialize_state()
    inject_styles()
    suppliers = load_suppliers()
    history = load_rfq_history()
    render_hero(suppliers, history)

    build_tab, supplier_tab, erp_tab, history_tab, outlook_tab = st.tabs(
        ["Build RFQ", "Manage Suppliers", "ERP Lookup", "RFQ History", "Outlook Search"]
    )

    with supplier_tab:
        render_supplier_manager(suppliers)

    with erp_tab:
        render_erp_lookup()

    with history_tab:
        render_rfq_history()

    with outlook_tab:
        render_outlook_search()

    with build_tab:
        supplier_types = sorted({supplier["type"] for supplier in suppliers})

        with st.sidebar:
            st.header("Supplier Filter")
            selected_type = st.selectbox("Supplier type", supplier_types)
            subcategory_options = sorted(
                {
                    subcategory
                    for supplier in suppliers
                    if supplier["type"] == selected_type
                    for subcategory in supplier.get("subcategories", [])
                }
            )
            selected_subcategory = st.selectbox("Sub-category", ["All", *subcategory_options])
            st.caption("Tip: use `tube` for stock buys and `machining` for secondary operations.")
            st.markdown(
                f"""
                <div class="helper-card">
                    <h4>Workflow</h4>
                    <div>1. Pick the supplier lane and capability.</div>
                    <div>2. Review the supplier summary before drafting.</div>
                    <div>3. Check RFQ readiness and then generate the email.</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        matching_suppliers = filter_suppliers(suppliers, selected_type, selected_subcategory)
        left_col, right_col = st.columns([1.05, 1.95])

        with left_col:
            st.subheader("Supplier")
            if not matching_suppliers:
                st.warning("No suppliers match that combination yet.")
                st.stop()

            st.metric("Matching suppliers", len(matching_suppliers))
            supplier_summary_rows = build_supplier_summary_rows(matching_suppliers, selected_subcategory)
            st.dataframe(supplier_summary_rows, use_container_width=True, hide_index=True)

            supplier_labels = [
                f"{supplier['name']} ({', '.join(supplier['subcategories'])})"
                for supplier in matching_suppliers
            ]
            selected_label = st.selectbox("Choose supplier", supplier_labels)
            selected_supplier = matching_suppliers[supplier_labels.index(selected_label)]
            st.caption(
                f"Selected supplier match score: {supplier_match_score(selected_supplier, selected_subcategory)}"
            )
            st.info(format_contact_block(selected_supplier))

            st.subheader("Rough Stock Calculator")
            st.caption("Steel-tube-style estimate for material planning.")
            outer_diameter = st.number_input("Outer diameter (in)", min_value=0.0, value=2.0, step=0.125)
            wall_thickness = st.number_input("Wall thickness (in)", min_value=0.0, value=0.125, step=0.0625)
            cut_length = st.number_input("Piece length (in)", min_value=0.0, value=12.0, step=0.5)
            piece_count = st.number_input("Number of pieces", min_value=1, value=10, step=1)

            if wall_thickness * 2 > outer_diameter:
                st.error("Wall thickness cannot be greater than half of the outer diameter.")
                st.stop()

            weight_per_piece = steel_tube_weight_lbs_per_piece(outer_diameter, wall_thickness, cut_length)
            total_weight = weight_per_piece * piece_count
            metric_col1, metric_col2 = st.columns(2)
            metric_col1.metric("Weight per piece", f"{weight_per_piece:.2f} lb")
            metric_col2.metric("Estimated total", f"{total_weight:.2f} lb")

        with right_col:
            st.subheader("RFQ Details")
            with st.form("rfq_form"):
                top1, top2 = st.columns(2)
                top1.text_input("Job / Part Name", key="job_name")
                top2.text_input("RFQ Number", key="rfq_number")

                mid1, mid2, mid3 = st.columns(3)
                mid1.text_input("Part Number", key="part_number")
                mid2.text_input("Revision", key="revision")
                mid3.number_input("Quantity", min_value=1, step=1, key="quantity")

                st.text_input("Process / Scope", key="process_scope")
                date1, date2 = st.columns(2)
                date1.text_input("Needed By", key="needed_by")
                date2.text_input("Ship To / Service Location", key="location")

                who1, who2 = st.columns(2)
                who1.text_input("Your Name", key="requestor_name")
                who2.text_input("Your Email", key="requestor_email")

                st.text_area("Material / Service Description", key="description", height=100)
                st.text_area("Specifications", key="specifications", height=100)
                st.text_area("Additional Notes", key="notes", height=80)

                st.markdown("#### Attachment Checklist")
                attach1, attach2, attach3, attach4 = st.columns(4)
                attach1.checkbox("Print / drawing", key="attach_print")
                attach2.checkbox("Spec sheet", key="attach_spec_sheet")
                attach3.checkbox("Photos", key="attach_photos")
                attach4.checkbox("Terms", key="attach_terms")
                st.text_input("Attachment notes", key="attachment_notes")

                submitted = st.form_submit_button("Generate RFQ Email")

            if submitted:
                rough_stock_summary = (
                    f"Tube OD {outer_diameter:.3f} in, wall {wall_thickness:.3f} in, "
                    f"length {cut_length:.3f} in, pieces {piece_count}, "
                    f"estimated {weight_per_piece:.2f} lb each / {total_weight:.2f} lb total."
                )
                rfq_details = {
                    "job_name": st.session_state["job_name"],
                    "rfq_number": st.session_state["rfq_number"],
                    "part_number": st.session_state["part_number"],
                    "revision": st.session_state["revision"],
                    "process_scope": st.session_state["process_scope"],
                    "subcategory": selected_subcategory,
                    "quantity": st.session_state["quantity"],
                    "needed_by": st.session_state["needed_by"],
                    "location": st.session_state["location"],
                    "requestor_name": st.session_state["requestor_name"],
                    "requestor_email": st.session_state["requestor_email"],
                    "description": st.session_state["description"],
                    "specifications": st.session_state["specifications"],
                    "notes": st.session_state["notes"],
                    "attach_print": st.session_state["attach_print"],
                    "attach_spec_sheet": st.session_state["attach_spec_sheet"],
                    "attach_photos": st.session_state["attach_photos"],
                    "attach_terms": st.session_state["attach_terms"],
                    "attachment_notes": st.session_state["attachment_notes"],
                }
                readiness_issues = validate_rfq_inputs(rfq_details)
                if readiness_issues:
                    st.warning("A few details should be checked before sending.")
                    for issue in readiness_issues:
                        st.write(f"- {issue}")
                subject = build_email_subject(rfq_details)
                body = build_email_body(selected_supplier, rfq_details, rough_stock_summary)
                st.session_state["draft_subject"] = subject
                st.session_state["draft_body"] = body
                st.session_state["draft_recipient"] = selected_supplier["email"]
                st.session_state["draft_sender"] = st.session_state["requestor_email"]
                st.session_state["current_rfq_record"] = create_rfq_record(
                    rfq_details,
                    selected_supplier,
                    rough_stock_summary,
                    subject,
                    body,
                )

            if st.session_state.get("draft_body"):
                st.success("RFQ draft created.")
                current_record = st.session_state.get("current_rfq_record", {})
                readiness_issues = validate_rfq_inputs(current_record) if current_record else []
                readiness_score = max(0, 100 - (len(readiness_issues) * 12))
                summary_col1, summary_col2, summary_col3 = st.columns(3)
                summary_col1.metric("RFQ readiness", f"{readiness_score}%")
                summary_col2.metric("Attachments selected", len(attachment_lines(current_record)))
                summary_col3.metric("Supplier lane", current_record.get("supplier_type", "").title())
                if readiness_issues:
                    st.info("Draft created, but the checklist below still has a few items.")
                    for issue in readiness_issues:
                        st.write(f"- {issue}")
                st.subheader("Email Draft")
                st.text_input("To", value=st.session_state["draft_recipient"], disabled=True)
                st.text_input("Subject", value=st.session_state["draft_subject"], disabled=True)
                st.text_area("Body", value=st.session_state["draft_body"], height=360)

                action_col1, action_col2, action_col3, action_col4 = st.columns(4)
                mailto_link = build_mailto_link(
                    st.session_state["draft_recipient"],
                    st.session_state["draft_subject"],
                    st.session_state["draft_body"],
                )
                action_col1.markdown(f"[Open in Default Mail App]({mailto_link})")

                if can_use_outlook_desktop():
                    if action_col2.button("Open Outlook Draft"):
                        success, message = send_email_via_outlook(
                            st.session_state["draft_recipient"],
                            st.session_state["draft_subject"],
                            st.session_state["draft_body"],
                            send_immediately=False,
                        )
                        if success:
                            st.success(message)
                        else:
                            st.error(message)
                else:
                    action_col2.caption("Outlook desktop draft is available only on Windows.")

                if action_col3.button("Save RFQ"):
                    save_current_rfq(st.session_state["current_rfq_record"])
                    st.success("RFQ saved to history.")

                download_payload = json.dumps(st.session_state["current_rfq_record"], indent=2)
                action_col4.download_button(
                    "Download RFQ JSON",
                    data=download_payload,
                    file_name=f"{st.session_state['rfq_number']}.json",
                    mime="application/json",
                )

                with st.expander("Send directly"):
                    st.markdown("#### Outlook Desktop")
                    if can_use_outlook_desktop():
                        if st.button("Send Through Outlook Now"):
                            success, message = send_email_via_outlook(
                                st.session_state["draft_recipient"],
                                st.session_state["draft_subject"],
                                st.session_state["draft_body"],
                                send_immediately=True,
                            )
                            if success:
                                st.success(message)
                            else:
                                st.error(message)
                    else:
                        st.caption(
                            "Outlook desktop sending is disabled in Streamlit Cloud. Use the mail app link "
                            "or SMTP, or switch this feature to Microsoft Graph."
                        )

                    st.markdown("#### SMTP")
                    smtp_host = st.text_input("SMTP Host", value="smtp.office365.com")
                    smtp_port = st.number_input("SMTP Port", min_value=1, value=587, step=1)
                    smtp_username = st.text_input("SMTP Username")
                    smtp_password = st.text_input("SMTP Password", type="password")
                    sender_email = st.text_input("Sender Email", value=st.session_state["draft_sender"])
                    if st.button("Send RFQ Email via SMTP"):
                        success, message = send_email_via_smtp(
                            smtp_host,
                            int(smtp_port),
                            smtp_username,
                            smtp_password,
                            sender_email,
                            st.session_state["draft_recipient"],
                            st.session_state["draft_subject"],
                            st.session_state["draft_body"],
                        )
                        if success:
                            st.success(message)
                        else:
                            st.error(message)


if __name__ == "__main__":
    main()
