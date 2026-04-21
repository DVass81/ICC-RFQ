# RFQ Builder

A beginner-friendly Streamlit app for building supplier RFQ email drafts, saving RFQ history, importing suppliers, and sending emails from one place.

## What It Does

- Organizes suppliers by type: `materials` or `services`
- Filters suppliers by sub-category such as `bronze`, `copper`, `mica`, `weld`, `keyway`, and `machining`
- Collects RFQ job details in a form
- Includes a steel-tube-style rough-stock calculator
- Generates a prefilled email draft for the selected supplier
- Opens the draft in your default email app with a `mailto:` link
- Opens or sends the draft through Outlook desktop on Windows
- Supports direct SMTP sending from inside the app
- Lets you add suppliers from the UI
- Imports suppliers from Excel desktop or CSV without extra Python data packages
- Adds an `ERP Lookup` tab for part-to-vendor searching and ERP export imports
- Saves RFQs and reloads them later from history
- Tracks part number, revision, process scope, quote status, follow-up date, quoted price, and lead time
- Includes an attachment checklist for prints, specs, photos, and terms

## Project Files

- `app.py`: Main Streamlit app
- `data/suppliers.json`: Sample supplier list
- `data/erp_lookup.json`: Starter ERP-style part/vendor lookup data
- `requirements.txt`: Python dependencies

## How To Run Locally

1. Open a terminal in this folder.
2. Install dependencies:

```powershell
pip install -r requirements.txt
```

3. Start the app:

```powershell
streamlit run app.py
```

## How To Edit Suppliers

You now have two ways to manage suppliers:

1. Use the `Manage Suppliers` tab inside the app.
2. Edit `data/suppliers.json` directly and add more supplier objects using the same pattern:

```json
{
  "name": "Example Supplier",
  "type": "materials",
  "subcategories": ["bronze", "copper"],
  "contact_name": "Jane Doe",
  "email": "quotes@example.com"
}
```

## Import Supplier Files

Use the `Manage Suppliers` tab to upload `.xlsx`, `.xls`, or `.csv` files.

Recommended columns:

- `name`
- `type`
- `subcategories`
- `contact_name`
- `email`
- `location`
- `work_phone`
- `cell_phone`
- `notes`

The importer will try to map flexible column names and will update matching suppliers when the `name` and `email` match an existing record.

- `.csv` works anywhere
- `.xlsx` works locally and on Streamlit Cloud
- legacy `.xls` still uses Excel desktop on Windows

## ERP Part / Vendor Lookup

Use the `ERP Lookup` tab to search part numbers against approved or known vendors.

You can:

- search by part number, revision, vendor, description, or notes
- import `.csv`, `.xlsx`, or `.xls` ERP exports
- add a single lookup row manually
- review part details and vendor details side by side

Recommended ERP import columns:

- `part_number`
- `revision`
- `description`
- `vendor_name`
- `vendor_code`
- `status`
- `lead_time`
- `last_price`
- `notes`

The ERP importer accepts flexible column names such as `part`, `item_number`, `vendor`, `supplier`, `rev`, and `desc`. Existing ERP lookup records are updated when the `part number + revision + vendor name` match.

## Streamlit Cloud

This app can be deployed to Streamlit Cloud, but a few desktop-only features behave differently:

- `.csv` and `.xlsx` imports work in the cloud
- legacy `.xls` imports require Windows Excel desktop and should be converted to `.xlsx` or `.csv`
- `mailto:` links still work in the browser
- Outlook desktop draft/send do not work in Streamlit Cloud
- Outlook mailbox search in the `Outlook Search` tab can work in the cloud through Microsoft Graph

Streamlit Cloud cannot access your local Outlook application, so cloud mailbox search uses Microsoft Graph instead of Outlook desktop automation.

### Microsoft Graph Setup

To use mailbox search in Streamlit Cloud:

1. Register a Microsoft Entra app.
2. Add a web redirect URI that matches your deployed Streamlit app URL.
3. Grant delegated Microsoft Graph permission `Mail.Read`.
4. Create a client secret.
5. Add these secrets in Streamlit Cloud:

```toml
MS_TENANT_ID = "your-tenant-id"
MS_CLIENT_ID = "your-app-client-id"
MS_CLIENT_SECRET = "your-app-client-secret"
MS_REDIRECT_URI = "https://your-app-name.streamlit.app/"
```

A starter template is included in [.streamlit/secrets-example.toml](C:/Users/Daniel-Vass/OneDrive%20-%20Industrial%20Commutator%20Corporation,%20Inc/Desktop/RFQ%20Build%20Try/.streamlit/secrets-example.toml:1).

The app uses Microsoft sign-in from the `Outlook Search` tab, then searches messages by subject with Microsoft Graph and surfaces senders, body previews, and attachment names.

## RFQ History

Use the `Save RFQ` button after generating a draft. Saved RFQs appear in the `RFQ History` tab, where you can:

- reload them into the form
- filter by quote status
- search by RFQ number, supplier, part number, or job
- update quote status, follow-up date, quoted price, and lead time

## Good Next Features

- Export RFQs to PDF
- Add real file attachments to Outlook sends
- Add pricing comparison between suppliers for the same part
- Add a supplier scorecard for lead time, price, and quality notes
- Connect supplier data to a shared database or internal file

## Sending Email

There are two send paths:

1. Use `Open in your default email app` if you want Outlook or your default mail client to open a draft.
2. Use `Open Outlook Draft` or `Send Through Outlook Now` if Outlook desktop is installed on your Windows machine.
3. Use the `Send directly` SMTP section if you have valid SMTP credentials.

For many Microsoft 365 environments, the SMTP host is often `smtp.office365.com` and the port is often `587`, but your company IT settings may differ.

## Learning Path

If you are new to this stack, this is a good order:

1. Learn how `streamlit run app.py` turns Python into a web app.
2. Learn how `st.form`, `st.selectbox`, and `st.text_area` work in `app.py`.
3. Learn how JSON data from `data/suppliers.json` drives the dropdowns.
4. Learn how small helper functions keep the code readable.
