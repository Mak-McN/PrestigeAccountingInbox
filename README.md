# PrestigeAccountingInbox (Archived)

**Status: Abandoned.** This project isn't going to work, so it's being archived.

## What this was

An attempt to script exporting emails (originally from a specific Collections
subfolder, later simplified to just the Inbox) out of a mailbox using
PowerShell and Microsoft Graph, so the data could be pulled into a CSV
without manually digging through Outlook.

## Why it was abandoned

The mailboxes involved live in two separate Microsoft 365 tenants/domains
(CounselFi and Prestige). Reading across tenants like this isn't a simple
matter of passing a different account or mailbox parameter — it runs into
cross-tenant/cross-domain authentication limitations that made this approach
impractical.
