---
name: excel-alerts-notifications-and-reminders
description: Excel Alert Center bell badge, expiry/overdue alerts, Toast, Outlook COM & webhook notifications.
---

# Excel Alerts, Notifications & Reminder Systems

End-to-end alerting for Excel business systems: **no-VBA Notification Bell `🔔 (N)` center**, **overdue/expiry/low-stock queues**, **UserForm Toast banners**, **Outlook COM email digests**, and **Teams/Slack/Telegram/WhatsApp webhook bridges**.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Building a centralized **Alerts / Notifications** tab for AR/AP overdue invoices, stock reorder points, expiring contracts/visas/licenses, unbalanced journals, or missing data-entry rows.
- Adding UserForm `Toast` banners, automated desktop **Outlook COM** email reminders, or **Power Automate / Webhook** pushes.

## Hard Engineering & Safety Guards
- **ALWAYS** keep notification badges **dynamic** (formula counts + `HYPERLINK` jump-to-row), default email macros to **`.Display` (draft preview)** before `.Send`, and keep webhook tokens **OUT of cells/code** (use env vars / secure prompt / Power Automate connectors).
- **ALWAYS** guard against duplicate reminder spam (track `LastNotifiedDate` + `CooldownDays`) and restore `Application.StatusBar = False` / cancel pending `Application.OnTime` timers on workbook close!
- **NEVER** hardcode API keys/bot tokens in `.bas` files, rely on color alone for critical alerts, or use volatile `NOW()` loops.
- **Verify:** Test 0-alert clean state, threshold flip (`30d → 7d → EXPIRED`), `OnTime` cancel on close, and draft email recipient check.

## Full Reference
- [no-vba-bell-center-and-expiry-alerts.md](./references/no-vba-bell-center-and-expiry-alerts.md) — No-VBA Bell badge `🔔 (N)`, `Alerts` tab, `FILTER` priority queue, AR/AP/HR/Stock rules & `HYPERLINK` jumps.
- [vba-toast-outlook-and-webhook-alerts.md](./references/vba-toast-outlook-and-webhook-alerts.md) — `ShowToast` + `OnTime`, `Outlook COM` digest macro, `XMLHTTP` Teams/Slack/Telegram webhook & Power Automate.
