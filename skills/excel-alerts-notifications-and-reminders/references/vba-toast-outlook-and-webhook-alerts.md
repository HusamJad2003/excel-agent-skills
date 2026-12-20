# VBA Toast Banners, Outlook COM Email Digests & Webhook Alerts

Desktop & cloud notification automation — strictly **draft-first**, **anti-spam guarded**, and **zero hardcoded credentials**.

---

## 1. Non-Blocking In-App `Toast` Banner + Safe `OnTime` Timer

Use a flat `Label` (`lblToast`) inside a UserForm or sheet banner instead of interrupting data-entry clerks with blocking `MsgBox` popups:
```vba
Option Explicit
Private mToastTime As Double

Public Sub ShowAlertToast(ByVal msg As String, Optional ByVal isErr As Boolean = False)
    On Error Resume Next
    If mToastTime > 0 Then Application.OnTime mToastTime, "ClearAlertToast", , False
    Application.StatusBar = msg
    With frmMain.lblToast
        .Caption = msg
        .BackColor = IIf(isErr, RGB(254, 242, 242), RGB(236, 253, 245))
        .ForeColor = IIf(isErr, RGB(153, 27, 27), RGB(4, 120, 87))
        .Visible = True
    End With
    mToastTime = Now + TimeValue("00:00:03")
    Application.OnTime mToastTime, "ClearAlertToast"
End Sub

Public Sub ClearAlertToast()
    On Error Resume Next
    frmMain.lblToast.Visible = False
    Application.StatusBar = False
    mToastTime = 0
End Sub
```
- **MANDATORY:** Call `If mToastTime > 0 Then Application.OnTime mToastTime, "ClearAlertToast", , False` inside `Workbook_BeforeClose` so Excel never reopens the workbook 3 seconds later!

---

## 2. Desktop `Outlook COM` Daily Alert Digest (Late-Bound, Draft-First!)

```vba
Option Explicit
Public Sub CreateAlertDigestEmail(ByVal toAddr As String, ByVal subjectTxt As String, ByVal htmlBody As String, Optional ByVal sendNow As Boolean = False)
    Dim olApp As Object, olMail As Object
    On Error GoTo ErrHandler
    If Len(Trim$(toAddr)) = 0 Then Exit Sub

    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    If olApp Is Nothing Then Set olApp = CreateObject("Outlook.Application")
    On Error GoTo ErrHandler
    If olApp Is Nothing Then Err.Raise vbObjectError + 101, , "Outlook not installed/configured."

    Set olMail = olApp.CreateItem(0) ' olMailItem
    With olMail
        .To = toAddr
        .Subject = subjectTxt
        .HTMLBody = htmlBody
        If sendNow Then
            .Send
        Else
            .Display ' SAFE DEFAULT: human reviews before sending!
        End If
    End With
    Exit Sub
ErrHandler:
    MsgBox "Email error " & Err.Number & ": " & Err.Description, vbExclamation
End Sub
```
- **Sender Account Policy Guard:** If Outlook holds multiple accounts, explicitly bind `Set .SendUsingAccount = acc` rather than assuming the default store!
- **Anti-Spam Cooldown:** Stamp `LastAlertSent` date on the row and skip sending if `Date - LastAlertSent < CooldownDays`.

---

## 3. Webhook Alerts (`Teams` / `Slack` / `Telegram` / `WhatsApp` Gateway)

- **Windows VBA (`MSXML2.ServerXMLHTTP.6.0` — read URL/token from `Environ("ALERT_WEBHOOK_URL")` NEVER hardcoded in `.bas`!):**
  ```vba
  Public Sub PostJsonWebhook(ByVal jsonPayload As String)
      Dim url As String, http As Object
      url = Environ$("ALERT_WEBHOOK_URL")
      If Len(url) = 0 Then Exit Sub ' Fail gracefully when unconfigured
      Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
      http.Open "POST", url, False
      http.setRequestHeader "Content-Type", "application/json"
      http.Send jsonPayload
  End Sub
  ```
- **Cloud / Cross-Platform (Recommended over VBA HTTP!):** Trigger **Power Automate** (`Office Scripts` return JSON array of alerts → `Post message in a chat or channel` in **Microsoft Teams**, `Send an email (V2)` in **Outlook**, or HTTP action to **Slack / n8n / WhatsApp Business API**).
- **Security Rule:** Store bot tokens and webhook URLs strictly inside **Power Automate Connections**, **Windows env vars**, or **Google Apps Script Properties** — never inside workbook cells or committed `.bas` files.

---

## 4. Production HTML Digest Table Builder (Outlook COM Safe Draft-First)

Build clean, inline-styled executive HTML tables (Outlook Desktop uses Word's HTML engine — **never use CSS flexbox/grid or `<style>` blocks!**):

```vba
Option Explicit
Public Function BuildOverdueHtmlTable(ByVal lo As ListObject, ByVal colStatus As String, _
                                      ByVal colId As String, ByVal colParty As String, _
                                      ByVal colAmount As String, ByVal colDue As String) As String
    Dim r As ListRow, html As String, cnt As Long, tot As Double
    html = "<div style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#0F172A;'>"
    html = html & "<h3 style='color:#0F766E;margin:0 0 8px 0;'>Daily Action Alerts Digest</h3>"
    html = html & "<table style='border-collapse:collapse;width:100%;font-size:12px;'>"
    html = html & "<tr style='background:#0F172A;color:#FFFFFF;'>" & _
                  "<th style='padding:6px;text-align:left;'>ID</th>" & _
                  "<th style='padding:6px;text-align:left;'>Party</th>" & _
                  "<th style='padding:6px;text-align:right;'>Amount</th>" & _
                  "<th style='padding:6px;text-align:center;'>Due Date</th></tr>"

    For Each r In lo.ListRows
        If UCase$(CStr(r.Range(1, lo.ListColumns(colStatus).Index).Value)) = "OVERDUE" Then
            cnt = cnt + 1
            tot = tot + Val(r.Range(1, lo.ListColumns(colAmount).Index).Value)
            html = html & "<tr style='border-bottom:1px solid #E2E8F0;background:" & _
                   IIf(cnt Mod 2 = 0, "#F8FAFC", "#FFFFFF") & ";'>" & _
                   "<td style='padding:5px;'>" & HtmlEsc(CStr(r.Range(1, lo.ListColumns(colId).Index).Value)) & "</td>" & _
                   "<td style='padding:5px;'>" & HtmlEsc(CStr(r.Range(1, lo.ListColumns(colParty).Index).Value)) & "</td>" & _
                   "<td style='padding:5px;text-align:right;font-weight:bold;color:#B91C1C;'>" & _
                   Format$(Val(r.Range(1, lo.ListColumns(colAmount).Index).Value), "#,##0.00") & "</td>" & _
                   "<td style='padding:5px;text-align:center;'>" & _
                   Format$(r.Range(1, lo.ListColumns(colDue).Index).Value, "yyyy-mm-dd") & "</td></tr>"
        End If
    Next r
    html = html & "</table><p style='margin-top:8px;'><b>Total Overdue:</b> " & cnt & " items (" & Format$(tot, "#,##0.00") & ")</p></div>"
    If cnt = 0 Then BuildOverdueHtmlTable = "" Else BuildOverdueHtmlTable = html
End Function

Private Function HtmlEsc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;"): s = Replace(s, "<", "&lt;"): s = Replace(s, ">", "&gt;")
    HtmlEsc = s
End Function
```
- **Multi-Account Outlook Selector Helper:**
  ```vba
  Public Sub BindOutlookSenderAccount(ByVal olApp As Object, ByVal olMail As Object, ByVal senderEmail As String)
      Dim acc As Object
      For Each acc In olApp.Session.Accounts
          If LCase$(CStr(acc.SmtpAddress)) = LCase$(Trim$(senderEmail)) Then
              Set olMail.SendUsingAccount = acc
              Exit Sub
          End If
      Next acc
      Err.Raise vbObjectError + 102, , "Sender account not found in Outlook: " & senderEmail
  End Sub
  ```

---

## 5. Cross-Platform JSON Payloads (`Teams` / `Slack` / `Telegram` / Power Automate)

### Microsoft Teams Adaptive Card (via Power Automate `Post card in a chat or channel`)
```json
{
  "type": "AdaptiveCard",
  "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
  "version": "1.4",
  "body": [
    { "type": "TextBlock", "text": "Excel Alert Digest — {{company}}", "weight": "Bolder", "size": "Medium", "color": "Attention" },
    { "type": "FactSet", "facts": [
      { "title": "Overdue AR", "value": "{{overdue_count}} invoices ({{overdue_total}})" },
      { "title": "Low Stock", "value": "{{low_stock_count}} SKUs" },
      { "title": "Run Date", "value": "{{iso_date}}" }
    ]}
  ]
}
```
### Slack Incoming Webhook (`ALERT_WEBHOOK_URL`)
```json
{
  "text": "Excel Alert ({{iso_date}}): {{overdue_count}} overdue AR ({{overdue_total}}) | {{low_stock_count}} low-stock SKUs."
}
```
### Telegram Bot API (Power Automate / Python / n8n — token in Secret Store!)
- Endpoint: `POST https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`
- Body: `{"chat_id":"${TELEGRAM_CHAT_ID}","text":"...","parse_mode":"HTML"}`

### Deduplication & Idempotency Rules (Zero Alert Storms!)
1. Compute deterministic **`AlertKey = Sheet & "|" & RecordID & "|" & RuleCode & "|" & YYYYMMDD`**.
2. Log every dispatched alert into **`sys_AlertLog` (`AlertKey | SentAt | Channel | Recipient | Status`)**.
3. Before dispatching, check `WorksheetFunction.CountIf(wsLog.Columns(1), alertKey) = 0` — skip duplicates even if someone refreshes twice!
4. Wrap cloud HTTP webhooks in **exponential backoff** (`2s → 8s → 30s`, max 3 tries) on HTTP `429`/`5xx`, and log failures silently without freezing workbook UI.
5. **Never** run blocking `XMLHTTP` inside `Worksheet_Change` — only from a manual button, `Workbook_Open` (throttled once/day), or scheduled **Power Automate** Cloud Flow (`Recurrence` trigger every morning at `08:00` calling an **Office Script**!).

---

## 6. Reference Chapter Benchmarks (from `5,417` Mined Video Chapters)
- **One-Formula `mailto:` Email Alerts (No VBA):** [`WBHKxZUYn34`](https://www.youtube.com/watch?v=WBHKxZUYn34) (*Leila Gharani*, `1.44M` views, 11 chapters)
- **Import Outlook Emails into Excel via Power Query:** [`apBglZR9W60`](https://www.youtube.com/watch?v=apBglZR9W60) (*Leila Gharani*, `1.23M` views, 10 chapters)
- **Microsoft Planner + Teams Task Alerts & Buckets:** [`nn0S9KPbN84`](https://www.youtube.com/watch?v=nn0S9KPbN84) (*Leila Gharani*, `1.24M` views, 21 chapters)
