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
