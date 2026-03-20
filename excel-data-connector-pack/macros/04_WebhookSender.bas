' ============================================================
' MODULE: WebhookSender
' Excel Data Connector Pack — BabTech
' Version: 1.0.0
' Description: Send Excel data to any webhook endpoint.
'              Supports Zapier, Make (Integromat), n8n,
'              Slack incoming webhooks, and custom REST webhooks.
'              Sends a single row, a selection, or an entire table.
' ============================================================
'
' SETUP:
'   1. Tools > References > Microsoft XML, v6.0 (MSXML2)
'   2. Create a "Webhook_Config" sheet (see CreateWebhookConfigSheet)
'   3. OR call the macros directly with URL parameters
'
' USAGE:
'   - Call SendSelectedRowToWebhook() — sends the selected row
'   - Call SendTableToWebhook()       — sends entire table (batched)
'   - Call TestWebhook()              — sends a test ping
'   - Call CreateWebhookConfigSheet() — scaffolds the config sheet
'
' ============================================================

Option Explicit

' ── PUBLIC: Create a Webhook Config sheet ───────────────────
Public Sub CreateWebhookConfigSheet()
    Dim ws As Worksheet
    Set ws = EnsureSheet("Webhook_Config")
    ws.Cells.Clear

    ws.Range("A1").Value = "Setting"
    ws.Range("B1").Value = "Value"
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = RGB(68, 114, 196)
    ws.Rows(1).Font.Color = RGB(255, 255, 255)

    ws.Range("A2").Value = "Webhook URL"
    ws.Range("B2").Value = "https://hooks.zapier.com/hooks/catch/YOUR_ID/..."

    ws.Range("A3").Value = "Auth Header Name"
    ws.Range("B3").Value = ""  ' e.g. "x-webhook-secret" or leave blank

    ws.Range("A4").Value = "Auth Header Value"
    ws.Range("B4").Value = ""

    ws.Range("A5").Value = "Data Sheet"
    ws.Range("B5").Value = "Sheet1"  ' Which sheet holds the data

    ws.Range("A6").Value = "Batch Size"
    ws.Range("B6").Value = 10  ' Records per request (use 1 for Zapier)

    ws.Range("A7").Value = "Wrap Key"
    ws.Range("B7").Value = ""  ' e.g. "records" wraps as {"records": [...]}

    ws.Range("A8").Value = "Send Mode"
    ws.Range("B8").Value = "rows"  ' "rows" = array, "table" = one object with all data

    ws.Columns.AutoFit
    MsgBox "Webhook_Config sheet created!" & vbCrLf & _
           "Fill in your webhook URL and settings, then run SendTableToWebhook.", _
           vbInformation, "Config Created"
End Sub

' ── PUBLIC: Send currently selected row ─────────────────────
Public Sub SendSelectedRowToWebhook(Optional webhookUrl As String = "")
    Dim url As String
    If webhookUrl <> "" Then
        url = webhookUrl
    Else
        url = GetConfigValue("Webhook URL")
    End If
    If url = "" Or InStr(url, "http") = 0 Then
        url = InputBox("Enter Webhook URL:", "Send Row to Webhook")
        If url = "" Then Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim selectedRow As Long : selectedRow = Selection.Row
    If selectedRow <= 1 Then
        MsgBox "Select a data row (not the header row 1).", vbExclamation
        Exit Sub
    End If

    Dim json As String
    json = RowToJson(ws, selectedRow)

    Dim result As String
    result = HttpPost(url, json, GetConfigValue("Auth Header Name"), GetConfigValue("Auth Header Value"))

    MsgBox "Row " & selectedRow & " sent!" & vbCrLf & _
           "Response: " & Left(result, 200), vbInformation, "Webhook Sent"
End Sub

' ── PUBLIC: Send entire table to webhook ────────────────────
Public Sub SendTableToWebhook(Optional webhookUrl As String = "", Optional dataSheetName As String = "")
    Dim url As String
    If webhookUrl <> "" Then
        url = webhookUrl
    Else
        url = GetConfigValue("Webhook URL")
    End If
    If url = "" Or InStr(url, "http") = 0 Then
        url = InputBox("Webhook URL:", "Send Table")
        If url = "" Then Exit Sub
    End If

    Dim sheetName As String
    If dataSheetName <> "" Then
        sheetName = dataSheetName
    Else
        sheetName = GetConfigValue("Data Sheet")
    End If
    If sheetName = "" Then sheetName = ActiveSheet.Name

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Sheet '" & sheetName & "' not found.", vbExclamation
        Exit Sub
    End If

    ' Determine table bounds
    Dim lastRow As Long : lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim lastCol As Long : lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    If lastRow <= 1 Then
        MsgBox "No data rows found (only a header or empty sheet).", vbExclamation
        Exit Sub
    End If

    ' Get batch size
    Dim batchSize As Long
    Dim bsStr As String : bsStr = GetConfigValue("Batch Size")
    batchSize = IIf(IsNumeric(bsStr) And CLng(bsStr) > 0, CLng(bsStr), 1)

    Dim wrapKey As String : wrapKey = GetConfigValue("Wrap Key")
    Dim sendMode As String : sendMode = LCase(GetConfigValue("Send Mode"))
    If sendMode = "" Then sendMode = "rows"

    Dim authName  As String : authName  = GetConfigValue("Auth Header Name")
    Dim authValue As String : authValue = GetConfigValue("Auth Header Value")

    ' Build header list
    Dim headers() As String
    ReDim headers(1 To lastCol)
    Dim c As Long
    For c = 1 To lastCol
        headers(c) = ws.Cells(1, c).Value
    Next c

    Dim sent As Long : sent = 0
    Dim errors As Long : errors = 0
    Dim rowIdx As Long : rowIdx = 2

    Application.StatusBar = "Sending data to webhook..."

    Do While rowIdx <= lastRow
        ' Build a batch
        Dim batchEnd As Long : batchEnd = Application.Min(rowIdx + batchSize - 1, lastRow)

        Dim payload As String
        If sendMode = "table" Then
            payload = TableRangeToJson(ws, rowIdx, batchEnd, lastCol, headers, wrapKey)
        Else
            ' Array of row objects
            payload = RowsToJsonArray(ws, rowIdx, batchEnd, lastCol, headers, wrapKey)
        End If

        Dim result As String
        result = HttpPost(url, payload, authName, authValue)

        ' Basic success check
        If result <> "" And (InStr(result, "error") = 0 Or InStr(result, "success") > 0 Or _
           InStr(result, "id") > 0 Or Len(result) < 50) Then
            sent = sent + (batchEnd - rowIdx + 1)
        Else
            errors = errors + 1
        End If

        rowIdx = batchEnd + 1
        Application.StatusBar = "Sent " & sent & " rows..."
    Loop

    Application.StatusBar = False

    MsgBox "Done!" & vbCrLf & _
           "Sent: " & sent & " rows" & vbCrLf & _
           "Errors: " & errors & " batches", _
           vbInformation, "Webhook Complete"
End Sub

' ── PUBLIC: Send a test ping ─────────────────────────────────
Public Sub TestWebhook(Optional webhookUrl As String = "")
    Dim url As String
    If webhookUrl <> "" Then
        url = webhookUrl
    Else
        url = GetConfigValue("Webhook URL")
        If url = "" Or InStr(url, "http") = 0 Then
            url = InputBox("Webhook URL to test:", "Test Webhook")
            If url = "" Then Exit Sub
        End If
    End If

    Dim testPayload As String
    testPayload = "{""source"":""Excel Data Connector Pack"",""test"":true,""timestamp"":""" & _
                  Format(Now(), "yyyy-mm-dd hh:mm:ss") & """}"

    Dim result As String
    result = HttpPost(url, testPayload, GetConfigValue("Auth Header Name"), GetConfigValue("Auth Header Value"))

    MsgBox "Test ping sent!" & vbCrLf & vbCrLf & _
           "URL: " & url & vbCrLf & _
           "Response: " & Left(result, 300), _
           vbInformation, "Webhook Test"
End Sub

' ── JSON Builders ─────────────────────────────────────────────
' Single row → JSON object
Private Function RowToJson(ws As Worksheet, rowIdx As Long) As String
    Dim lastCol As Long : lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim json As String : json = "{"
    Dim c As Long : c = 1
    Dim first As Boolean : first = True

    For c = 1 To lastCol
        Dim hdr As String : hdr = ws.Cells(1, c).Value
        If hdr = "" Then hdr = "col" & c
        Dim val As String : val = CStr(ws.Cells(rowIdx, c).Value)
        If Not first Then json = json & ","
        json = json & """" & EscapeJson(hdr) & """:"
        If IsNumeric(ws.Cells(rowIdx, c).Value) And ws.Cells(rowIdx, c).Value <> "" Then
            json = json & ws.Cells(rowIdx, c).Value
        Else
            json = json & """" & EscapeJson(val) & """"
        End If
        first = False
    Next c
    json = json & "}"
    RowToJson = json
End Function

' Multiple rows → JSON array of objects
Private Function RowsToJsonArray(ws As Worksheet, startRow As Long, endRow As Long, _
                                  lastCol As Long, headers() As String, wrapKey As String) As String
    Dim arr As String : arr = "["
    Dim r As Long
    For r = startRow To endRow
        If r > startRow Then arr = arr & ","
        arr = arr & RowToJsonWithHeaders(ws, r, lastCol, headers)
    Next r
    arr = arr & "]"

    If wrapKey <> "" Then
        RowsToJsonArray = "{""" & EscapeJson(wrapKey) & """:" & arr & "}"
    Else
        RowsToJsonArray = arr
    End If
End Function

Private Function RowToJsonWithHeaders(ws As Worksheet, rowIdx As Long, lastCol As Long, headers() As String) As String
    Dim json As String : json = "{"
    Dim c As Long
    For c = 1 To lastCol
        Dim hdr As String : hdr = headers(c)
        If hdr = "" Then hdr = "col" & c
        If c > 1 Then json = json & ","
        json = json & """" & EscapeJson(hdr) & """:"
        If IsNumeric(ws.Cells(rowIdx, c).Value) And ws.Cells(rowIdx, c).Value <> "" Then
            json = json & ws.Cells(rowIdx, c).Value
        Else
            json = json & """" & EscapeJson(CStr(ws.Cells(rowIdx, c).Value)) & """"
        End If
    Next c
    json = json & "}"
    RowToJsonWithHeaders = json
End Function

' Table → one big JSON object (flat mode)
Private Function TableRangeToJson(ws As Worksheet, startRow As Long, endRow As Long, _
                                   lastCol As Long, headers() As String, wrapKey As String) As String
    Dim rows As String : rows = "["
    Dim r As Long
    For r = startRow To endRow
        If r > startRow Then rows = rows & ","
        rows = rows & RowToJsonWithHeaders(ws, r, lastCol, headers)
    Next r
    rows = rows & "]"

    Dim obj As String
    obj = "{""rows"":" & rows & ",""count"":" & (endRow - startRow + 1) & "}"
    If wrapKey <> "" Then
        TableRangeToJson = "{""" & EscapeJson(wrapKey) & """:" & obj & "}"
    Else
        TableRangeToJson = obj
    End If
End Function

' ── Config helpers ────────────────────────────────────────────
Private Function GetConfigValue(key As String) As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Webhook_Config")
    On Error GoTo 0
    If ws Is Nothing Then GetConfigValue = "" : Exit Function

    Dim i As Long : i = 2
    Do While ws.Cells(i, 1).Value <> ""
        If LCase(Trim(ws.Cells(i, 1).Value)) = LCase(Trim(key)) Then
            GetConfigValue = CStr(ws.Cells(i, 2).Value)
            Exit Function
        End If
        i = i + 1
    Loop
    GetConfigValue = ""
End Function

' ── HTTP ─────────────────────────────────────────────────────
Private Function HttpPost(url As String, body As String, authHeaderName As String, authHeaderValue As String) As String
    Dim xhr As Object
    Set xhr = CreateObject("MSXML2.XMLHTTP.6.0")
    xhr.Open "POST", url, False
    xhr.setRequestHeader "Content-Type", "application/json"
    xhr.setRequestHeader "Accept", "application/json"
    If authHeaderName <> "" Then
        xhr.setRequestHeader authHeaderName, authHeaderValue
    End If
    xhr.Send body
    HttpPost = xhr.responseText
End Function

Private Function EscapeJson(s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCr, "\r")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    EscapeJson = s
End Function

Private Function EnsureSheet(name As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(name)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = name
    End If
    Set EnsureSheet = ws
End Function
