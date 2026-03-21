' ============================================================
' MODULE: GoogleSheetsConnector
' Excel Data Connector Pack — BabTech
' Version: 1.1.0
' Description: Read from and write to Google Sheets via the
'              Google Sheets API v4. Uses OAuth2 service account
'              (API key for read-only, or service account JWT for
'              read-write access).
'
' SETUP:
'   1. Tools > References > Microsoft XML, v6.0 (MSXML2)
'   2. Go to console.cloud.google.com → Create project
'   3. Enable "Google Sheets API"
'   4. Create API key (read-only) OR service account (read-write)
'   5. Share your Google Sheet with the service account email
'   6. Set GOOGLE_API_KEY below (read-only) or call
'      SetGoogleAuth() with your OAuth2 bearer token (read-write)
'
' QUICK READ (API key, no auth needed for public sheets):
'   Call FetchGoogleSheet("YOUR_SPREADSHEET_ID", "Sheet1")
'
' WRITE (requires OAuth2 bearer token):
'   Call SetGoogleAuth("ya29.a0...")
'   Call PushToGoogleSheet("YOUR_SPREADSHEET_ID", "Sheet1")
'
' ============================================================

Option Explicit

' ── CONFIG ──────────────────────────────────────────────────
Private Const CONFIG_SHEET      As String = "GSheets_Config"
Private Const OUTPUT_SHEET      As String = "GSheets_Data"
Private Const API_BASE          As String = "https://sheets.googleapis.com/v4/spreadsheets"
' ────────────────────────────────────────────────────────────

Private g_ApiKey    As String
Private g_BearerToken As String

' ── PUBLIC: Set credentials ─────────────────────────────────
Public Sub SetGoogleApiKey(apiKey As String)
    g_ApiKey = apiKey
End Sub

Public Sub SetGoogleAuth(bearerToken As String)
    g_BearerToken = bearerToken
End Sub

' ── PRIVATE: Resolve API key (config sheet > runtime) ───────
Private Function GetApiKey() As String
    If g_ApiKey <> "" Then GetApiKey = g_ApiKey : Exit Function
    On Error Resume Next
    Dim v As String
    v = ThisWorkbook.Sheets(CONFIG_SHEET).Range("B2").Value
    On Error GoTo 0
    If v <> "" Then GetApiKey = v : Exit Function
    GetApiKey = ""
End Function

Private Function GetBearerToken() As String
    If g_BearerToken <> "" Then GetBearerToken = g_BearerToken : Exit Function
    On Error Resume Next
    Dim v As String
    v = ThisWorkbook.Sheets(CONFIG_SHEET).Range("B3").Value
    On Error GoTo 0
    GetBearerToken = v
End Function

Private Function GetSpreadsheetId() As String
    On Error Resume Next
    Dim v As String
    v = ThisWorkbook.Sheets(CONFIG_SHEET).Range("B4").Value
    On Error GoTo 0
    GetSpreadsheetId = v
End Function

' ── PUBLIC: Create the config sheet ─────────────────────────
Public Sub CreateGoogleSheetsConfigSheet()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(CONFIG_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.Name = CONFIG_SHEET
    End If

    ws.Cells.Clear

    ' Title
    With ws.Range("A1")
        .Value = "Google Sheets Connector — Configuration"
        .Font.Bold = True
        .Font.Size = 13
    End With

    ' Labels
    Dim labels As Variant
    labels = Array( _
        Array("A3", "Setting"), _
        Array("B3", "Value"), _
        Array("A4", "API Key (read-only)"), _
        Array("B4", "(paste your API key here)"), _
        Array("A5", "Bearer Token (read-write)"), _
        Array("B5", "(paste OAuth2 token here)"), _
        Array("A6", "Spreadsheet ID"), _
        Array("B6", "(paste spreadsheet ID here)"), _
        Array("A7", "Default Sheet Name"), _
        Array("B7", "Sheet1") _
    )

    Dim i As Integer
    For i = 0 To UBound(labels)
        ws.Range(labels(i)(0)).Value = labels(i)(1)
    Next i

    ' Format header row
    With ws.Range("A3:B3")
        .Font.Bold = True
        .Interior.Color = RGB(66, 133, 244)  ' Google blue
        .Font.Color = RGB(255, 255, 255)
    End With

    ws.Columns("A:B").AutoFit

    ' Instructions
    ws.Range("A9").Value = "HOW TO GET YOUR SPREADSHEET ID:"
    ws.Range("A9").Font.Bold = True
    ws.Range("A10").Value = "Open your Google Sheet in a browser."
    ws.Range("A11").Value = "The URL looks like: https://docs.google.com/spreadsheets/d/SPREADSHEET_ID/edit"
    ws.Range("A12").Value = "Copy the long string between /d/ and /edit — that's your Spreadsheet ID."
    ws.Range("A14").Value = "HOW TO GET AN API KEY (read-only):"
    ws.Range("A14").Font.Bold = True
    ws.Range("A15").Value = "1. Go to console.cloud.google.com"
    ws.Range("A16").Value = "2. Create a project → Enable 'Google Sheets API'"
    ws.Range("A17").Value = "3. Credentials → Create credentials → API Key"
    ws.Range("A18").Value = "4. Your sheet must be shared as 'Anyone with the link can view'"

    ws.Range("A1:B18").Columns.AutoFit

    MsgBox "Config sheet created! Fill in your API Key and Spreadsheet ID, then run FetchGoogleSheet.", _
           vbInformation, "Google Sheets Config"
End Sub

' ── PUBLIC: Fetch Google Sheet to Excel ─────────────────────
Public Sub FetchGoogleSheet( _
    Optional spreadsheetId As String = "", _
    Optional sheetName     As String = "", _
    Optional outputSheet   As String = "" _
)
    ' Resolve parameters
    If spreadsheetId = "" Then spreadsheetId = GetSpreadsheetId()
    If spreadsheetId = "" Then
        spreadsheetId = InputBox("Enter your Google Spreadsheet ID:", "Google Sheets")
        If spreadsheetId = "" Then Exit Sub
    End If

    If sheetName = "" Then
        On Error Resume Next
        Dim cfgSheet As String
        cfgSheet = ThisWorkbook.Sheets(CONFIG_SHEET).Range("B7").Value
        On Error GoTo 0
        If cfgSheet = "" Then cfgSheet = "Sheet1"
        sheetName = InputBox("Sheet tab name to fetch:", "Sheet Name", cfgSheet)
        If sheetName = "" Then Exit Sub
    End If

    If outputSheet = "" Then outputSheet = OUTPUT_SHEET

    Dim apiKey As String : apiKey = GetApiKey()
    Dim token  As String : token  = GetBearerToken()

    If apiKey = "" And token = "" Then
        MsgBox "No API key or bearer token configured." & vbCrLf & _
               "Run CreateGoogleSheetsConfigSheet and fill in your credentials.", _
               vbExclamation, "Auth Missing"
        Exit Sub
    End If

    ' Build range URL — fetch all data from the sheet
    Dim rangeStr As String
    rangeStr = sheetName & "!A1:ZZ"

    Dim url As String
    url = API_BASE & "/" & spreadsheetId & "/values/" & _
          Application.WorksheetFunction.EncodeURL(rangeStr)

    If apiKey <> "" Then
        url = url & "?key=" & apiKey
    End If

    ' HTTP request
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "GET", url, False
    If token <> "" Then
        http.setRequestHeader "Authorization", "Bearer " & token
    End If
    http.setRequestHeader "Accept", "application/json"

    On Error GoTo HttpErr
    http.send

    If http.Status <> 200 Then
        MsgBox "API Error " & http.Status & ": " & http.statusText & vbCrLf & _
               Left(http.responseText, 500), vbCritical, "Google Sheets Error"
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = EnsureOutputSheet(outputSheet)
    ws.Cells.Clear

    Dim rowCount As Long
    rowCount = ParseValueRangeToSheet(http.responseText, ws)

    MsgBox "Done! Imported " & rowCount & " rows from Google Sheets → '" & outputSheet & "'.", _
           vbInformation, "Google Sheets Fetch Complete"
    Exit Sub

HttpErr:
    MsgBox "Network error: " & Err.Description, vbCritical, "Connection Error"
End Sub

' ── PUBLIC: Push Excel table to Google Sheet ─────────────────
Public Sub PushToGoogleSheet( _
    Optional spreadsheetId As String = "", _
    Optional sheetName     As String = "", _
    Optional sourceSheet   As String = "", _
    Optional clearFirst     As Boolean = True _
)
    Dim token As String : token = GetBearerToken()
    If token = "" Then
        MsgBox "Write access requires a bearer token." & vbCrLf & _
               "Set it in the Config sheet (row 5) or call SetGoogleAuth().", _
               vbExclamation, "Auth Missing"
        Exit Sub
    End If

    If spreadsheetId = "" Then spreadsheetId = GetSpreadsheetId()
    If spreadsheetId = "" Then
        spreadsheetId = InputBox("Google Spreadsheet ID:", "Push to Google Sheets")
        If spreadsheetId = "" Then Exit Sub
    End If

    If sheetName = "" Then sheetName = "Sheet1"

    ' Find source data
    Dim srcWs As Worksheet
    If sourceSheet <> "" Then
        On Error Resume Next
        Set srcWs = ThisWorkbook.Sheets(sourceSheet)
        On Error GoTo 0
    End If
    If srcWs Is Nothing Then
        Set srcWs = ActiveSheet
    End If

    Dim lastRow As Long : lastRow = srcWs.Cells(srcWs.Rows.Count, 1).End(xlUp).Row
    Dim lastCol As Long : lastCol = srcWs.Cells(1, srcWs.Columns.Count).End(xlToLeft).Column

    If lastRow < 1 Or lastCol < 1 Then
        MsgBox "No data found in the source sheet.", vbExclamation
        Exit Sub
    End If

    ' Build values JSON array
    Dim valuesJson As String
    valuesJson = BuildValuesJson(srcWs, 1, lastRow, 1, lastCol)

    ' Clear sheet first (optional)
    If clearFirst Then
        Dim clearUrl As String
        clearUrl = API_BASE & "/" & spreadsheetId & "/values/" & _
                   Application.WorksheetFunction.EncodeURL(sheetName & "!A1:ZZ") & ":clear"
        Dim clearHttp As Object
        Set clearHttp = CreateObject("MSXML2.XMLHTTP.6.0")
        clearHttp.Open "POST", clearUrl, False
        clearHttp.setRequestHeader "Authorization", "Bearer " & token
        clearHttp.setRequestHeader "Content-Type", "application/json"
        clearHttp.send "{}"
    End If

    ' Write values
    Dim writeUrl As String
    writeUrl = API_BASE & "/" & spreadsheetId & "/values/" & _
               Application.WorksheetFunction.EncodeURL(sheetName & "!A1") & _
               "?valueInputOption=USER_ENTERED"

    Dim writeHttp As Object
    Set writeHttp = CreateObject("MSXML2.XMLHTTP.6.0")
    writeHttp.Open "PUT", writeUrl, False
    writeHttp.setRequestHeader "Authorization", "Bearer " & token
    writeHttp.setRequestHeader "Content-Type", "application/json"

    Dim payload As String
    payload = "{""range"":""" & sheetName & "!A1"",""majorDimension"":""ROWS"",""values"":" & valuesJson & "}"

    On Error GoTo WriteErr
    writeHttp.send payload

    If writeHttp.Status = 200 Then
        MsgBox "Done! Pushed " & lastRow & " rows to Google Sheets.", _
               vbInformation, "Push Complete"
    Else
        MsgBox "Write error " & writeHttp.Status & ": " & Left(writeHttp.responseText, 400), _
               vbCritical, "Google Sheets Write Error"
    End If
    Exit Sub

WriteErr:
    MsgBox "Write error: " & Err.Description, vbCritical, "Connection Error"
End Sub

' ── PRIVATE: Build JSON values array from sheet range ────────
Private Function BuildValuesJson(ws As Worksheet, r1 As Long, r2 As Long, c1 As Long, c2 As Long) As String
    Dim rows() As String
    ReDim rows(r1 To r2)
    Dim r As Long, c As Long

    For r = r1 To r2
        Dim cols() As String
        ReDim cols(c1 To c2)
        For c = c1 To c2
            Dim cellVal As String
            cellVal = CStr(ws.Cells(r, c).Value)
            ' Escape JSON string
            cellVal = Replace(cellVal, "\", "\\")
            cellVal = Replace(cellVal, """", "\""")
            cellVal = Replace(cellVal, Chr(10), "\n")
            cellVal = Replace(cellVal, Chr(13), "\r")
            cols(c) = """" & cellVal & """"
        Next c
        rows(r) = "[" & Join(cols, ",") & "]"
    Next r
    BuildValuesJson = "[" & Join(rows, ",") & "]"
End Function

' ── PRIVATE: Parse Google Sheets API values response ─────────
Private Function ParseValueRangeToSheet(json As String, ws As Worksheet) As Long
    ' Response format:
    '   { "range": "...", "majorDimension": "ROWS", "values": [[...],[...],...] }
    ' We do a lightweight parse — find "values": [[ and extract rows

    Dim valuesStart As Long
    valuesStart = InStr(json, """values"":")
    If valuesStart = 0 Then
        ws.Range("A1").Value = "(No data returned)"
        ParseValueRangeToSheet = 0
        Exit Function
    End If

    ' Find outer array start
    Dim arrayStart As Long
    arrayStart = InStr(valuesStart, json, "[")
    If arrayStart = 0 Then
        ParseValueRangeToSheet = 0
        Exit Function
    End If

    Dim rowNum As Long : rowNum = 1
    Dim pos    As Long : pos = arrayStart + 1  ' skip outer [

    Do While pos <= Len(json)
        ' Skip whitespace
        Do While pos <= Len(json) And (Mid(json, pos, 1) = " " Or Mid(json, pos, 1) = Chr(10) Or Mid(json, pos, 1) = Chr(13))
            pos = pos + 1
        Loop

        If Mid(json, pos, 1) = "]" Then Exit Do  ' end of outer array

        If Mid(json, pos, 1) = "[" Then
            ' Start of a row array — extract until matching ]
            Dim rowStart As Long : rowStart = pos + 1
            Dim rowEnd   As Long : rowEnd = FindMatchingBracket(json, pos, "[", "]")
            If rowEnd = 0 Then Exit Do

            Dim rowContent As String
            rowContent = Mid(json, rowStart, rowEnd - rowStart)

            ' Parse cells from row
            Dim colNum As Long : colNum = 1
            Dim cellStart As Long
            Dim cellEnd   As Long
            Dim cellPos   As Long : cellPos = 1

            Do While cellPos <= Len(rowContent)
                ' Skip whitespace + comma
                Do While cellPos <= Len(rowContent) And (Mid(rowContent, cellPos, 1) = "," Or _
                    Mid(rowContent, cellPos, 1) = " " Or Mid(rowContent, cellPos, 1) = Chr(10))
                    cellPos = cellPos + 1
                Loop

                If cellPos > Len(rowContent) Then Exit Do

                Dim ch As String : ch = Mid(rowContent, cellPos, 1)
                Dim cellValue As String

                If ch = """" Then
                    ' Quoted string
                    cellStart = cellPos + 1
                    cellEnd = FindClosingQuote(rowContent, cellStart)
                    cellValue = Mid(rowContent, cellStart, cellEnd - cellStart)
                    cellValue = Replace(cellValue, "\""", """")
                    cellValue = Replace(cellValue, "\\", "\")
                    cellValue = Replace(cellValue, "\n", Chr(10))
                    cellPos = cellEnd + 1
                Else
                    ' Number or null — read until , or ]
                    cellStart = cellPos
                    Do While cellPos <= Len(rowContent) And _
                              Mid(rowContent, cellPos, 1) <> "," And _
                              Mid(rowContent, cellPos, 1) <> "]"
                        cellPos = cellPos + 1
                    Loop
                    cellValue = Trim(Mid(rowContent, cellStart, cellPos - cellStart))
                    If cellValue = "null" Then cellValue = ""
                End If

                ws.Cells(rowNum, colNum).Value = cellValue
                colNum = colNum + 1
            Loop

            rowNum = rowNum + 1
            pos = rowEnd + 1
        Else
            pos = pos + 1
        End If
    Loop

    ' Auto-format header row
    If rowNum > 1 Then
        With ws.Rows(1)
            .Font.Bold = True
            .Interior.Color = RGB(66, 133, 244)
            .Font.Color = RGB(255, 255, 255)
        End With
        ws.Columns("A:Z").AutoFit
    End If

    ParseValueRangeToSheet = rowNum - 1
End Function

' ── PRIVATE: Find matching bracket position ──────────────────
Private Function FindMatchingBracket(s As String, startPos As Long, openChar As String, closeChar As String) As Long
    Dim depth As Integer : depth = 0
    Dim i As Long
    For i = startPos To Len(s)
        Dim c As String : c = Mid(s, i, 1)
        If c = openChar  Then depth = depth + 1
        If c = closeChar Then
            depth = depth - 1
            If depth = 0 Then
                FindMatchingBracket = i
                Exit Function
            End If
        End If
    Next i
    FindMatchingBracket = 0
End Function

' ── PRIVATE: Find closing quote (handles escaped quotes) ─────
Private Function FindClosingQuote(s As String, startPos As Long) As Long
    Dim i As Long
    For i = startPos To Len(s)
        If Mid(s, i, 1) = """" Then
            ' Check if escaped
            Dim backslashes As Long : backslashes = 0
            Dim j As Long
            For j = i - 1 To 1 Step -1
                If Mid(s, j, 1) = "\" Then backslashes = backslashes + 1 Else Exit For
            Next j
            If backslashes Mod 2 = 0 Then
                FindClosingQuote = i
                Exit Function
            End If
        End If
    Next i
    FindClosingQuote = Len(s) + 1
End Function

' ── PRIVATE: Ensure output sheet exists ──────────────────────
Private Function EnsureOutputSheet(name As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(name)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = name
    End If
    Set EnsureOutputSheet = ws
End Function
