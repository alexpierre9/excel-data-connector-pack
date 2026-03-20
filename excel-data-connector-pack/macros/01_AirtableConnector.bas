' ============================================================
' MODULE: AirtableConnector
' Excel Data Connector Pack — BabTech
' Version: 1.0.0
' Description: Connect Excel to Airtable via REST API.
'              Fetch records into a worksheet, push rows back.
' ============================================================
'
' SETUP:
'   1. Tools > References > Microsoft XML, v6.0 (MSXML2)
'   2. Set your API key and Base ID in the CONFIG section below.
'   3. Call FetchAirtableRecords() to pull data into "Airtable_Data" sheet.
'   4. Call PushRowToAirtable() to create a new record from selected row.
'
' ============================================================

Option Explicit

' ── CONFIG ──────────────────────────────────────────────────
' Fill these in or call SetAirtableConfig() at runtime.
Private Const DEFAULT_API_KEY   As String = ""   ' Your Airtable personal access token
Private Const DEFAULT_BASE_ID   As String = ""   ' e.g. appXXXXXXXXXXXXXX
Private Const DEFAULT_TABLE_NAME As String = ""  ' e.g. "Contacts"
Private Const OUTPUT_SHEET      As String = "Airtable_Data"
' ────────────────────────────────────────────────────────────

' Runtime config (set via SetAirtableConfig or the config sheet)
Private g_ApiKey    As String
Private g_BaseId    As String
Private g_TableName As String

' ── PUBLIC: Set config at runtime ───────────────────────────
Public Sub SetAirtableConfig(apiKey As String, baseId As String, tableName As String)
    g_ApiKey    = apiKey
    g_BaseId    = baseId
    g_TableName = tableName
End Sub

' ── PRIVATE: Resolve config (sheet > runtime > default) ─────
Private Function GetApiKey() As String
    If g_ApiKey <> "" Then GetApiKey = g_ApiKey : Exit Function
    On Error Resume Next
    Dim v As String
    v = ThisWorkbook.Sheets("Config").Range("B2").Value
    On Error GoTo 0
    If v <> "" Then GetApiKey = v : Exit Function
    GetApiKey = DEFAULT_API_KEY
End Function

Private Function GetBaseId() As String
    If g_BaseId <> "" Then GetBaseId = g_BaseId : Exit Function
    On Error Resume Next
    Dim v As String
    v = ThisWorkbook.Sheets("Config").Range("B3").Value
    On Error GoTo 0
    If v <> "" Then GetBaseId = v : Exit Function
    GetBaseId = DEFAULT_BASE_ID
End Function

Private Function GetTableName() As String
    If g_TableName <> "" Then GetTableName = g_TableName : Exit Function
    On Error Resume Next
    Dim v As String
    v = ThisWorkbook.Sheets("Config").Range("B4").Value
    On Error GoTo 0
    If v <> "" Then GetTableName = v : Exit Function
    GetTableName = DEFAULT_TABLE_NAME
End Function

' ── PUBLIC: Fetch all records from Airtable ─────────────────
Public Sub FetchAirtableRecords()
    Dim apiKey    As String : apiKey    = GetApiKey()
    Dim baseId    As String : baseId    = GetBaseId()
    Dim tableName As String : tableName = GetTableName()

    If apiKey = "" Or baseId = "" Or tableName = "" Then
        MsgBox "Please configure your Airtable API Key, Base ID, and Table Name." & vbCrLf & _
               "Either set them in the Config sheet (B2/B3/B4) or call SetAirtableConfig().", _
               vbExclamation, "Airtable Config Missing"
        Exit Sub
    End If

    ' Ensure output sheet exists
    Dim ws As Worksheet
    ws = EnsureSheet(OUTPUT_SHEET)

    ws.Cells.Clear

    Dim offset    As String : offset = ""
    Dim rowIdx    As Long   : rowIdx = 1
    Dim headerWritten As Boolean : headerWritten = False

    Do
        Dim url As String
        url = "https://api.airtable.com/v0/" & baseId & "/" & _
              Application.EncodeURL(tableName)
        If offset <> "" Then url = url & "?offset=" & offset

        Dim response As String
        response = HttpGet(url, "Bearer " & apiKey)

        If response = "" Then
            MsgBox "No response from Airtable. Check your API key and Base ID.", vbCritical
            Exit Sub
        End If

        ' Parse with ScriptControl-free JSON using MSXML DOM workaround via regex
        Dim records As Collection
        Set records = ParseAirtableRecords(response)

        If records.Count = 0 Then Exit Do

        ' Write headers from first record if needed
        If Not headerWritten Then
            Dim firstFields As Collection
            Set firstFields = records(1)
            Dim headerKeys As Collection
            Set headerKeys = firstFields("__keys__")
            ws.Cells(1, 1).Value = "Record ID"
            Dim c As Long : c = 2
            Dim k As Variant
            For Each k In headerKeys
                ws.Cells(1, c).Value = CStr(k)
                c = c + 1
            Next k
            ws.Rows(1).Font.Bold = True
            headerWritten = True
            rowIdx = 2
        End If

        ' Write data rows
        Dim rec As Variant
        For Each rec In records
            If TypeName(rec) = "Collection" Then
                ws.Cells(rowIdx, 1).Value = rec("__id__")
                Dim cols As Collection
                Set cols = rec("__keys__")
                c = 2
                For Each k In cols
                    On Error Resume Next
                    ws.Cells(rowIdx, c).Value = CStr(rec(CStr(k)))
                    On Error GoTo 0
                    c = c + 1
                Next k
                rowIdx = rowIdx + 1
            End If
        Next rec

        ' Check for pagination offset
        offset = ExtractJsonValue(response, """offset""")

    Loop While offset <> ""

    ws.Columns.AutoFit
    MsgBox "Fetched " & (rowIdx - 2) & " records from Airtable '" & tableName & "'.", _
           vbInformation, "Airtable Fetch Complete"
End Sub

' ── PUBLIC: Push selected row back to Airtable (Create) ─────
Public Sub PushRowToAirtable()
    Dim apiKey    As String : apiKey    = GetApiKey()
    Dim baseId    As String : baseId    = GetBaseId()
    Dim tableName As String : tableName = GetTableName()

    If apiKey = "" Or baseId = "" Or tableName = "" Then
        MsgBox "Airtable config missing. See FetchAirtableRecords for setup.", vbExclamation
        Exit Sub
    End If

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(OUTPUT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Sheet '" & OUTPUT_SHEET & "' not found. Run FetchAirtableRecords first.", vbExclamation
        Exit Sub
    End If

    Dim selectedRow As Long
    selectedRow = Selection.Row
    If selectedRow <= 1 Then
        MsgBox "Select a data row (not the header).", vbExclamation
        Exit Sub
    End If

    ' Build JSON fields from headers
    Dim lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Dim jsonFields As String : jsonFields = "{"
    Dim i As Long
    For i = 2 To lastCol  ' Skip Record ID column
        Dim fieldName  As String : fieldName  = ws.Cells(1, i).Value
        Dim fieldValue As String : fieldValue = ws.Cells(selectedRow, i).Value
        If fieldName <> "" Then
            If i > 2 Then jsonFields = jsonFields & ","
            jsonFields = jsonFields & """" & EscapeJson(fieldName) & """:""" & EscapeJson(fieldValue) & """"
        End If
    Next i
    jsonFields = jsonFields & "}"

    Dim payload As String
    payload = "{""fields"":" & jsonFields & "}"

    Dim url As String
    url = "https://api.airtable.com/v0/" & baseId & "/" & Application.EncodeURL(tableName)

    Dim result As String
    result = HttpPost(url, payload, "Bearer " & apiKey)

    If InStr(result, """id""") > 0 Then
        MsgBox "Record created successfully in Airtable!", vbInformation, "Push Successful"
    Else
        MsgBox "Unexpected response from Airtable:" & vbCrLf & Left(result, 300), vbCritical
    End If
End Sub

' ── HTTP Helpers ─────────────────────────────────────────────
Private Function HttpGet(url As String, authHeader As String) As String
    Dim xhr As Object
    Set xhr = CreateObject("MSXML2.XMLHTTP.6.0")
    xhr.Open "GET", url, False
    xhr.setRequestHeader "Authorization", authHeader
    xhr.setRequestHeader "Content-Type", "application/json"
    xhr.Send
    HttpGet = xhr.responseText
End Function

Private Function HttpPost(url As String, body As String, authHeader As String) As String
    Dim xhr As Object
    Set xhr = CreateObject("MSXML2.XMLHTTP.6.0")
    xhr.Open "POST", url, False
    xhr.setRequestHeader "Authorization", authHeader
    xhr.setRequestHeader "Content-Type", "application/json"
    xhr.Send body
    HttpPost = xhr.responseText
End Function

' ── Minimal JSON helpers (no external parser dependency) ─────
' Extract a simple string value from flat JSON key
Private Function ExtractJsonValue(json As String, key As String) As String
    Dim pos As Long : pos = InStr(json, key)
    If pos = 0 Then ExtractJsonValue = "" : Exit Function
    pos = InStr(pos, json, ":")
    If pos = 0 Then ExtractJsonValue = "" : Exit Function
    ' Skip whitespace
    pos = pos + 1
    Do While Mid(json, pos, 1) = " " : pos = pos + 1 : Loop
    If Mid(json, pos, 1) = """" Then
        pos = pos + 1
        Dim endPos As Long : endPos = InStr(pos, json, """")
        ExtractJsonValue = Mid(json, pos, endPos - pos)
    End If
End Function

' Parse Airtable records array into a Collection of Collections
Private Function ParseAirtableRecords(json As String) As Collection
    Dim result As New Collection

    ' Find "records": [ ... ] block
    Dim recStart As Long : recStart = InStr(json, """records""")
    If recStart = 0 Then Set ParseAirtableRecords = result : Exit Function

    recStart = InStr(recStart, json, "[") + 1

    ' Walk through each { ... } record object
    Dim depth As Long : depth = 0
    Dim objStart As Long : objStart = 0
    Dim i As Long

    For i = recStart To Len(json)
        Dim ch As String : ch = Mid(json, i, 1)
        If ch = "{" Then
            depth = depth + 1
            If depth = 1 Then objStart = i
        ElseIf ch = "}" Then
            depth = depth - 1
            If depth = 0 And objStart > 0 Then
                Dim objStr As String
                objStr = Mid(json, objStart, i - objStart + 1)
                Dim rec As Collection
                Set rec = ParseSingleRecord(objStr)
                If Not rec Is Nothing Then result.Add rec
                objStart = 0
            End If
        ElseIf ch = "]" And depth = 0 Then
            Exit For
        End If
    Next i

    Set ParseAirtableRecords = result
End Function

' Parse a single Airtable record JSON object
Private Function ParseSingleRecord(objStr As String) As Collection
    Dim rec As New Collection

    ' Extract "id"
    Dim recId As String
    recId = ExtractJsonValue(objStr, """id""")
    rec.Add recId, "__id__"

    ' Find "fields": { ... }
    Dim fStart As Long : fStart = InStr(objStr, """fields""")
    If fStart = 0 Then Set ParseSingleRecord = rec : Exit Function

    fStart = InStr(fStart, objStr, "{") + 1
    Dim fEnd As Long : fEnd = InStr(fStart, objStr, "}")
    Dim fieldsStr As String : fieldsStr = Mid(objStr, fStart, fEnd - fStart)

    ' Parse key-value pairs from fields
    Dim keys As New Collection
    Dim pos As Long : pos = 1
    Do While pos < Len(fieldsStr)
        Dim keyStart As Long : keyStart = InStr(pos, fieldsStr, """")
        If keyStart = 0 Then Exit Do
        keyStart = keyStart + 1
        Dim keyEnd As Long : keyEnd = InStr(keyStart, fieldsStr, """")
        Dim fieldKey As String : fieldKey = Mid(fieldsStr, keyStart, keyEnd - keyStart)

        pos = InStr(keyEnd + 1, fieldsStr, ":")
        If pos = 0 Then Exit Do
        pos = pos + 1
        Do While Mid(fieldsStr, pos, 1) = " " : pos = pos + 1 : Loop

        Dim fieldVal As String
        If Mid(fieldsStr, pos, 1) = """" Then
            Dim vStart As Long : vStart = pos + 1
            Dim vEnd As Long : vEnd = InStr(vStart, fieldsStr, """")
            fieldVal = Mid(fieldsStr, vStart, vEnd - vStart)
            pos = vEnd + 1
        ElseIf Mid(fieldsStr, pos, 1) = "{" Or Mid(fieldsStr, pos, 1) = "[" Then
            fieldVal = "[object]"
            pos = pos + 1
        Else
            Dim numEnd As Long : numEnd = pos
            Do While numEnd <= Len(fieldsStr) And _
                     Mid(fieldsStr, numEnd, 1) <> "," And _
                     Mid(fieldsStr, numEnd, 1) <> "}" : numEnd = numEnd + 1 : Loop
            fieldVal = Trim(Mid(fieldsStr, pos, numEnd - pos))
            pos = numEnd + 1
        End If

        On Error Resume Next
        rec.Add fieldVal, fieldKey
        keys.Add fieldKey
        On Error GoTo 0
    Loop

    rec.Add keys, "__keys__"
    Set ParseSingleRecord = rec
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
