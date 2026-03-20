' ============================================================
' MODULE: JsonImporter
' Excel Data Connector Pack — BabTech
' Version: 1.0.0
' Description: Import JSON data into Excel from:
'              - A local .json file (file picker or path)
'              - A URL (direct JSON download)
'              - Clipboard (paste JSON)
'              Supports flat arrays, nested objects, arrays of objects.
' ============================================================
'
' SETUP:
'   1. Tools > References > Microsoft XML, v6.0 (MSXML2)
'   2. Call ImportJsonFromFile() to pick a local file
'   3. Call ImportJsonFromUrl()  to pull from URL
'   4. Call ImportJsonFromClipboard() to paste JSON
'
' ============================================================

Option Explicit

' ── PUBLIC: Import from local JSON file ─────────────────────
Public Sub ImportJsonFromFile(Optional filePath As String = "", Optional outputSheet As String = "JSON_Data")
    If filePath = "" Then
        ' Show file picker
        Dim fd As FileDialog
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        fd.Title = "Select JSON File"
        fd.Filters.Clear
        fd.Filters.Add "JSON Files", "*.json"
        fd.Filters.Add "All Files", "*.*"
        If fd.Show <> -1 Then Exit Sub
        filePath = fd.SelectedItems(1)
    End If

    ' Read file
    Dim fNum As Integer : fNum = FreeFile
    Dim json As String
    Dim line As String
    Open filePath For Input As #fNum
    Do While Not EOF(fNum)
        Line Input #fNum, line
        json = json & line & vbLf
    Loop
    Close #fNum

    json = Trim(json)
    If json = "" Then
        MsgBox "File is empty.", vbExclamation
        Exit Sub
    End If

    WriteJsonToSheet json, outputSheet, "File: " & filePath
End Sub

' ── PUBLIC: Import from URL ──────────────────────────────────
Public Sub ImportJsonFromUrl(Optional url As String = "", Optional outputSheet As String = "JSON_Data", Optional authToken As String = "")
    If url = "" Then
        url = InputBox("Enter JSON URL:", "Import JSON from URL")
        If url = "" Then Exit Sub
        authToken = InputBox("Bearer token (leave blank if public):", "Auth (optional)")
        outputSheet = InputBox("Output sheet:", "Sheet Name", "JSON_Data")
    End If

    Dim xhr As Object
    Set xhr = CreateObject("MSXML2.XMLHTTP.6.0")
    xhr.Open "GET", url, False
    If authToken <> "" Then xhr.setRequestHeader "Authorization", "Bearer " & authToken
    xhr.setRequestHeader "Accept", "application/json"
    xhr.Send

    If xhr.Status <> 200 Then
        MsgBox "HTTP Error " & xhr.Status & ": " & xhr.statusText, vbCritical
        Exit Sub
    End If

    WriteJsonToSheet Trim(xhr.responseText), outputSheet, "URL: " & url
End Sub

' ── PUBLIC: Import from clipboard ───────────────────────────
Public Sub ImportJsonFromClipboard(Optional outputSheet As String = "JSON_Data")
    Dim json As String
    json = GetClipboardText()

    If json = "" Then
        MsgBox "Clipboard is empty or not text.", vbExclamation
        Exit Sub
    End If

    json = Trim(json)
    If Left(json, 1) <> "{" And Left(json, 1) <> "[" Then
        MsgBox "Clipboard doesn't appear to contain JSON (must start with { or [).", vbExclamation
        Exit Sub
    End If

    If outputSheet = "JSON_Data" Then
        outputSheet = InputBox("Output sheet:", "Sheet Name", "JSON_Data")
        If outputSheet = "" Then Exit Sub
    End If

    WriteJsonToSheet json, outputSheet, "Clipboard"
End Sub

' ── PUBLIC: Refresh — re-run last import from a URL stored in sheet ──
Public Sub RefreshJsonFromUrl()
    ' Looks for a URL stored in cell A1 of a "JSON_Sources" sheet
    Dim srcSheet As Worksheet
    On Error Resume Next
    Set srcSheet = ThisWorkbook.Sheets("JSON_Sources")
    On Error GoTo 0

    If srcSheet Is Nothing Then
        MsgBox "No 'JSON_Sources' sheet found. Create one with:" & vbCrLf & _
               "  A1 = Source Name" & vbCrLf & _
               "  B1 = URL" & vbCrLf & _
               "  C1 = Output Sheet" & vbCrLf & _
               "  D1 = Auth Token (optional)", vbInformation
        Exit Sub
    End If

    Dim i As Long : i = 2
    Dim refreshed As Long : refreshed = 0

    Do While srcSheet.Cells(i, 2).Value <> ""
        Dim srcName   As String : srcName   = srcSheet.Cells(i, 1).Value
        Dim srcUrl    As String : srcUrl    = srcSheet.Cells(i, 2).Value
        Dim outSheet  As String : outSheet  = srcSheet.Cells(i, 3).Value
        Dim authToken As String : authToken = srcSheet.Cells(i, 4).Value

        If outSheet = "" Then outSheet = "JSON_" & i

        Application.StatusBar = "Refreshing: " & srcName & "..."
        ImportJsonFromUrl srcUrl, outSheet, authToken
        refreshed = refreshed + 1
        i = i + 1
    Loop

    Application.StatusBar = False
    MsgBox "Refreshed " & refreshed & " JSON source(s).", vbInformation, "Refresh Complete"
End Sub

' ── CORE: Route JSON to the right writer ─────────────────────
Private Sub WriteJsonToSheet(json As String, sheetName As String, source As String)
    Dim ws As Worksheet
    Set ws = EnsureSheet(sheetName)
    ws.Cells.Clear

    Dim firstChar As String : firstChar = Left(json, 1)

    Dim rowsWritten As Long

    If firstChar = "[" Then
        ' Array of objects (most common API response)
        rowsWritten = WriteJsonArrayToSheet(json, ws)
    ElseIf firstChar = "{" Then
        ' Single object or wrapped array {"data": [...]}
        ' Check if there's a nested array we can unwrap
        Dim unwrapped As String
        unwrapped = TryUnwrapArray(json)
        If unwrapped <> "" Then
            rowsWritten = WriteJsonArrayToSheet(unwrapped, ws)
        Else
            rowsWritten = WriteJsonObjectAsKV(json, ws)
        End If
    Else
        ws.Range("A1").Value = "Data"
        ws.Range("A2").Value = json
        rowsWritten = 1
    End If

    ' Add metadata footer
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 2
    ws.Cells(lastRow, 1).Value = "Imported from:"
    ws.Cells(lastRow, 2).Value = source
    ws.Cells(lastRow + 1, 1).Value = "Import time:"
    ws.Cells(lastRow + 1, 2).Value = Now()
    ws.Cells(lastRow, 1).Font.Italic = True
    ws.Cells(lastRow + 1, 1).Font.Italic = True

    ws.Columns.AutoFit

    MsgBox "Imported " & rowsWritten & " row(s) to '" & sheetName & "'.", _
           vbInformation, "JSON Import Complete"
End Sub

' Write JSON array of objects to sheet
Private Function WriteJsonArrayToSheet(json As String, ws As Worksheet) As Long
    Dim objects As Collection
    Set objects = ExtractJsonObjects(json)

    If objects.Count = 0 Then WriteJsonArrayToSheet = 0 : Exit Function

    ' Collect all unique keys
    Dim allKeys As New Collection
    Dim obj As Collection
    For Each obj In objects
        Dim keyList As Collection
        Set keyList = obj("__keys__")
        Dim k As Variant
        For Each k In keyList
            Dim exists As Boolean : exists = False
            Dim kk As Variant
            For Each kk In allKeys
                If CStr(kk) = CStr(k) Then exists = True : Exit For
            Next kk
            If Not exists Then allKeys.Add CStr(k)
        Next k
    Next obj

    ' Write headers
    Dim c As Long : c = 1
    For Each k In allKeys
        ws.Cells(1, c).Value = CStr(k)
        c = c + 1
    Next k
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = RGB(68, 114, 196)
    ws.Rows(1).Font.Color = RGB(255, 255, 255)

    ' Write rows
    Dim rowIdx As Long : rowIdx = 2
    For Each obj In objects
        c = 1
        For Each k In allKeys
            On Error Resume Next
            Dim val As String : val = CStr(obj(CStr(k)))
            On Error GoTo 0
            ' Try to detect and set numbers
            If IsNumeric(val) Then
                ws.Cells(rowIdx, c).Value = CDbl(val)
            Else
                ws.Cells(rowIdx, c).Value = val
            End If
            c = c + 1
        Next k
        rowIdx = rowIdx + 1
    Next obj

    WriteJsonArrayToSheet = rowIdx - 2
End Function

' Write JSON object as two-column key-value
Private Function WriteJsonObjectAsKV(json As String, ws As Worksheet) As Long
    ws.Cells(1, 1).Value = "Key"
    ws.Cells(1, 2).Value = "Value"
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = RGB(68, 114, 196)
    ws.Rows(1).Font.Color = RGB(255, 255, 255)

    Dim pairs As Collection
    Set pairs = ExtractFlatPairs(json)
    Dim rowIdx As Long : rowIdx = 2
    Dim pair As Variant
    For Each pair In pairs
        ws.Cells(rowIdx, 1).Value = pair(0)
        ws.Cells(rowIdx, 2).Value = pair(1)
        rowIdx = rowIdx + 1
    Next pair

    WriteJsonObjectAsKV = rowIdx - 2
End Function

' Try to find a nested array in a wrapper object {"data": [...], "items": [...]}
Private Function TryUnwrapArray(json As String) As String
    Dim i As Long : i = 1
    Do While i <= Len(json)
        Dim bracket As Long : bracket = InStr(i, json, "[")
        If bracket = 0 Then Exit Do
        ' Check that something before this bracket is a colon (it's a value, not part of a key)
        Dim checkPos As Long : checkPos = bracket - 1
        Do While checkPos > 0 And Mid(json, checkPos, 1) = " " : checkPos = checkPos - 1 : Loop
        If Mid(json, checkPos, 1) = ":" Then
            ' Find matching closing bracket
            Dim depth As Long : depth = 1
            Dim j As Long : j = bracket + 1
            Do While j <= Len(json) And depth > 0
                If Mid(json, j, 1) = "[" Then depth = depth + 1
                If Mid(json, j, 1) = "]" Then depth = depth - 1
                j = j + 1
            Loop
            TryUnwrapArray = Mid(json, bracket, j - bracket)
            Exit Function
        End If
        i = bracket + 1
    Loop
    TryUnwrapArray = ""
End Function

' ── JSON Parsing ─────────────────────────────────────────────
Private Function ExtractJsonObjects(json As String) As Collection
    Dim result As New Collection
    Dim depth As Long : depth = 0
    Dim objStart As Long : objStart = 0
    Dim inStr As Boolean : inStr = False
    Dim i As Long

    For i = 1 To Len(json)
        Dim ch As String : ch = Mid(json, i, 1)
        If ch = """" And Not inStr Then
            inStr = True
        ElseIf ch = """" And inStr Then
            If i > 1 And Mid(json, i - 1, 1) <> "\" Then inStr = False
        ElseIf Not inStr Then
            If ch = "{" Then
                depth = depth + 1
                If depth = 1 Then objStart = i
            ElseIf ch = "}" Then
                depth = depth - 1
                If depth = 0 And objStart > 0 Then
                    Dim objStr As String
                    objStr = Mid(json, objStart, i - objStart + 1)
                    result.Add ParseObjectToCollection(objStr)
                    objStart = 0
                End If
            End If
        End If
    Next i

    Set ExtractJsonObjects = result
End Function

Private Function ParseObjectToCollection(json As String) As Collection
    Dim rec As New Collection
    Dim keys As New Collection

    Dim i As Long : i = InStr(json, "{") + 1

    Do While i <= Len(json)
        ' Find next key
        Dim ks As Long : ks = InStr(i, json, """")
        If ks = 0 Or Mid(json, ks, 1) = "}" Then Exit Do
        ks = ks + 1
        ' Walk to closing quote (handle escape)
        Dim ke As Long : ke = ks
        Do While ke <= Len(json)
            If Mid(json, ke, 1) = "\" Then
                ke = ke + 2
            ElseIf Mid(json, ke, 1) = """" Then
                Exit Do
            Else
                ke = ke + 1
            End If
        Loop
        Dim fieldKey As String : fieldKey = Mid(json, ks, ke - ks)

        Dim colon As Long : colon = InStr(ke + 1, json, ":") + 1
        Do While Mid(json, colon, 1) = " " : colon = colon + 1 : Loop

        Dim fieldVal As String
        Dim nxtCh As String : nxtCh = Mid(json, colon, 1)
        Dim endPos As Long

        If nxtCh = """" Then
            Dim vs As Long : vs = colon + 1
            Dim j As Long : j = vs
            Do While j <= Len(json)
                If Mid(json, j, 1) = "\" Then
                    j = j + 2
                ElseIf Mid(json, j, 1) = """" Then
                    Exit Do
                Else
                    j = j + 1
                End If
            Loop
            fieldVal = Mid(json, vs, j - vs)
            endPos = j + 1
        ElseIf nxtCh = "{" Or nxtCh = "[" Then
            Dim closeCh As String : closeCh = IIf(nxtCh = "{", "}", "]")
            Dim dep As Long : dep = 1
            Dim n As Long : n = colon + 1
            Do While n <= Len(json) And dep > 0
                Dim nc As String : nc = Mid(json, n, 1)
                If nc = nxtCh Then dep = dep + 1
                If nc = closeCh Then dep = dep - 1
                n = n + 1
            Loop
            fieldVal = IIf(nxtCh = "{", "[object]", "[array]")
            endPos = n
        Else
            endPos = colon
            Do While endPos <= Len(json)
                Dim ec As String : ec = Mid(json, endPos, 1)
                If ec = "," Or ec = "}" Or ec = "]" Then Exit Do
                endPos = endPos + 1
            Loop
            fieldVal = Trim(Mid(json, colon, endPos - colon))
        End If

        On Error Resume Next
        rec.Add fieldVal, fieldKey
        keys.Add fieldKey
        On Error GoTo 0
        i = endPos
    Loop

    rec.Add keys, "__keys__"
    Set ParseObjectToCollection = rec
End Function

Private Function ExtractFlatPairs(json As String) As Collection
    Dim result As New Collection
    Dim parsed As Collection
    Set parsed = ParseObjectToCollection(json)

    Dim keyList As Collection
    On Error Resume Next
    Set keyList = parsed("__keys__")
    On Error GoTo 0
    If keyList Is Nothing Then Set ExtractFlatPairs = result : Exit Function

    Dim k As Variant
    For Each k In keyList
        Dim pair(1) As String
        pair(0) = CStr(k)
        On Error Resume Next
        pair(1) = CStr(parsed(CStr(k)))
        On Error GoTo 0
        result.Add pair
    Next k

    Set ExtractFlatPairs = result
End Function

' ── Clipboard access ─────────────────────────────────────────
Private Function GetClipboardText() As String
    Dim obj As Object
    Set obj = CreateObject("htmlfile")
    On Error Resume Next
    GetClipboardText = obj.ParentWindow.ClipboardData.GetData("text")
    On Error GoTo 0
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
