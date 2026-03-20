' ============================================================
' MODULE: RestApiConnector
' Excel Data Connector Pack — BabTech
' Version: 1.0.0
' Description: Generic REST API connector. Supports GET/POST
'              with custom headers, query params, and auth.
'              Outputs JSON array responses to a worksheet.
' ============================================================
'
' SETUP:
'   1. Tools > References > Microsoft XML, v6.0 (MSXML2)
'   2. Use FetchRestApi() with a URL + optional headers
'   3. Use PostToRestApi() to POST form or JSON data
'   4. Use FlattenJsonToSheet() to write any JSON array to sheet
'
' EXAMPLES:
'   Call FetchRestApi("https://jsonplaceholder.typicode.com/todos", "", "REST_Output")
'   Call FetchRestApi("https://api.example.com/v1/items", "Bearer MY_TOKEN", "Items")
'
' ============================================================

Option Explicit

' ── PUBLIC: Fetch a REST endpoint and dump to sheet ─────────
Public Sub FetchRestApi( _
    url       As String, _
    authToken As String, _
    Optional outputSheet As String = "REST_Output", _
    Optional extraHeaders As String = "" _
)
    If url = "" Then
        ' Interactive mode — prompt the user
        url = InputBox("Enter REST API URL:", "REST API Connector")
        If url = "" Then Exit Sub
        authToken = InputBox("Bearer token (leave blank if none):", "Auth Token")
        outputSheet = InputBox("Output sheet name:", "Output Sheet", "REST_Output")
    End If

    Dim response As String
    response = HttpGet(url, authToken, extraHeaders)

    If response = "" Then
        MsgBox "Empty response. Check URL and auth token.", vbExclamation
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = EnsureSheet(outputSheet)
    ws.Cells.Clear

    ' Try to detect if response is JSON array or object
    Dim trimmed As String : trimmed = Trim(response)
    If Left(trimmed, 1) = "[" Then
        ' JSON array of objects
        Dim count As Long
        count = FlattenJsonArrayToSheet(response, ws)
        MsgBox "Done! Wrote " & count & " rows to '" & outputSheet & "'.", _
               vbInformation, "REST Fetch Complete"
    ElseIf Left(trimmed, 1) = "{" Then
        ' Single JSON object — dump as key/value pairs
        Dim pairs As Long
        pairs = FlattenJsonObjectToSheet(response, ws)
        MsgBox "Done! Wrote " & pairs & " key-value pairs to '" & outputSheet & "'.", _
               vbInformation, "REST Fetch Complete"
    Else
        ' Raw text
        ws.Range("A1").Value = "Response"
        ws.Range("A2").Value = response
        MsgBox "Response written as raw text.", vbInformation
    End If
End Sub

' ── PUBLIC: POST to a REST endpoint ─────────────────────────
Public Sub PostToRestApi( _
    url       As String, _
    body      As String, _
    Optional authToken    As String = "", _
    Optional contentType  As String = "application/json", _
    Optional outputSheet  As String = "POST_Response" _
)
    If url = "" Then
        url  = InputBox("Enter POST URL:", "REST POST")
        If url = "" Then Exit Sub
        body = InputBox("Enter JSON body:", "Request Body")
        authToken = InputBox("Bearer token (blank if none):", "Auth")
        outputSheet = InputBox("Response sheet:", "Output", "POST_Response")
    End If

    Dim response As String
    response = HttpPost(url, body, authToken, contentType)

    Dim ws As Worksheet
    Set ws = EnsureSheet(outputSheet)
    ws.Cells.Clear

    Dim trimmed As String : trimmed = Trim(response)
    If Left(trimmed, 1) = "{" Or Left(trimmed, 1) = "[" Then
        If Left(trimmed, 1) = "[" Then
            FlattenJsonArrayToSheet response, ws
        Else
            FlattenJsonObjectToSheet response, ws
        End If
    Else
        ws.Range("A1").Value = "Status"
        ws.Range("A2").Value = response
    End If

    MsgBox "POST complete. Response written to '" & outputSheet & "'.", _
           vbInformation, "POST Done"
End Sub

' ── PUBLIC: Build URL with query params from a sheet ────────
' Reads a 2-column sheet (A=param, B=value) and builds a full URL.
Public Function BuildQueryUrl(baseUrl As String, paramSheet As String) As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(paramSheet)
    On Error GoTo 0
    If ws Is Nothing Then BuildQueryUrl = baseUrl : Exit Function

    Dim query As String : query = ""
    Dim i As Long : i = 2
    Do While ws.Cells(i, 1).Value <> ""
        Dim k As String : k = ws.Cells(i, 1).Value
        Dim v As String : v = ws.Cells(i, 2).Value
        If query <> "" Then query = query & "&"
        query = query & Application.EncodeURL(k) & "=" & Application.EncodeURL(v)
        i = i + 1
    Loop

    If query <> "" Then
        BuildQueryUrl = baseUrl & "?" & query
    Else
        BuildQueryUrl = baseUrl
    End If
End Function

' ── PUBLIC: Write any JSON array to a specific sheet ────────
Public Function FlattenJsonArrayToSheet(json As String, ws As Worksheet) As Long
    ' Find all top-level objects in the array
    Dim objects As Collection
    Set objects = ExtractJsonObjects(json)

    If objects.Count = 0 Then FlattenJsonArrayToSheet = 0 : Exit Function

    ' Get all unique keys from all objects (for consistent columns)
    Dim allKeys As Collection
    Set allKeys = New Collection
    Dim allKeyArr() As String
    ReDim allKeyArr(0)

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

    ' Write data rows
    Dim rowIdx As Long : rowIdx = 2
    For Each obj In objects
        c = 1
        For Each k In allKeys
            On Error Resume Next
            ws.Cells(rowIdx, c).Value = CStr(obj(CStr(k)))
            On Error GoTo 0
            c = c + 1
        Next k
        rowIdx = rowIdx + 1
    Next obj

    ws.Columns.AutoFit
    FlattenJsonArrayToSheet = rowIdx - 2
End Function

' ── PUBLIC: Write JSON object as key-value pairs ─────────────
Public Function FlattenJsonObjectToSheet(json As String, ws As Worksheet) As Long
    ws.Cells(1, 1).Value = "Key"
    ws.Cells(1, 2).Value = "Value"
    ws.Rows(1).Font.Bold = True

    Dim pairs As Collection
    Set pairs = ParseFlatObject(json)
    Dim rowIdx As Long : rowIdx = 2
    Dim pair As Variant
    For Each pair In pairs
        ws.Cells(rowIdx, 1).Value = pair(0)
        ws.Cells(rowIdx, 2).Value = pair(1)
        rowIdx = rowIdx + 1
    Next pair

    ws.Columns.AutoFit
    FlattenJsonObjectToSheet = rowIdx - 2
End Function

' ── HTTP Helpers ─────────────────────────────────────────────
Private Function HttpGet(url As String, authToken As String, extraHeaders As String) As String
    Dim xhr As Object
    Set xhr = CreateObject("MSXML2.XMLHTTP.6.0")
    xhr.Open "GET", url, False
    If authToken <> "" Then xhr.setRequestHeader "Authorization", "Bearer " & authToken
    xhr.setRequestHeader "Content-Type", "application/json"
    xhr.setRequestHeader "Accept", "application/json"
    ' Extra headers: "Key1: Value1|Key2: Value2"
    If extraHeaders <> "" Then
        Dim parts() As String : parts = Split(extraHeaders, "|")
        Dim p As Variant
        For Each p In parts
            Dim kv() As String : kv = Split(CStr(p), ": ", 2)
            If UBound(kv) = 1 Then xhr.setRequestHeader Trim(kv(0)), Trim(kv(1))
        Next p
    End If
    xhr.Send
    HttpGet = xhr.responseText
End Function

Private Function HttpPost(url As String, body As String, authToken As String, contentType As String) As String
    Dim xhr As Object
    Set xhr = CreateObject("MSXML2.XMLHTTP.6.0")
    xhr.Open "POST", url, False
    If authToken <> "" Then xhr.setRequestHeader "Authorization", "Bearer " & authToken
    xhr.setRequestHeader "Content-Type", contentType
    xhr.setRequestHeader "Accept", "application/json"
    xhr.Send body
    HttpPost = xhr.responseText
End Function

' ── JSON Parsing Helpers ─────────────────────────────────────
' Extract top-level JSON objects from an array string
Private Function ExtractJsonObjects(json As String) As Collection
    Dim result As New Collection
    Dim depth As Long : depth = 0
    Dim objStart As Long : objStart = 0
    Dim i As Long
    Dim inStr As Boolean : inStr = False

    For i = 1 To Len(json)
        Dim ch As String : ch = Mid(json, i, 1)
        If ch = """" And Not inStr Then
            inStr = True
        ElseIf ch = """" And inStr Then
            inStr = False
        ElseIf Not inStr Then
            If ch = "{" Then
                depth = depth + 1
                If depth = 1 Then objStart = i
            ElseIf ch = "}" Then
                depth = depth - 1
                If depth = 0 And objStart > 0 Then
                    Dim objStr As String
                    objStr = Mid(json, objStart, i - objStart + 1)
                    Dim rec As Collection
                    Set rec = ParseFlatObjectToCollection(objStr)
                    result.Add rec
                    objStart = 0
                End If
            End If
        End If
    Next i

    Set ExtractJsonObjects = result
End Function

' Parse a flat JSON object into a Collection with key access + __keys__ list
Private Function ParseFlatObjectToCollection(json As String) As Collection
    Dim rec As New Collection
    Dim keys As New Collection

    Dim i As Long : i = 1
    Dim inStr As Boolean : inStr = False

    ' Skip opening {
    i = InStr(json, "{") + 1

    Do While i <= Len(json)
        ' Find key
        Dim ks As Long : ks = InStr(i, json, """")
        If ks = 0 Then Exit Do
        ks = ks + 1
        Dim ke As Long : ke = InStr(ks, json, """")
        Dim fieldKey As String : fieldKey = Mid(json, ks, ke - ks)

        ' Skip ":"
        Dim colon As Long : colon = InStr(ke + 1, json, ":") + 1
        Do While Mid(json, colon, 1) = " " : colon = colon + 1 : Loop

        ' Read value
        Dim fieldVal As String
        Dim nextChar As String : nextChar = Mid(json, colon, 1)
        Dim endPos As Long

        If nextChar = """" Then
            ' String value
            Dim vs As Long : vs = colon + 1
            ' Walk until unescaped closing quote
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
        ElseIf nextChar = "{" Or nextChar = "[" Then
            ' Nested — skip as [object] or [array]
            Dim bracket As String : bracket = IIf(nextChar = "{", "}", "]")
            Dim depth As Long : depth = 1
            Dim n As Long : n = colon + 1
            Do While n <= Len(json) And depth > 0
                Dim nc As String : nc = Mid(json, n, 1)
                If nc = nextChar Then depth = depth + 1
                If nc = bracket Then depth = depth - 1
                n = n + 1
            Loop
            fieldVal = IIf(nextChar = "{", "[object]", "[array]")
            endPos = n
        Else
            ' Number, bool, null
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
    Set ParseFlatObjectToCollection = rec
End Function

' Parse flat JSON object into array of [key, value] pairs
Private Function ParseFlatObject(json As String) As Collection
    Dim result As New Collection
    Dim parsed As Collection
    Set parsed = ParseFlatObjectToCollection(json)

    Dim keyList As Collection
    On Error Resume Next
    Set keyList = parsed("__keys__")
    On Error GoTo 0
    If keyList Is Nothing Then Set ParseFlatObject = result : Exit Function

    Dim k As Variant
    For Each k In keyList
        Dim pair(1) As String
        pair(0) = CStr(k)
        On Error Resume Next
        pair(1) = CStr(parsed(CStr(k)))
        On Error GoTo 0
        result.Add pair
    Next k

    Set ParseFlatObject = result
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
