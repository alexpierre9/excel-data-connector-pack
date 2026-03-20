' ============================================================
' MODULE: AutoRefreshScheduler
' Excel Data Connector Pack — BabTech
' Version: 1.0.0
' Description: Schedule automatic API data refreshes using
'              Excel's OnTime. Refresh all configured sources
'              on a timer without manual intervention.
'              Works with RestApiConnector and JsonImporter.
' ============================================================
'
' SETUP:
'   1. Call CreateSchedulerSheet() to set up the config sheet
'   2. Fill in your sources and intervals
'   3. Call StartAutoRefresh() to begin (runs while workbook is open)
'   4. Call StopAutoRefresh() to pause
'   5. Data refreshes automatically and logs to "Refresh_Log"
'
' NOTE: Excel must remain open for scheduling to work.
'       For unattended refresh, consider Windows Task Scheduler
'       + a VBA macro that runs on workbook open.
'
' ============================================================

Option Explicit

' Next scheduled run time (persisted across calls via static)
Private g_IsRunning As Boolean
Private g_NextRun   As Date
Private Const SCHEDULER_PROC As String = "AutoRefreshScheduler.RunScheduledRefresh"

' ── PUBLIC: Create the scheduler config sheet ───────────────
Public Sub CreateSchedulerSheet()
    Dim ws As Worksheet
    Set ws = EnsureSheet("Refresh_Sources")
    ws.Cells.Clear

    ' Headers
    ws.Cells(1, 1).Value = "Source Name"
    ws.Cells(1, 2).Value = "URL"
    ws.Cells(1, 3).Value = "Auth Token"
    ws.Cells(1, 4).Value = "Output Sheet"
    ws.Cells(1, 5).Value = "Interval (min)"
    ws.Cells(1, 6).Value = "Last Refreshed"
    ws.Cells(1, 7).Value = "Status"
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = RGB(68, 114, 196)
    ws.Rows(1).Font.Color = RGB(255, 255, 255)

    ' Example row
    ws.Cells(2, 1).Value = "My API"
    ws.Cells(2, 2).Value = "https://api.example.com/data"
    ws.Cells(2, 3).Value = ""
    ws.Cells(2, 4).Value = "API_Data"
    ws.Cells(2, 5).Value = 15
    ws.Cells(2, 6).Value = "Never"
    ws.Cells(2, 7).Value = "Pending"

    ws.Columns.AutoFit

    ' Also create the log sheet
    Dim logWs As Worksheet
    Set logWs = EnsureSheet("Refresh_Log")
    logWs.Cells.Clear
    logWs.Cells(1, 1).Value = "Timestamp"
    logWs.Cells(1, 2).Value = "Source"
    logWs.Cells(1, 3).Value = "Status"
    logWs.Cells(1, 4).Value = "Rows"
    logWs.Cells(1, 5).Value = "Message"
    logWs.Rows(1).Font.Bold = True
    logWs.Rows(1).Interior.Color = RGB(68, 114, 196)
    logWs.Rows(1).Font.Color = RGB(255, 255, 255)
    logWs.Columns.AutoFit

    MsgBox "Scheduler sheets created!" & vbCrLf & _
           "1. Fill in your sources in 'Refresh_Sources'" & vbCrLf & _
           "2. Run StartAutoRefresh() to begin", vbInformation, "Scheduler Ready"
End Sub

' ── PUBLIC: Start the auto-refresh loop ─────────────────────
Public Sub StartAutoRefresh()
    If g_IsRunning Then
        MsgBox "Auto-refresh is already running." & vbCrLf & _
               "Next run: " & Format(g_NextRun, "hh:mm:ss"), vbInformation
        Exit Sub
    End If

    g_IsRunning = True
    g_NextRun = Now + TimeSerial(0, 1, 0)  ' First check in 1 minute

    Application.OnTime g_NextRun, SCHEDULER_PROC

    MsgBox "Auto-refresh started!" & vbCrLf & _
           "Sources will refresh per their configured intervals." & vbCrLf & _
           "Call StopAutoRefresh() to stop.", vbInformation, "Scheduler Started"
End Sub

' ── PUBLIC: Stop the auto-refresh loop ──────────────────────
Public Sub StopAutoRefresh()
    If Not g_IsRunning Then
        MsgBox "Auto-refresh is not running.", vbInformation
        Exit Sub
    End If

    On Error Resume Next
    Application.OnTime g_NextRun, SCHEDULER_PROC, , False
    On Error GoTo 0

    g_IsRunning = False
    MsgBox "Auto-refresh stopped.", vbInformation, "Scheduler Stopped"
End Sub

' ── PUBLIC: Check status ─────────────────────────────────────
Public Sub RefreshStatus()
    If g_IsRunning Then
        MsgBox "Auto-refresh: RUNNING" & vbCrLf & _
               "Next check: " & Format(g_NextRun, "yyyy-mm-dd hh:mm:ss"), _
               vbInformation, "Scheduler Status"
    Else
        MsgBox "Auto-refresh: STOPPED" & vbCrLf & _
               "Run StartAutoRefresh() to begin.", vbInformation, "Scheduler Status"
    End If
End Sub

' ── PUBLIC: Manually force refresh all sources ──────────────
Public Sub RefreshAllNow()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Refresh_Sources")
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "No Refresh_Sources sheet found. Run CreateSchedulerSheet() first.", vbExclamation
        Exit Sub
    End If

    Dim i As Long : i = 2
    Dim refreshed As Long : refreshed = 0

    Do While ws.Cells(i, 2).Value <> ""
        RefreshSource ws, i
        refreshed = refreshed + 1
        i = i + 1
    Loop

    MsgBox "Refreshed " & refreshed & " source(s).", vbInformation, "Manual Refresh Done"
End Sub

' ── INTERNAL: Called by OnTime scheduler ────────────────────
Public Sub RunScheduledRefresh()
    If Not g_IsRunning Then Exit Sub

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Refresh_Sources")
    On Error GoTo 0

    If Not ws Is Nothing Then
        Dim i As Long : i = 2
        Do While ws.Cells(i, 2).Value <> ""
            ' Check if this source is due
            Dim intervalMin As Long
            Dim ivStr As String : ivStr = ws.Cells(i, 5).Value
            intervalMin = IIf(IsNumeric(ivStr) And CLng(ivStr) > 0, CLng(ivStr), 60)

            Dim lastRefreshed As String : lastRefreshed = CStr(ws.Cells(i, 6).Value)
            Dim isDue As Boolean

            If lastRefreshed = "Never" Or lastRefreshed = "" Then
                isDue = True
            Else
                On Error Resume Next
                Dim lastDt As Date : lastDt = CDate(lastRefreshed)
                On Error GoTo 0
                If lastDt = 0 Then
                    isDue = True
                Else
                    isDue = (Now() - lastDt) * 24 * 60 >= intervalMin
                End If
            End If

            If isDue Then RefreshSource ws, i
            i = i + 1
        Loop
    End If

    ' Schedule next check (every minute)
    g_NextRun = Now + TimeSerial(0, 1, 0)
    Application.OnTime g_NextRun, SCHEDULER_PROC
End Sub

' ── INTERNAL: Refresh a single source row ───────────────────
Private Sub RefreshSource(configWs As Worksheet, rowIdx As Long)
    Dim srcName   As String : srcName   = CStr(configWs.Cells(rowIdx, 1).Value)
    Dim srcUrl    As String : srcUrl    = CStr(configWs.Cells(rowIdx, 2).Value)
    Dim authToken As String : authToken = CStr(configWs.Cells(rowIdx, 3).Value)
    Dim outSheet  As String : outSheet  = CStr(configWs.Cells(rowIdx, 4).Value)
    If outSheet = "" Then outSheet = "Source_" & rowIdx

    Application.StatusBar = "Refreshing: " & srcName

    ' Use HTTP directly to avoid UI popup from RestApiConnector
    Dim response As String
    response = HttpGetSilent(srcUrl, authToken)

    Dim rowsWritten As Long : rowsWritten = 0
    Dim statusMsg As String

    If response = "" Then
        statusMsg = "ERROR: No response"
        configWs.Cells(rowIdx, 7).Value = "❌ Error"
    Else
        Dim ws As Worksheet
        Set ws = EnsureSheet(outSheet)
        ws.Cells.Clear

        Dim trimmed As String : trimmed = Trim(response)
        If Left(trimmed, 1) = "[" Then
            rowsWritten = WriteJsonArrayToSheet(response, ws)
        ElseIf Left(trimmed, 1) = "{" Then
            rowsWritten = WriteJsonObjectAsKV(response, ws)
        Else
            ws.Range("A1").Value = response
            rowsWritten = 1
        End If
        ws.Columns.AutoFit

        statusMsg = "OK — " & rowsWritten & " rows"
        configWs.Cells(rowIdx, 6).Value = Format(Now(), "yyyy-mm-dd hh:mm:ss")
        configWs.Cells(rowIdx, 7).Value = "✅ OK"
    End If

    ' Log
    AppendRefreshLog srcName, statusMsg, rowsWritten
    Application.StatusBar = False
End Sub

Private Sub AppendRefreshLog(srcName As String, statusMsg As String, rowsWritten As Long)
    Dim logWs As Worksheet
    Set logWs = EnsureSheet("Refresh_Log")

    Dim nextRow As Long
    nextRow = logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row + 1

    logWs.Cells(nextRow, 1).Value = Now()
    logWs.Cells(nextRow, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    logWs.Cells(nextRow, 2).Value = srcName
    logWs.Cells(nextRow, 3).Value = IIf(InStr(statusMsg, "ERROR") > 0, "ERROR", "OK")
    logWs.Cells(nextRow, 4).Value = rowsWritten
    logWs.Cells(nextRow, 5).Value = statusMsg

    ' Color code
    If InStr(statusMsg, "ERROR") > 0 Then
        logWs.Rows(nextRow).Interior.Color = RGB(255, 199, 199)
    Else
        logWs.Rows(nextRow).Interior.Color = IIf(nextRow Mod 2 = 0, RGB(242, 242, 242), RGB(255, 255, 255))
    End If
End Sub

' ── JSON writers (local copies to avoid module coupling) ─────
Private Function WriteJsonArrayToSheet(json As String, ws As Worksheet) As Long
    Dim objects As Collection
    Set objects = ExtractJsonObjects(json)
    If objects.Count = 0 Then WriteJsonArrayToSheet = 0 : Exit Function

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

    Dim c As Long : c = 1
    For Each k In allKeys
        ws.Cells(1, c).Value = CStr(k) : c = c + 1
    Next k
    ws.Rows(1).Font.Bold = True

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

    WriteJsonArrayToSheet = rowIdx - 2
End Function

Private Function WriteJsonObjectAsKV(json As String, ws As Worksheet) As Long
    ws.Cells(1, 1).Value = "Key"
    ws.Cells(1, 2).Value = "Value"
    ws.Rows(1).Font.Bold = True

    Dim i As Long : i = InStr(json, "{") + 1
    Dim rowIdx As Long : rowIdx = 2

    Do While i <= Len(json)
        Dim ks As Long : ks = InStr(i, json, """")
        If ks = 0 Then Exit Do
        ks = ks + 1
        Dim ke As Long : ke = InStr(ks, json, """")
        Dim fieldKey As String : fieldKey = Mid(json, ks, ke - ks)
        Dim colon As Long : colon = InStr(ke + 1, json, ":") + 1
        Do While Mid(json, colon, 1) = " " : colon = colon + 1 : Loop
        Dim fieldVal As String
        Dim nch As String : nch = Mid(json, colon, 1)
        Dim endPos As Long
        If nch = """" Then
            Dim vs As Long : vs = colon + 1
            Dim j As Long : j = vs
            Do While j <= Len(json)
                If Mid(json, j, 1) = "\" Then : j = j + 2
                ElseIf Mid(json, j, 1) = """" Then : Exit Do
                Else : j = j + 1
                End If
            Loop
            fieldVal = Mid(json, vs, j - vs)
            endPos = j + 1
        Else
            endPos = colon
            Do While endPos <= Len(json)
                Dim ec As String : ec = Mid(json, endPos, 1)
                If ec = "," Or ec = "}" Then Exit Do
                endPos = endPos + 1
            Loop
            fieldVal = Trim(Mid(json, colon, endPos - colon))
        End If
        ws.Cells(rowIdx, 1).Value = fieldKey
        ws.Cells(rowIdx, 2).Value = fieldVal
        rowIdx = rowIdx + 1
        i = endPos
    Loop

    WriteJsonObjectAsKV = rowIdx - 2
End Function

Private Function ExtractJsonObjects(json As String) As Collection
    Dim result As New Collection
    Dim depth As Long : depth = 0
    Dim objStart As Long : objStart = 0
    Dim inStr As Boolean : inStr = False
    Dim i As Long
    For i = 1 To Len(json)
        Dim ch As String : ch = Mid(json, i, 1)
        If ch = """" Then
            inStr = Not inStr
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
        Dim ks As Long : ks = InStr(i, json, """")
        If ks = 0 Then Exit Do
        ks = ks + 1
        Dim ke As Long : ke = InStr(ks, json, """")
        Dim fieldKey As String : fieldKey = Mid(json, ks, ke - ks)
        Dim colon As Long : colon = InStr(ke + 1, json, ":") + 1
        Do While Mid(json, colon, 1) = " " : colon = colon + 1 : Loop
        Dim fieldVal As String
        Dim nch As String : nch = Mid(json, colon, 1)
        Dim endPos As Long
        If nch = """" Then
            Dim vs As Long : vs = colon + 1
            Dim j As Long : j = vs
            Do While j <= Len(json)
                If Mid(json, j, 1) = "\" Then : j = j + 2
                ElseIf Mid(json, j, 1) = """" Then : Exit Do
                Else : j = j + 1
                End If
            Loop
            fieldVal = Mid(json, vs, j - vs)
            endPos = j + 1
        ElseIf nch = "{" Or nch = "[" Then
            fieldVal = "[nested]"
            endPos = colon + 1
        Else
            endPos = colon
            Do While endPos <= Len(json)
                Dim ec As String : ec = Mid(json, endPos, 1)
                If ec = "," Or ec = "}" Then Exit Do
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

Private Function HttpGetSilent(url As String, authToken As String) As String
    On Error GoTo errHandler
    Dim xhr As Object
    Set xhr = CreateObject("MSXML2.XMLHTTP.6.0")
    xhr.Open "GET", url, False
    If authToken <> "" Then xhr.setRequestHeader "Authorization", "Bearer " & authToken
    xhr.setRequestHeader "Accept", "application/json"
    xhr.Send
    HttpGetSilent = xhr.responseText
    Exit Function
errHandler:
    HttpGetSilent = ""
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
