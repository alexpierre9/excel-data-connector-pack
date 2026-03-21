' ============================================================
' MODULE: SqlOdbcConnector
' Excel Data Connector Pack — BabTech
' Version: 1.1.0
' Description: Run SQL queries against any ODBC data source —
'              SQL Server, MySQL, PostgreSQL, SQLite, Access,
'              or any DSN-configured database.
'              Results land directly in your spreadsheet.
'
' SETUP:
'   1. Tools > References > Microsoft ActiveX Data Objects 6.1
'      (ADODB — usually already available in Windows Excel)
'   2. Configure your connection string (see examples below)
'   3. Call RunSqlQuery() or use the interactive wizard
'
' QUICK EXAMPLES:
'   ' SQL Server (Windows auth):
'   Call RunSqlQuery("SELECT TOP 100 * FROM Sales", _
'       "Provider=SQLOLEDB;Server=MY_SERVER;Database=MyDB;Trusted_Connection=Yes;")
'
'   ' MySQL:
'   Call RunSqlQuery("SELECT * FROM orders LIMIT 100", _
'       "Driver={MySQL ODBC 8.0};Server=localhost;Port=3306;Database=mydb;User=root;Password=secret;")
'
'   ' SQLite (via ODBC driver):
'   Call RunSqlQuery("SELECT * FROM products", _
'       "Driver={SQLite3 ODBC Driver};Database=C:\data\mydb.sqlite;")
'
' ============================================================

Option Explicit

' ── CONFIG ──────────────────────────────────────────────────
Private Const CONFIG_SHEET  As String = "SQL_Config"
Private Const OUTPUT_SHEET  As String = "SQL_Results"
Private Const MAX_ROWS      As Long   = 10000   ' Safety cap
' ────────────────────────────────────────────────────────────

Private g_ConnString As String

' ── PUBLIC: Set connection string at runtime ─────────────────
Public Sub SetSqlConnection(connString As String)
    g_ConnString = connString
End Sub

' ── PRIVATE: Get connection string (config sheet > runtime) ──
Private Function GetConnString() As String
    If g_ConnString <> "" Then GetConnString = g_ConnString : Exit Function
    On Error Resume Next
    Dim v As String
    v = ThisWorkbook.Sheets(CONFIG_SHEET).Range("B4").Value
    On Error GoTo 0
    GetConnString = v
End Function

Private Function GetSavedQuery() As String
    On Error Resume Next
    Dim v As String
    v = ThisWorkbook.Sheets(CONFIG_SHEET).Range("B7").Value
    On Error GoTo 0
    GetSavedQuery = v
End Function

' ── PUBLIC: Create the config + query sheet ──────────────────
Public Sub CreateSqlConfigSheet()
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
        .Value = "SQL / ODBC Connector — Configuration"
        .Font.Bold = True
        .Font.Size = 13
    End With

    ' Config section
    ws.Range("A3").Value = "CONNECTION STRING"
    ws.Range("A3").Font.Bold = True

    ws.Range("A4").Value = "Connection String:"
    ws.Range("B4").Value = ""

    ws.Range("A6").Value = "SQL QUERY"
    ws.Range("A6").Font.Bold = True

    ws.Range("A7").Value = "Query:"
    ws.Range("B7").Value = "SELECT * FROM your_table LIMIT 100"

    ws.Range("A9").Value = "Output Sheet:"
    ws.Range("B9").Value = OUTPUT_SHEET

    ' Format
    ws.Range("A4:B4").Interior.Color = RGB(230, 230, 230)
    ws.Range("A7:B7").Interior.Color = RGB(230, 230, 230)
    ws.Range("A9:B9").Interior.Color = RGB(230, 230, 230)

    ' Example connection strings
    ws.Range("A11").Value = "EXAMPLE CONNECTION STRINGS:"
    ws.Range("A11").Font.Bold = True

    ws.Range("A12").Value = "SQL Server (Windows auth):"
    ws.Range("B12").Value = "Provider=SQLOLEDB;Server=SERVER_NAME;Database=DB_NAME;Trusted_Connection=Yes;"

    ws.Range("A13").Value = "SQL Server (username/password):"
    ws.Range("B13").Value = "Provider=SQLOLEDB;Server=SERVER;Database=DB;User Id=USER;Password=PASS;"

    ws.Range("A14").Value = "MySQL:"
    ws.Range("B14").Value = "Driver={MySQL ODBC 8.0};Server=localhost;Port=3306;Database=mydb;User=root;Password=PASS;"

    ws.Range("A15").Value = "PostgreSQL:"
    ws.Range("B15").Value = "Driver={PostgreSQL Unicode};Server=localhost;Port=5432;Database=mydb;Uid=postgres;Pwd=PASS;"

    ws.Range("A16").Value = "SQLite:"
    ws.Range("B16").Value = "Driver={SQLite3 ODBC Driver};Database=C:\path\to\mydb.sqlite;"

    ws.Range("A17").Value = "MS Access:"
    ws.Range("B17").Value = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\path\to\mydb.accdb;"

    ws.Range("A11:B17").Font.Italic = True
    ws.Range("A11").Font.Italic = False

    ws.Columns("A:B").AutoFit
    ws.Range("B12:B17").ColumnWidth = 80

    MsgBox "Config sheet created! Fill in your connection string and query, then run RunSqlQuery.", _
           vbInformation, "SQL Config Ready"
End Sub

' ── PUBLIC: Run SQL query (interactive or scripted) ──────────
Public Sub RunSqlQuery( _
    Optional sql          As String = "", _
    Optional connString   As String = "", _
    Optional outputSheet  As String = "" _
)
    ' Resolve parameters
    If connString = "" Then connString = GetConnString()
    If connString = "" Then
        connString = InputBox("Paste your ODBC connection string:", "SQL Connector", _
            "Provider=SQLOLEDB;Server=SERVER;Database=DB;Trusted_Connection=Yes;")
        If connString = "" Then Exit Sub
    End If

    If sql = "" Then sql = GetSavedQuery()
    If sql = "" Then
        sql = InputBox("Enter your SQL query:", "SQL Query", "SELECT * FROM your_table")
        If sql = "" Then Exit Sub
    End If

    If outputSheet = "" Then
        On Error Resume Next
        outputSheet = ThisWorkbook.Sheets(CONFIG_SHEET).Range("B9").Value
        On Error GoTo 0
        If outputSheet = "" Then outputSheet = OUTPUT_SHEET
    End If

    ' Connect via ADODB
    Dim conn As Object
    Dim rs   As Object

    On Error GoTo ConnErr
    Set conn = CreateObject("ADODB.Connection")
    conn.Open connString

    On Error GoTo QueryErr
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, conn, 1, 1  ' adOpenKeyset, adLockReadOnly

    If rs.EOF Then
        MsgBox "Query returned no rows.", vbInformation, "SQL Query"
        rs.Close
        conn.Close
        Exit Sub
    End If

    ' Write to sheet
    Dim ws As Worksheet
    Set ws = EnsureSheet(outputSheet)
    ws.Cells.Clear

    ' Write column headers
    Dim i As Integer
    For i = 0 To rs.Fields.Count - 1
        With ws.Cells(1, i + 1)
            .Value = rs.Fields(i).Name
            .Font.Bold = True
            .Interior.Color = RGB(31, 73, 125)
            .Font.Color = RGB(255, 255, 255)
        End With
    Next i

    ' Write data rows
    Dim rowNum As Long : rowNum = 2
    Do While Not rs.EOF And rowNum <= MAX_ROWS + 1
        For i = 0 To rs.Fields.Count - 1
            Dim cellVal As Variant
            cellVal = rs.Fields(i).Value
            If IsNull(cellVal) Then cellVal = ""
            ws.Cells(rowNum, i + 1).Value = cellVal
        Next i
        rs.MoveNext
        rowNum = rowNum + 1
    Loop

    rs.Close
    conn.Close

    ' Format
    ws.Columns.AutoFit

    ' Add border to data range
    With ws.Range(ws.Cells(1, 1), ws.Cells(rowNum - 1, rs.Fields.Count))
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(200, 200, 200)
    End With

    ' Zebra striping
    Dim r As Long
    For r = 2 To rowNum - 1
        If r Mod 2 = 0 Then
            ws.Rows(r).Interior.Color = RGB(242, 242, 242)
        End If
    Next r

    Dim resultCount As Long : resultCount = rowNum - 2
    Dim msg As String
    msg = "Query complete! " & resultCount & " rows written to '" & outputSheet & "'."
    If resultCount >= MAX_ROWS Then
        msg = msg & vbCrLf & "(Results capped at " & MAX_ROWS & " rows — refine your WHERE clause for more precision.)"
    End If
    MsgBox msg, vbInformation, "SQL Query Complete"

    ' Switch to result sheet
    ws.Activate
    Exit Sub

ConnErr:
    MsgBox "Connection failed:" & vbCrLf & Err.Description & vbCrLf & vbCrLf & _
           "Check your connection string and ensure the database is reachable.", _
           vbCritical, "Connection Error"
    Exit Sub

QueryErr:
    MsgBox "Query error:" & vbCrLf & Err.Description, vbCritical, "SQL Error"
    On Error Resume Next
    If Not conn Is Nothing Then conn.Close
End Sub

' ── PUBLIC: List available DSN connections ───────────────────
Public Sub ListOdbcDsns()
    Dim ws As Worksheet
    Set ws = EnsureSheet("ODBC_Sources")
    ws.Cells.Clear

    ws.Range("A1").Value = "ODBC Data Sources Available on This Machine"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 12

    ws.Range("A3").Value = "DSN Name"
    ws.Range("B3").Value = "Driver"
    ws.Range("A3:B3").Font.Bold = True

    ' Read from Windows registry
    Dim regKey As String
    Dim rowNum As Long : rowNum = 4

    ' User DSNs
    regKey = "HKEY_CURRENT_USER\Software\ODBC\ODBC.INI\ODBC Data Sources"
    Dim wshShell As Object
    Set wshShell = CreateObject("WScript.Shell")

    Dim dsnNames As Variant
    On Error Resume Next
    dsnNames = Split(wshShell.RegRead(regKey), vbCrLf)
    On Error GoTo 0

    ' Use a different approach — query ADODB for sources
    Dim cat As Object
    On Error Resume Next
    Set cat = CreateObject("ADOX.Catalog")
    On Error GoTo 0

    ' Enumerate via WMI as fallback
    Dim objWMI As Object
    Dim colItems As Object
    Dim objItem As Object

    On Error Resume Next
    Set objWMI = GetObject("winmgmts:\\.\root\cimv2")
    Set colItems = objWMI.ExecQuery("SELECT * FROM Win32_ODBCDataSourceAttribute")
    On Error GoTo 0

    If Not colItems Is Nothing Then
        For Each objItem In colItems
            ws.Cells(rowNum, 1).Value = objItem.Name
            ws.Cells(rowNum, 2).Value = objItem.Attribute
            rowNum = rowNum + 1
        Next objItem
    End If

    If rowNum = 4 Then
        ws.Range("A4").Value = "(No DSNs found via WMI — check ODBC Data Source Administrator)"
        ws.Range("A5").Value = "Run: Start → ODBC Data Sources (64-bit)"
    End If

    ws.Columns("A:B").AutoFit
    ws.Activate

    MsgBox "DSN list written to 'ODBC_Sources' sheet.", vbInformation, "ODBC Sources"
End Sub

' ── PUBLIC: Export sheet to SQL INSERT statements ────────────
Public Sub ExportSheetToSqlInserts( _
    Optional tableName   As String = "", _
    Optional sourceSheet As String = "" _
)
    If tableName = "" Then
        tableName = InputBox("Enter the target SQL table name:", "Export to SQL")
        If tableName = "" Then Exit Sub
    End If

    Dim srcWs As Worksheet
    If sourceSheet <> "" Then
        On Error Resume Next
        Set srcWs = ThisWorkbook.Sheets(sourceSheet)
        On Error GoTo 0
    End If
    If srcWs Is Nothing Then Set srcWs = ActiveSheet

    Dim lastRow As Long : lastRow = srcWs.Cells(srcWs.Rows.Count, 1).End(xlUp).Row
    Dim lastCol As Long : lastCol = srcWs.Cells(1, srcWs.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        MsgBox "No data rows found (row 1 = headers, row 2+ = data).", vbExclamation
        Exit Sub
    End If

    ' Build column list from header row
    Dim cols() As String
    ReDim cols(1 To lastCol)
    Dim c As Long
    For c = 1 To lastCol
        cols(c) = srcWs.Cells(1, c).Value
    Next c

    Dim colList As String
    colList = "(" & Join(cols, ", ") & ")"

    ' Output sheet
    Dim outWs As Worksheet
    Set outWs = EnsureSheet("SQL_Inserts")
    outWs.Cells.Clear
    outWs.Range("A1").Value = "-- Generated by Excel SQL Connector — " & Now()
    outWs.Range("A2").Value = "-- Table: " & tableName & " (" & (lastRow - 1) & " rows)"

    Dim r As Long
    For r = 2 To lastRow
        Dim values() As String
        ReDim values(1 To lastCol)
        For c = 1 To lastCol
            Dim v As Variant
            v = srcWs.Cells(r, c).Value
            If IsNumeric(v) And Not IsEmpty(v) Then
                values(c) = CStr(v)
            ElseIf IsEmpty(v) Or IsNull(v) Then
                values(c) = "NULL"
            Else
                ' Escape single quotes
                values(c) = "'" & Replace(CStr(v), "'", "''") & "'"
            End If
        Next c
        outWs.Cells(r + 1, 1).Value = "INSERT INTO " & tableName & " " & colList & _
                                       " VALUES (" & Join(values, ", ") & ");"
    Next r

    outWs.Columns.AutoFit
    outWs.Activate

    MsgBox "Generated " & (lastRow - 1) & " INSERT statements in 'SQL_Inserts' sheet.", _
           vbInformation, "SQL Export Complete"
End Sub

' ── PRIVATE: Ensure sheet exists ────────────────────────────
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
