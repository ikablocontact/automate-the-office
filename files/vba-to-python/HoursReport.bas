Attribute VB_Name = "HoursReport"
Option Explicit

' Monthly hours report.
' Reads employees.csv and every clock_*.csv in the data folder, cleans the rows, adds up regular and
' overtime minutes per employee and writes hours_report.xlsx with two sheets: Summary and Rejected.
'
' NOTE: written for this video, in the usual style of a long Excel macro. It was NOT run:
' the PC used for the video has no desktop Excel. It is shown to be read and to be counted.

Private Const DATA_FOLDER As String = "data\"
Private Const OUT_FOLDER As String = "out\"
Private Const WEEKLY_LIMIT_MIN As Long = 2400

Private mEmp As Object        ' id -> Array(name, site, rate in cents)
Private mReg As Object        ' id -> regular minutes
Private mOt As Object         ' id -> overtime minutes
Private mWeekMin As Object    ' "id|week" -> minutes worked in that week
Private mSeen As Object       ' keys of rows already read (to drop duplicates)
Private mRowsRead As Long
Private mBlank As Long
Private mDups As Long
Private mRejected As Long
Private mShifts As Long
Private wsRej As Worksheet

Public Sub BuildHoursReport()
    Dim wbOut As Workbook
    Dim wsSum As Worksheet
    Dim folder As String
    Dim fileName As String
    Dim fileCount As Long
    Dim startTime As Double
    Dim msg As String

    On Error GoTo ErrHandler
    startTime = Timer
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    folder = ThisWorkbook.Path & "\" & DATA_FOLDER
    InitState
    LoadEmployees folder & "employees.csv"

    Set wbOut = Workbooks.Add
    Set wsSum = wbOut.Worksheets(1)
    wsSum.Name = "Summary"
    Set wsRej = wbOut.Worksheets.Add(After:=wsSum)
    wsRej.Name = "Rejected"
    wsRej.Cells(1, 1).Value = "file"
    wsRej.Cells(1, 2).Value = "emp_id"
    wsRej.Cells(1, 3).Value = "date"
    wsRej.Cells(1, 4).Value = "clock_in"
    wsRej.Cells(1, 5).Value = "clock_out"
    wsRej.Cells(1, 6).Value = "reason"
    Do While wbOut.Worksheets.Count > 2    ' older Excel versions add Sheet2 and Sheet3 to a new workbook
        wbOut.Worksheets(wbOut.Worksheets.Count).Delete
    Loop

    fileName = Dir(folder & "clock_*.csv")
    Do While fileName <> ""
        ImportClockFile folder & fileName, fileName
        fileCount = fileCount + 1
        fileName = Dir
    Loop

    AddUpOvertime
    WriteSummary wsSum
    FormatSheet wsSum
    FormatSheet wsRej

    If Dir(ThisWorkbook.Path & "\" & OUT_FOLDER, vbDirectory) = "" Then
        MkDir ThisWorkbook.Path & "\" & OUT_FOLDER
    End If
    wbOut.SaveAs ThisWorkbook.Path & "\" & OUT_FOLDER & "hours_report.xlsx", xlOpenXMLWorkbook

    msg = "Files read: " & fileCount & vbCrLf
    msg = msg & "Rows read: " & mRowsRead & vbCrLf
    msg = msg & "Blank rows ignored: " & mBlank & vbCrLf
    msg = msg & "Duplicates removed: " & mDups & vbCrLf
    msg = msg & "Rows rejected: " & mRejected & vbCrLf
    msg = msg & "Shifts counted: " & mShifts & vbCrLf
    msg = msg & "Done in " & Format(Timer - startTime, "0.00") & " s"
    MsgBox msg, vbInformation, "Hours report"

CleanUp:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Set mEmp = Nothing
    Set mReg = Nothing
    Set mOt = Nothing
    Set mWeekMin = Nothing
    Set mSeen = Nothing
    Set wsRej = Nothing
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Hours report"
    Resume CleanUp
End Sub

Private Sub InitState()
    Set mEmp = CreateObject("Scripting.Dictionary")
    Set mReg = CreateObject("Scripting.Dictionary")
    Set mOt = CreateObject("Scripting.Dictionary")
    Set mWeekMin = CreateObject("Scripting.Dictionary")
    Set mSeen = CreateObject("Scripting.Dictionary")
    mRowsRead = 0
    mBlank = 0
    mDups = 0
    mRejected = 0
    mShifts = 0
End Sub

Private Sub LoadEmployees(ByVal filePath As String)
    Dim ff As Integer
    Dim textLine As String
    Dim parts() As String
    Dim isHeader As Boolean
    Dim rateCents As Long

    ff = FreeFile
    Open filePath For Input As #ff
    isHeader = True
    Do While Not EOF(ff)
        Line Input #ff, textLine
        If isHeader Then
            isHeader = False
        ElseIf Len(Trim$(textLine)) > 0 Then
            parts = Split(textLine, ";")
            rateCents = CLng(Val(Replace(parts(3), ",", ".")) * 100 + 0.5)
            mEmp.Add UCase$(Trim$(parts(0))), Array(Trim$(parts(1)), Trim$(parts(2)), rateCents)
            mReg.Add UCase$(Trim$(parts(0))), 0&
            mOt.Add UCase$(Trim$(parts(0))), 0&
        End If
    Loop
    Close #ff
End Sub

Private Sub ImportClockFile(ByVal filePath As String, ByVal shortName As String)
    Dim ff As Integer
    Dim textLine As String
    Dim parts() As String
    Dim isHeader As Boolean

    ff = FreeFile
    Open filePath For Input As #ff
    isHeader = True
    Do While Not EOF(ff)
        Line Input #ff, textLine
        If isHeader Then
            isHeader = False
        ElseIf Len(Trim$(textLine)) > 0 Then
            mRowsRead = mRowsRead + 1
            parts = Split(textLine, ";")
            If UBound(parts) < 4 Then
                RejectRow shortName, textLine, "", "", "", "bad or missing time"
            Else
                ProcessRow parts, shortName
            End If
        End If
    Loop
    Close #ff
End Sub

Private Sub ProcessRow(ByRef parts() As String, ByVal shortName As String)
    Dim empId As String
    Dim key As String
    Dim startDt As Date
    Dim endDt As Date
    Dim breakMin As Long
    Dim minutes As Long
    Dim weekKey As String

    empId = UCase$(Trim$(parts(0)))
    If Len(empId) = 0 Then
        mBlank = mBlank + 1
        Exit Sub
    End If

    key = shortName & "|" & empId & "|" & parts(1) & "|" & parts(2) & "|" & parts(3) & "|" & parts(4)
    If mSeen.Exists(key) Then
        mDups = mDups + 1
        Exit Sub
    End If
    mSeen.Add key, True

    If Not mEmp.Exists(empId) Then
        RejectRow shortName, empId, parts(1), parts(2), parts(3), "unknown employee"
        Exit Sub
    End If

    If Not TryParseStamp(parts(1), parts(2), startDt) Or Not TryParseStamp(parts(1), parts(3), endDt) Then
        RejectRow shortName, empId, parts(1), parts(2), parts(3), "bad or missing time"
        Exit Sub
    End If
    If endDt < startDt Then endDt = endDt + 1

    breakMin = 0
    If IsNumeric(Trim$(parts(4))) Then breakMin = CLng(Trim$(parts(4)))
    minutes = DateDiff("n", startDt, endDt) - breakMin
    If minutes <= 0 Then
        RejectRow shortName, empId, parts(1), parts(2), parts(3), "bad or missing time"
        Exit Sub
    End If

    ' vbMonday + vbFirstFourDays gives the ISO week number
    weekKey = empId & "|" & DatePart("ww", startDt, vbMonday, vbFirstFourDays)
    If mWeekMin.Exists(weekKey) Then
        mWeekMin(weekKey) = mWeekMin(weekKey) + minutes
    Else
        mWeekMin.Add weekKey, minutes
    End If
    mShifts = mShifts + 1
End Sub

Private Function TryParseStamp(ByVal dateText As String, ByVal timeText As String, ByRef result As Date) As Boolean
    Dim d() As String
    Dim t() As String

    TryParseStamp = False
    d = Split(Trim$(dateText), "/")
    t = Split(Trim$(timeText), ":")
    If UBound(d) <> 2 Or UBound(t) <> 1 Then Exit Function
    If Not IsNumeric(d(0)) Or Not IsNumeric(d(1)) Or Not IsNumeric(d(2)) Then Exit Function
    If Not IsNumeric(t(0)) Or Not IsNumeric(t(1)) Then Exit Function
    If CLng(d(0)) < 1 Or CLng(d(0)) > 31 Then Exit Function
    If CLng(d(1)) < 1 Or CLng(d(1)) > 12 Then Exit Function
    If CLng(t(0)) < 0 Or CLng(t(0)) > 23 Then Exit Function
    If CLng(t(1)) < 0 Or CLng(t(1)) > 59 Then Exit Function
    result = DateSerial(CLng(d(2)), CLng(d(1)), CLng(d(0))) + TimeSerial(CLng(t(0)), CLng(t(1)), 0)
    TryParseStamp = True
End Function

Private Sub RejectRow(ByVal shortName As String, ByVal empId As String, ByVal dateText As String, _
                      ByVal inText As String, ByVal outText As String, ByVal reason As String)
    Dim r As Long

    r = wsRej.Cells(wsRej.Rows.Count, 1).End(xlUp).Row + 1
    wsRej.Cells(r, 1).Value = shortName
    wsRej.Cells(r, 2).Value = empId
    wsRej.Cells(r, 3).NumberFormat = "@"
    wsRej.Cells(r, 3).Value = dateText
    wsRej.Cells(r, 4).NumberFormat = "@"
    wsRej.Cells(r, 4).Value = inText
    wsRej.Cells(r, 5).NumberFormat = "@"
    wsRej.Cells(r, 5).Value = outText
    wsRej.Cells(r, 6).Value = reason
    mRejected = mRejected + 1
End Sub

Private Sub AddUpOvertime()
    Dim key As Variant
    Dim parts() As String
    Dim minutes As Long
    Dim over As Long

    For Each key In mWeekMin.Keys
        parts = Split(CStr(key), "|")
        minutes = mWeekMin(key)
        over = minutes - WEEKLY_LIMIT_MIN
        If over < 0 Then over = 0
        mOt(parts(0)) = mOt(parts(0)) + over
        mReg(parts(0)) = mReg(parts(0)) + (minutes - over)
    Next key
End Sub

Private Sub WriteSummary(ByVal ws As Worksheet)
    Dim ids() As String
    Dim i As Long
    Dim j As Long
    Dim n As Long
    Dim tmp As String
    Dim k As Variant
    Dim info As Variant
    Dim r As Long
    Dim cents As Long
    Dim totReg As Long
    Dim totOt As Long
    Dim totCents As Long

    n = mEmp.Count
    ReDim ids(1 To n)
    i = 0
    For Each k In mEmp.Keys
        i = i + 1
        ids(i) = CStr(k)
    Next k

    ' sort the ids (bubble sort)
    For i = 1 To n - 1
        For j = 1 To n - i
            If ids(j) > ids(j + 1) Then
                tmp = ids(j)
                ids(j) = ids(j + 1)
                ids(j + 1) = tmp
            End If
        Next j
    Next i

    ws.Cells(1, 1).Value = "ID"
    ws.Cells(1, 2).Value = "Employee"
    ws.Cells(1, 3).Value = "Site"
    ws.Cells(1, 4).Value = "Regular hours"
    ws.Cells(1, 5).Value = "Overtime hours"
    ws.Cells(1, 6).Value = "Cost (EUR)"

    r = 1
    For i = 1 To n
        r = r + 1
        info = mEmp(ids(i))
        cents = ((mReg(ids(i)) * 2 + mOt(ids(i)) * 3) * info(2) + 60) \ 120
        ws.Cells(r, 1).Value = ids(i)
        ws.Cells(r, 2).Value = info(0)
        ws.Cells(r, 3).Value = info(1)
        ws.Cells(r, 4).Value = mReg(ids(i)) / 60
        ws.Cells(r, 5).Value = mOt(ids(i)) / 60
        ws.Cells(r, 6).Value = cents / 100
        totReg = totReg + mReg(ids(i))
        totOt = totOt + mOt(ids(i))
        totCents = totCents + cents
    Next i

    r = r + 1
    ws.Cells(r, 1).Value = "Total"
    ws.Cells(r, 4).Value = totReg / 60
    ws.Cells(r, 5).Value = totOt / 60
    ws.Cells(r, 6).Value = totCents / 100
    ws.Rows(r).Font.Bold = True
    ws.Range(ws.Cells(2, 4), ws.Cells(r, 6)).NumberFormat = "#,##0.00"
End Sub

Private Sub FormatSheet(ByVal ws As Worksheet)
    Dim c As Long
    Dim lastCol As Long

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        ws.Cells(1, c).Font.Bold = True
        ws.Columns(c).ColumnWidth = 18
    Next c
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub
