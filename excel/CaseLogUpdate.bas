Attribute VB_Name = "CaseLogUpdate"
Option Explicit

' Case Log - "Update Tags" button.
' Flow: this macro -> AppleScript bridge (CaseLogAI.scpt) -> tools/case_log_ai.py -> Claude.
' Data travels as text: records split by Chr(30), fields by Chr(31). Results come back
' as tab-separated lines (STATUS / CASE / THEME).

Private Const BRIDGE As String = "CaseLogAI.scpt"
Private Const LOG_SHEET As String = "Case Log"
Private Const THEME_SHEET As String = "Theme Tracker"
Private Const XL_MACRO_FORMAT As Long = 52   ' .xlsm

' ---------------------------------------------------------------- buttons

Public Sub UpdateTags()
    RunUpdate False
End Sub

Public Sub RetagAllCases()
    If MsgBox("Ask Claude to re-read and re-tag EVERY case from scratch?" & vbLf & vbLf & _
              "Your manual Add / Remove tags are kept. This can take a few minutes.", _
              vbYesNo + vbQuestion, "Re-tag all cases") = vbYes Then RunUpdate True
End Sub

' Run once after importing this module: adds the buttons and saves as .xlsm
Public Sub SetupCaseLog()
    Dim ping As String
    AddButton ThisWorkbook.Worksheets(LOG_SHEET), "btnUpdateTags", "Update Tags (AI)", "UpdateTags", "F1", 0, RGB(31, 56, 100)
    AddButton ThisWorkbook.Worksheets(LOG_SHEET), "btnRetagAll", "Re-tag All Cases", "RetagAllCases", "F1", 165, RGB(118, 118, 118)
    AddButton ThisWorkbook.Worksheets(THEME_SHEET), "btnUpdateTags2", "Update Tags (AI)", "UpdateTags", "D1", 0, RGB(31, 56, 100)

    On Error Resume Next
    ping = AppleScriptTask(BRIDGE, "Ping", "")
    On Error GoTo 0

    If ThisWorkbook.FileFormat <> XL_MACRO_FORMAT Then
        Dim newPath As String, baseName As String
        baseName = ThisWorkbook.Name
        If InStrRev(baseName, ".") > 0 Then baseName = Left(baseName, InStrRev(baseName, ".") - 1)
        newPath = ThisWorkbook.Path & Application.PathSeparator & baseName & ".xlsm"
        Application.DisplayAlerts = False
        ThisWorkbook.SaveAs Filename:=newPath, FileFormat:=XL_MACRO_FORMAT
        Application.DisplayAlerts = True
    Else
        ThisWorkbook.Save
    End If

    If ping = "pong" Then
        MsgBox "All set! Buttons added and the file is saved as " & ThisWorkbook.Name & "." & vbLf & vbLf & _
               "From now on, open " & ThisWorkbook.Name & " and click Update Tags after adding cases.", _
               vbInformation, "Case Log"
    Else
        MsgBox "Buttons added and file saved, but the AI bridge (" & BRIDGE & ") wasn't found." & vbLf & vbLf & _
               "Ask Claude to reinstall it into ~/Library/Application Scripts/com.microsoft.Excel/", _
               vbExclamation, "Case Log"
    End If
End Sub

' ---------------------------------------------------------------- main

Private Sub RunUpdate(forceAll As Boolean)
    Dim lo As ListObject, th As ListObject
    Dim RS As String, US As String, payload As String, result As String
    Dim r As Long, i As Long, j As Long
    Dim calcMode As Long, settingsChanged As Boolean
    Dim lines() As String, f() As String
    Dim status As String, msg As String, v As String
    Dim caseLines As New Collection, themeLines As New Collection
    Dim c As Range, item As Variant

    RS = Chr(30): US = Chr(31)
    On Error GoTo Fail
    Set lo = ThisWorkbook.Worksheets(LOG_SHEET).ListObjects("Cases")
    Set th = ThisWorkbook.Worksheets(THEME_SHEET).ListObjects("Themes")

    ' 1. Package everything the AI helper needs
    payload = "OPT" & US & IIf(forceAll, "1", "0")
    For Each c In ThisWorkbook.Worksheets("Lists").Range("C2:C200").Cells
        If Len(Trim(S(c.Value))) > 0 Then payload = payload & RS & "P" & US & S(c.Value)
    Next c
    If Not th.DataBodyRange Is Nothing Then
        For r = 1 To th.ListRows.Count
            If Len(Trim(S(TV(th, r, "Theme")))) > 0 Then
                payload = payload & RS & "T" & US & S(TV(th, r, "Theme")) & US & S(TV(th, r, "Type")) & _
                    US & S(TV(th, r, "Category")) & US & S(TV(th, r, "Definition")) & _
                    US & S(TV(th, r, "Status")) & US & S(TV(th, r, "Rename To"))
            End If
        Next r
    End If
    If Not lo.DataBodyRange Is Nothing Then
        For r = 1 To lo.ListRows.Count
            payload = payload & RS & "C" & US & r & US & DateText(TV(lo, r, "Date")) & _
                US & S(TV(lo, r, "Industry")) & US & S(TV(lo, r, "Core Problems")) & _
                US & S(TV(lo, r, "What Went Well")) & US & S(TV(lo, r, "To Improve")) & _
                US & S(TV(lo, r, "Add Tags (manual)")) & US & S(TV(lo, r, "Remove Tags (manual)")) & _
                US & S(TV(lo, r, "_AIStrengths")) & US & S(TV(lo, r, "_AIGaps")) & US & S(TV(lo, r, "_NotesSig"))
        Next r
    End If

    ' 2. Ask Claude (through the AppleScript bridge)
    Application.StatusBar = "Claude is reading your case notes... (about 20-60 seconds)"
    Application.Cursor = xlWait
    result = AppleScriptTask(BRIDGE, "RunCaseLogUpdate", payload)
    Application.Cursor = xlDefault
    Application.StatusBar = False

    ' 3. Read the answer
    lines = Split(Replace(result, vbCr, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(lines(i)) > 0 Then
            f = Split(lines(i), vbTab)
            Select Case f(0)
                Case "STATUS"
                    status = f(1)
                    If UBound(f) >= 2 Then msg = f(2)
                Case "CASE": caseLines.Add lines(i)
                Case "THEME": themeLines.Add lines(i)
            End Select
        End If
    Next i
    If status <> "OK" Then
        If status = "" Then msg = "No answer from the AI helper. " & Left(result, 300)
        MsgBox "The update didn't finish, nothing was changed." & vbLf & vbLf & msg, vbExclamation, "Case Log"
        Exit Sub
    End If

    ' 4. Write results back
    calcMode = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    settingsChanged = True

    For Each item In caseLines
        f = Split(item, vbTab)       ' CASE|row|strengths|gaps|ai_s|ai_g|add|remove|sig|last|problems
        ReDim Preserve f(0 To 10)
        r = CLng(Val(f(1)))
        If r >= 1 And r <= lo.ListRows.Count Then
            PutText TC(lo, r, "Strength Tags"), f(2)
            PutText TC(lo, r, "Improvement Tags"), f(3)
            PutText TC(lo, r, "_AIStrengths"), f(4)
            PutText TC(lo, r, "_AIGaps"), f(5)
            PutText TC(lo, r, "Add Tags (manual)"), f(6)
            PutText TC(lo, r, "Remove Tags (manual)"), f(7)
            PutText TC(lo, r, "_NotesSig"), f(8)
            If Len(f(9)) > 0 Then
                TC(lo, r, "Last Tagged").NumberFormat = "@"
                TC(lo, r, "Last Tagged").Value = f(9)
            End If
            If Len(f(10)) > 0 And f(10) <> S(TV(lo, r, "Core Problems")) Then PutText TC(lo, r, "Core Problems"), f(10)
        End If
    Next item

    If themeLines.Count > 0 Then
        Do While th.ListRows.Count > themeLines.Count
            th.ListRows(th.ListRows.Count).Delete
        Loop
        Do While th.ListRows.Count < themeLines.Count
            th.ListRows.Add
        Loop
        For i = 1 To themeLines.Count
            f = Split(themeLines(i), vbTab)
            ReDim Preserve f(0 To 12)
            For j = 1 To 12
                v = f(j)
                Set c = th.DataBodyRange.Cells(i, j)
                If Left(v, 1) = "=" Then
                    c.Formula2 = v
                Else
                    PutText c, v
                End If
            Next j
        Next i
    End If

    Application.Calculation = calcMode
    Application.Calculate
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    settingsChanged = False

    If ThisWorkbook.FileFormat = XL_MACRO_FORMAT Then ThisWorkbook.Save
    MsgBox msg, vbInformation, "Case Log updated"
    Exit Sub

Fail:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If settingsChanged Then
        Application.Calculation = calcMode
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
    If Err.Number <> 0 Then
        MsgBox "Something went wrong: " & Err.Description & vbLf & vbLf & _
               "If it mentions a script, the AI bridge (" & BRIDGE & ") may be missing. " & _
               "Check workflows/case_log.md for the fix.", vbExclamation, "Case Log"
    End If
End Sub

' ---------------------------------------------------------------- helpers

Private Function S(v As Variant) As String
    If IsError(v) Then
        S = ""
    ElseIf IsEmpty(v) Or IsNull(v) Then
        S = ""
    Else
        S = CStr(v)
    End If
    S = Replace(Replace(S, Chr(30), " "), Chr(31), " ")
End Function

Private Function DateText(v As Variant) As String
    DateText = ""
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsDate(v) Then DateText = Format(CDate(v), "yyyy-mm-dd")
End Function

Private Function TV(t As ListObject, r As Long, colName As String) As Variant
    TV = t.DataBodyRange.Cells(r, t.ListColumns(colName).Index).Value
End Function

Private Function TC(t As ListObject, r As Long, colName As String) As Range
    Set TC = t.DataBodyRange.Cells(r, t.ListColumns(colName).Index)
End Function

Private Sub PutText(cell As Range, ByVal v As String)
    If Len(v) = 0 Then
        If Not IsEmpty(cell.Value) Then cell.ClearContents
    Else
        If InStr("=+-@", Left(v, 1)) > 0 Then v = "'" & v   ' keep text from being read as a formula
        If S(cell.Value) <> v Then cell.Value = v
    End If
End Sub

Private Sub AddButton(ws As Worksheet, nm As String, caption As String, macroName As String, _
                      anchor As String, offsetX As Single, fillColor As Long)
    Dim shp As Shape, a As Range
    On Error Resume Next
    ws.Shapes(nm).Delete
    On Error GoTo 0
    Set a = ws.Range(anchor)
    Set shp = ws.Shapes.AddShape(5, a.Left + offsetX, a.Top + 4, 155, 30)   ' rounded rectangle
    shp.Name = nm
    shp.Fill.ForeColor.RGB = fillColor
    shp.Line.Visible = 0
    With shp.TextFrame2
        .TextRange.Text = caption
        .TextRange.Font.Size = 12
        .TextRange.Font.Bold = -1
        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextRange.ParagraphFormat.Alignment = 2
        .VerticalAnchor = 3
    End With
    shp.Placement = 3
    shp.OnAction = macroName
End Sub
