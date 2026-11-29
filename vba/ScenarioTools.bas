Attribute VB_Name = "ScenarioTools"
'==============================================================================
' ScenarioTools: automation for UK_SME_Cyber_Market_Sizing
'
' Import: open the workbook > Alt+F11 > File > Import File > ScenarioTools.bas
'         then File > Save As > Excel Macro-Enabled Workbook (.xlsm).
' First run: Alt+F8 > SetupButtons (adds the buttons to the Summary tab).
'
' All macros work through named ranges (Formulas > Name Manager), so they keep
' working if rows or columns are moved.
'==============================================================================
Option Explicit

Private Const SCEN_SHEET As String = "Scenarios"
Private Const HEADER_ROW As Long = 5          ' scenario names (Base / Low / High)
Private Const FIRST_LEVER_ROW As Long = 6     ' first input lever
Private Const NAME_COL As Long = 3            ' column C holds the named range
Private Const FIRST_SCEN_COL As Long = 4      ' column D
Private Const LAST_SCEN_COL As Long = 6       ' column F
Private Const COMPARE_HEADER_ROW As Long = 20 ' scenario comparison table header

'------------------------------------------------------------------------------
' Apply the scenario picked in the Summary dropdown
'------------------------------------------------------------------------------
Public Sub ApplySelectedScenario()
    Dim scenarioName As String
    Dim ws As Worksheet
    Dim col As Long

    scenarioName = CStr(ThisWorkbook.Names("SelectedScenario").RefersToRange.Value)
    Set ws = ThisWorkbook.Worksheets(SCEN_SHEET)
    col = ScenarioColumn(ws, scenarioName)
    If col = 0 Then
        MsgBox "Scenario '" & scenarioName & "' isn't on the " & SCEN_SHEET & " tab.", vbExclamation, "Apply scenario"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    ApplyColumn ws, col
    Application.ScreenUpdating = True
    MsgBox "Applied the " & scenarioName & " scenario.", vbInformation, "Apply scenario"
End Sub

'------------------------------------------------------------------------------
' Run every scenario, record the outputs, then restore the user's inputs
'------------------------------------------------------------------------------
Public Sub RunAllScenarios()
    Dim ws As Worksheet
    Dim saved As New Collection
    Dim r As Long, col As Long
    Dim nm As String

    Set ws = ThisWorkbook.Worksheets(SCEN_SHEET)

    ' 1. Remember the current inputs so nothing is lost
    r = FIRST_LEVER_ROW
    Do While Len(CStr(ws.Cells(r, NAME_COL).Value)) > 0
        nm = CStr(ws.Cells(r, NAME_COL).Value)
        saved.Add ThisWorkbook.Names(nm).RefersToRange.Value, nm
        r = r + 1
    Loop

    Application.ScreenUpdating = False
    On Error GoTo CleanUp

    ' 2. Apply each scenario and copy its outputs into the comparison table
    For col = FIRST_SCEN_COL To LAST_SCEN_COL
        If Len(CStr(ws.Cells(HEADER_ROW, col).Value)) > 0 Then
            ApplyColumn ws, col
            r = COMPARE_HEADER_ROW + 1
            Do While Left$(CStr(ws.Cells(r, NAME_COL).Value), 4) = "out_"
                ws.Cells(r, col).Value = ThisWorkbook.Names(CStr(ws.Cells(r, NAME_COL).Value)).RefersToRange.Value
                r = r + 1
            Loop
        End If
    Next col
    ThisWorkbook.Names("ScenarioRunStamp").RefersToRange.Value = _
        "Refreshed by RunAllScenarios on " & Format$(Now, "dd mmm yyyy, hh:nn")

CleanUp:
    ' 3. Put the original inputs back, even if something failed
    Dim errNum As Long, errMsg As String
    errNum = Err.Number: errMsg = Err.Description
    On Error Resume Next
    r = FIRST_LEVER_ROW
    Do While Len(CStr(ws.Cells(r, NAME_COL).Value)) > 0
        nm = CStr(ws.Cells(r, NAME_COL).Value)
        ThisWorkbook.Names(nm).RefersToRange.Value = saved(nm)
        r = r + 1
    Loop
    Application.Calculate
    Application.ScreenUpdating = True
    On Error GoTo 0

    If errNum <> 0 Then
        MsgBox "Stopped early: " & errMsg & vbCrLf & "Your inputs have been restored.", vbExclamation, "Run all scenarios"
    Else
        ws.Activate
        ws.Cells(COMPARE_HEADER_ROW, 2).Select
        MsgBox "Scenario comparison updated. Your inputs have been restored.", vbInformation, "Run all scenarios"
    End If
End Sub

'------------------------------------------------------------------------------
' Export Summary, Market size and Outlook as one date-stamped PDF
'------------------------------------------------------------------------------
Public Sub ExportSummaryPDF()
    Dim pdfPath As String

    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "Save the workbook first: the PDF is saved next to it.", vbExclamation, "Export PDF"
        Exit Sub
    End If

    pdfPath = ThisWorkbook.Path & Application.PathSeparator & _
              "SME_Cyber_Market_Summary_" & Format$(Date, "yyyy-mm-dd") & ".pdf"

    ThisWorkbook.Worksheets(Array("Summary", "Market size", "Outlook")).Select
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, _
        Quality:=xlQualityStandard, IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, OpenAfterPublish:=True
    ThisWorkbook.Worksheets("Summary").Select

    MsgBox "Saved: " & pdfPath, vbInformation, "Export PDF"
End Sub

'------------------------------------------------------------------------------
' One-off: add the three buttons to the Summary tab (safe to re-run)
'------------------------------------------------------------------------------
Public Sub SetupButtons()
    Dim ws As Worksheet
    Dim btn As Object
    Dim cell As Range
    Dim i As Long
    Dim captions As Variant, macros As Variant

    Set ws = ThisWorkbook.Worksheets("Summary")
    For i = ws.Buttons.Count To 1 Step -1
        If Left$(ws.Buttons(i).Name, 4) = "btn_" Then ws.Buttons(i).Delete
    Next i

    captions = Array("Apply scenario", "Run all scenarios", "Export PDF")
    macros = Array("ApplySelectedScenario", "RunAllScenarios", "ExportSummaryPDF")

    For i = 0 To 2
        Set cell = ws.Range("B17").Offset(0, i * 2)
        Set btn = ws.Buttons.Add(cell.Left + 2, cell.Top + 4, cell.Resize(1, 2).Width - 6, cell.Height - 8)
        btn.Name = "btn_" & i
        btn.Caption = captions(i)
        btn.OnAction = "'" & ThisWorkbook.Name & "'!" & macros(i)
        btn.Font.Size = 9
    Next i

    MsgBox "Buttons added to the Summary tab.", vbInformation, "Setup"
End Sub

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------
Private Function ScenarioColumn(ws As Worksheet, ByVal scenarioName As String) As Long
    Dim col As Long
    For col = FIRST_SCEN_COL To LAST_SCEN_COL
        If StrComp(CStr(ws.Cells(HEADER_ROW, col).Value), scenarioName, vbTextCompare) = 0 Then
            ScenarioColumn = col
            Exit Function
        End If
    Next col
End Function

Private Sub ApplyColumn(ws As Worksheet, ByVal col As Long)
    Dim r As Long
    r = FIRST_LEVER_ROW
    Do While Len(CStr(ws.Cells(r, NAME_COL).Value)) > 0
        ThisWorkbook.Names(CStr(ws.Cells(r, NAME_COL).Value)).RefersToRange.Value = ws.Cells(r, col).Value
        r = r + 1
    Loop
    Application.Calculate
End Sub
