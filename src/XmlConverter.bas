Attribute VB_Name = "XmlConverter"
' Excel to XML converter
' Shivanesh Kumar - v1.2
' SPDX-License-Identifier: MIT
'
' Setup: import into an empty workbook, run SetupConverter once, save as .xlsm
' EUDAMED mode writes IVDR and IVDD legacy device files for the EUDAMED bulk upload (schema 3.0.30).

Option Explicit

Private Const TOOL_NAME As String = "Excel to XML Converter"
Private Const TOOL_VERSION As String = "1.2"
Private Const TOOL_AUTHOR As String = "Shivanesh Kumar"
Private Const SHEET_NAME As String = "Converter"
Private Const CHECK_SHEET As String = "Check"
Private Const EUD_MAX_PER_FILE As Long = 300
Private Const FMT_EUDAMED As String = "EUDAMED (IVDR / IVDD legacy devices)"
Private Const FMT_SIMPLE As String = "Simple XML"

Private Const LVL_FIX As String = "Must fix"
Private Const LVL_CHECK As String = "Please check"
Private Const LVL_AUTO As String = "Fixed automatically"

Private Type ExportOptions
    EudamedMode As Boolean
    SenderSRN As String
    NodeID As String
    SchemaVersion As String
    AllSheets As Boolean
    HeaderRow As Long
    RootName As String
    RowName As String
    UseAttributes As Boolean
    SkipEmptyCells As Boolean
    UseDisplayedText As Boolean
End Type

Private mBuf() As String
Private mCount As Long

' EUDAMED conversion state
Private mCols As Collection
Private mHeads As Collection
Private mAlts As Collection
Private mLegacy As Boolean
Private mIssueCount As Long
Private mIssueFile() As String
Private mIssueRows() As String
Private mIssueBud() As String
Private mIssueUdi() As String
Private mIssueLevel() As String
Private mIssueMsg() As String
Private mIssueIndex As Collection
Private mCurrentFile As String

Public Sub ConvertExcelFileToXML()
    Dim opt As ExportOptions, files As Variant, f As Variant
    Dim xmlPath As String, errMsg As String, rowCount As Long, result As Long
    Dim okCount As Long, failCount As Long, skipCount As Long
    Dim okList As String, failList As String, lastXml As String, msg As String, lastRows As Long
    Dim oldScreen As Boolean, oldEvents As Boolean, oldAlerts As Boolean, oldSecurity As Long
    Dim data As Variant, firstRow As Long, info As String, mustFix As Long

    If Not LoadSettings(opt) Then Exit Sub

    files = Application.GetOpenFilename( _
        FileFilter:="Excel files (*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv),*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv", _
        Title:="Choose the Excel file(s) to convert to XML", MultiSelect:=True)
    If Not IsArray(files) Then Exit Sub

    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldAlerts = Application.DisplayAlerts
    oldSecurity = Application.AutomationSecurity
    IssuesReset
    On Error GoTo Fail

    For Each f In files
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.DisplayAlerts = False
        Application.AutomationSecurity = 3   ' disable macros in the source files
        Application.Cursor = xlWait
        Application.StatusBar = "Converting " & FileNameOf(CStr(f)) & " ..."

        xmlPath = "": errMsg = "": rowCount = 0: info = ""
        mCurrentFile = FileNameOf(CStr(f))

        If opt.EudamedMode Then
            If ReadSourceData(CStr(f), opt.HeaderRow, data, firstRow, errMsg) Then result = 0 Else result = 2
            RestoreApp oldScreen, oldEvents, oldAlerts, oldSecurity
            If result = 0 Then result = EudSaveFiles(CStr(f), data, firstRow, opt, info, xmlPath, errMsg)
            If result = 0 Then
                okCount = okCount + 1
                okList = okList & vbCrLf & "   - " & info
                lastXml = xmlPath
            ElseIf result = 1 Then
                skipCount = skipCount + 1
            End If
        Else
            result = BuildXmlForFile(CStr(f), opt, rowCount, errMsg)
            RestoreApp oldScreen, oldEvents, oldAlerts, oldSecurity

            If result = 0 Then
                xmlPath = ChooseXmlPath(CStr(f))
                If Len(xmlPath) = 0 Then
                    skipCount = skipCount + 1
                Else
                    On Error Resume Next
                    WriteUtf8 xmlPath, BufText()
                    If Err.Number <> 0 Then
                        errMsg = "the XML file could not be saved (" & Err.Description & ")"
                        result = 2
                    End If
                    On Error GoTo Fail
                    If result = 0 Then
                        okCount = okCount + 1
                        okList = okList & vbCrLf & "   - " & FileNameOf(xmlPath) & "   (" & rowCount & " rows)"
                        lastXml = xmlPath
                        lastRows = rowCount
                    End If
                End If
            End If
        End If

        If result = 2 Then
            failCount = failCount + 1
            failList = failList & vbCrLf & "   - " & FileNameOf(CStr(f)) & ": " & errMsg
        End If
    Next f

    mustFix = IssueTotal(LVL_FIX)
    If mIssueCount > 0 Then WriteCheckSheet

    If okCount > 0 Then msg = "Done! " & okCount & " file(s) converted:" & okList
    If opt.EudamedMode And okCount > 0 Then
        msg = msg & vbCrLf & vbCrLf & "Upload the ""Part 1"" file(s) in EUDAMED first." & vbCrLf & _
              "When they show as successful, upload the ""Part 2"" file(s)."
    End If
    If failCount > 0 Then msg = msg & IIf(Len(msg) > 0, vbCrLf & vbCrLf, "") & _
                                failCount & " file(s) could not be converted:" & failList
    If skipCount > 0 Then msg = msg & IIf(Len(msg) > 0, vbCrLf & vbCrLf, "") & _
                                skipCount & " file(s) skipped."
    If mustFix > 0 Then msg = msg & vbCrLf & vbCrLf & mustFix & " problem(s) in the Excel file need fixing. " & _
                              "Those devices were left out. The check list shows what to change."
    If Len(msg) = 0 Then Exit Sub

    If okCount = 1 And failCount = 0 And Not opt.EudamedMode Then
        SetStatus Format$(Now, "dd-mm-yyyy hh:nn") & "   " & FileNameOf(lastXml) & "  (" & lastRows & " rows)"
    Else
        SetStatus Format$(Now, "dd-mm-yyyy hh:nn") & "   " & okCount & " converted, " & failCount & " failed" & _
                  IIf(mustFix > 0, ", " & mustFix & " to fix", "")
    End If

    If okCount > 0 Then
        If MsgBox(msg & vbCrLf & vbCrLf & "Open the folder with the XML file(s)?", _
                  vbYesNo + IIf(failCount + mustFix > 0, vbExclamation, vbInformation), TOOL_NAME) = vbYes Then
            Shell "explorer.exe /select,""" & lastXml & """", vbNormalFocus
        End If
    Else
        MsgBox msg, vbExclamation, TOOL_NAME
    End If
    If mIssueCount > 0 Then ShowCheckSheet
    Exit Sub

Fail:
    RestoreApp oldScreen, oldEvents, oldAlerts, oldSecurity
    MsgBox "Something went wrong: " & Err.Description, vbCritical, TOOL_NAME
End Sub

Public Sub ShowCheckSheet()
    On Error Resume Next
    ThisWorkbook.Worksheets(CHECK_SHEET).Activate
    ThisWorkbook.Worksheets(CHECK_SHEET).Range("A1").Select
End Sub

Public Sub ShowConverterSheet()
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_NAME).Activate
    ThisWorkbook.Worksheets(SHEET_NAME).Range("A1").Select
End Sub

Public Sub SetupConverter()
    Dim wb As Workbook, ws As Worksheet, cs As Worksheet, i As Long, path As Variant

    Set wb = ThisWorkbook
    If MsgBox("This builds the converter page in the workbook """ & wb.Name & """." & vbCrLf & vbCrLf & _
              "Run it once, in a new empty workbook. Continue?", _
              vbOKCancel + vbQuestion, TOOL_NAME) <> vbOK Then Exit Sub

    Application.ScreenUpdating = False

    Set ws = wb.Worksheets(1)
    Application.DisplayAlerts = False
    For i = wb.Worksheets.Count To 2 Step -1
        If wb.Worksheets(i).Name = CHECK_SHEET Or _
           Application.WorksheetFunction.CountA(wb.Worksheets(i).Cells) = 0 Then wb.Worksheets(i).Delete
    Next i
    Application.DisplayAlerts = True

    On Error Resume Next
    ws.Unprotect
    ws.Name = SHEET_NAME
    On Error GoTo 0

    PrepareSheet ws
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 26
    ws.Columns("C").ColumnWidth = 24
    ws.Columns("D").ColumnWidth = 60

    ' header
    ws.Rows(1).RowHeight = 12
    ws.Rows(2).RowHeight = 36
    With ws.Range("B2")
        .Value = TOOL_NAME
        .Font.Size = 22
        .Font.Bold = True
        .Font.Color = RGB(0, 70, 140)
        .VerticalAlignment = xlBottom
    End With
    With ws.Range("B3")
        .Value = "Turn an Excel file into an XML file in one click."
        .Font.Size = 11
        .Font.Color = RGB(110, 110, 110)
    End With

    ' how to use
    StyleHeading ws.Range("B5"), "How to use"
    ws.Range("B6").Value = "1.   Click the blue button below."
    ws.Range("B7").Value = "2.   Choose the Excel file you want to convert (you can select several at once)."
    ws.Range("B8").Value = "3.   Done. The XML file(s) are saved next to the original. For EUDAMED, upload Part 1 first, then Part 2."

    ' the button
    ws.Rows(9).RowHeight = 8
    ws.Rows(10).RowHeight = 50
    AddButton ws, "btnConvert", ws.Range("B10").Left, ws.Range("B10").Top + 5, 290, 40, _
              "Convert Excel file to XML", "ConvertExcelFileToXML", RGB(0, 102, 204), 13
    With ws.Range("B11")
        .Value = "Button does nothing? Click ""Enable Content"" in the yellow bar at the top of Excel, then try again."
        .Font.Size = 9
        .Font.Italic = True
        .Font.Color = RGB(130, 130, 130)
    End With

    ' last result
    ws.Range("B13").Value = "Last conversion"
    ws.Range("B13").Font.Bold = True
    With ws.Range("C13")
        .Value = "Nothing converted yet"
        .Font.Color = RGB(110, 110, 110)
    End With
    wb.Names.Add Name:="xmlStatus", RefersTo:="='" & ws.Name & "'!$C$13"
    ws.Rows(14).RowHeight = 26
    AddButton ws, "btnCheck", ws.Range("C14").Left, ws.Range("C14").Top + 3, 150, 22, _
              "Show check list", "ShowCheckSheet", RGB(90, 90, 90), 10

    With ws.Range("B16:D16").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(220, 220, 220)
    End With

    ' settings
    StyleHeading ws.Range("B17"), "Settings"
    With ws.Range("B18")
        .Value = "Already set up. Only change these if you were asked to."
        .Font.Size = 9
        .Font.Color = RGB(130, 130, 130)
    End With

    ws.Range("Z1:Z2").Value = Application.Transpose(Array("First sheet", "All sheets"))
    ws.Range("Z3:Z4").Value = Application.Transpose(Array("Elements", "Attributes"))
    ws.Range("Z5:Z6").Value = Application.Transpose(Array("Include", "Leave out"))
    ws.Range("Z7:Z8").Value = Application.Transpose(Array("Raw values", "As shown in Excel"))
    ws.Range("Z9:Z10").Value = Application.Transpose(Array(FMT_EUDAMED, FMT_SIMPLE))
    ws.Columns("Z").Hidden = True

    AddSetting ws, 19, "Output format", FMT_EUDAMED, "cfgFormat", "=$Z$9:$Z$10", _
               "EUDAMED: files for the EUDAMED bulk upload.  Simple XML: one tag per column"
    AddSetting ws, 20, "Header row number", 1, "cfgHeaderRow", "", _
               "The row that holds the column names"

    StyleSubHeading ws.Range("B22"), "EUDAMED"
    AddSetting ws, 23, "Your EUDAMED SRN", "", "cfgSender", "", _
               "The actor you log in to EUDAMED with. Empty = the Manufacturer SRN in the file"
    AddSetting ws, 24, "EUDAMED party ID", "", "cfgNode", "", _
               "Optional. Only if EUDAMED asks for it"
    AddSetting ws, 25, "EUDAMED schema version", "3.0.30", "cfgVersion", "", _
               "Change only when EUDAMED announces a new XSD version"

    StyleSubHeading ws.Range("B27"), "Simple XML"
    AddSetting ws, 28, "Sheets to convert", "First sheet", "cfgSheets", "=$Z$1:$Z$2", _
               "Only the first sheet, or every visible sheet in the file"
    AddSetting ws, 29, "Root element name", "Data", "cfgRoot", "", _
               "The outer tag around everything"
    AddSetting ws, 30, "Row element name", "Row", "cfgRow", "", _
               "The tag around each data row"
    AddSetting ws, 31, "Columns written as", "Elements", "cfgStyle", "=$Z$3:$Z$4", _
               "Elements: <Row><Material>100</Material></Row>   Attributes: <Row Material=""100""/>"
    AddSetting ws, 32, "Empty cells", "Include", "cfgEmpty", "=$Z$5:$Z$6", _
               "Write empty cells as empty tags, or leave them out"
    AddSetting ws, 33, "Values", "Raw values", "cfgValues", "=$Z$7:$Z$8", _
               "Raw values: 1234.5 and 2026-11-25 (best for system uploads)"
    With ws.Range("C20").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="1", Formula2:="1000"
        .ErrorMessage = "Please enter a row number between 1 and 1000."
    End With
    ws.Range("C23:C24").NumberFormat = "@"
    ws.Range("C25").NumberFormat = "@"
    ws.Range("C25").Value = "3.0.30"

    ' footer
    With ws.Range("B36")
        .Value = "Built by " & TOOL_AUTHOR & "   |   Version " & TOOL_VERSION
        .Font.Size = 8
        .Font.Color = RGB(160, 160, 160)
    End With

    ' check list page
    Set cs = wb.Worksheets.Add(After:=ws)
    cs.Name = CHECK_SHEET
    PrepareSheet cs
    BuildCheckSheetLayout cs

    ' look and feel
    For Each cs In wb.Worksheets
        cs.Activate
        With ActiveWindow
            .DisplayGridlines = False
            .DisplayHeadings = False
            .Zoom = 100
            .ScrollRow = 1
            .ScrollColumn = 1
        End With
        cs.Range("A1").Select
    Next cs
    ws.Activate
    ActiveWindow.DisplayWorkbookTabs = False
    ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
    wb.Worksheets(CHECK_SHEET).Protect DrawingObjects:=True, Contents:=True, Scenarios:=True

    On Error Resume Next
    wb.BuiltinDocumentProperties("Title") = TOOL_NAME
    wb.BuiltinDocumentProperties("Author") = TOOL_AUTHOR
    On Error GoTo 0

    Application.ScreenUpdating = True

    If MsgBox("The converter page is ready." & vbCrLf & vbCrLf & _
              "Save it now as a macro-enabled workbook (.xlsm)?", vbYesNo + vbQuestion, TOOL_NAME) = vbYes Then
        path = Application.GetSaveAsFilename(InitialFileName:=TOOL_NAME & ".xlsm", _
                   FileFilter:="Excel Macro-Enabled Workbook (*.xlsm), *.xlsm", Title:="Save the converter")
        If VarType(path) <> vbBoolean Then
            On Error Resume Next
            wb.SaveAs Filename:=CStr(path), FileFormat:=52   ' 52 = .xlsm
            If Err.Number <> 0 Then MsgBox "The file was not saved: " & Err.Description, vbExclamation, TOOL_NAME
            On Error GoTo 0
        End If
    End If
End Sub

Private Sub PrepareSheet(ByVal ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
    ws.Cells.Clear
    ws.Cells.Validation.Delete
    With ws.Cells.Font
        .Name = "Segoe UI"
        .Size = 10
        .Color = RGB(51, 51, 51)
    End With
End Sub

Private Sub BuildCheckSheetLayout(ByVal cs As Worksheet)
    cs.Columns("A").ColumnWidth = 3
    cs.Columns("B").ColumnWidth = 30
    cs.Columns("C").ColumnWidth = 12
    cs.Columns("D").ColumnWidth = 20
    cs.Columns("E").ColumnWidth = 17
    cs.Columns("F").ColumnWidth = 18
    cs.Columns("G").ColumnWidth = 90
    cs.Rows(1).RowHeight = 12
    cs.Rows(2).RowHeight = 34
    With cs.Range("B2")
        .Value = "Check list"
        .Font.Size = 20
        .Font.Bold = True
        .Font.Color = RGB(0, 70, 140)
        .VerticalAlignment = xlBottom
    End With
    With cs.Range("B3")
        .Value = "Results of the last conversion. ""Must fix"" rows were left out of the XML: correct them in the Excel file and convert again."
        .Font.Color = RGB(110, 110, 110)
    End With
    cs.Rows(4).RowHeight = 30
    AddButton cs, "btnBack", cs.Range("B4").Left, cs.Range("B4").Top + 4, 150, 22, _
              "Back to converter", "ShowConverterSheet", RGB(0, 102, 204), 10
    cs.Range("B6:G6").Value = Array("File", "Excel row(s)", "Basic UDI-DI", "UDI-DI", "Type", "What to do")
    With cs.Range("B6:G6")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 70, 140)
    End With
    cs.Range("B7").Value = "Nothing to show yet."
    cs.Range("B7").Font.Color = RGB(130, 130, 130)
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal nm As String, ByVal x As Double, ByVal y As Double, _
                      ByVal w As Double, ByVal h As Double, ByVal caption As String, _
                      ByVal macroName As String, ByVal fillColor As Long, ByVal fontSize As Long)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(5, x, y, w, h)   ' rounded rectangle
    With shp
        .Name = nm
        .Fill.ForeColor.RGB = fillColor
        .Line.Visible = 0
        .Shadow.Visible = 0
        With .TextFrame2
            .VerticalAnchor = 3
            With .TextRange
                .Text = caption
                .Font.Name = "Segoe UI"
                .Font.Size = fontSize
                .Font.Bold = -1
                .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
                .ParagraphFormat.Alignment = 2
            End With
        End With
        .Placement = xlFreeFloating
        .OnAction = macroName
    End With
End Sub

Private Sub StyleHeading(ByVal cell As Range, ByVal text As String)
    cell.Value = text
    cell.Font.Size = 12
    cell.Font.Bold = True
    cell.Font.Color = RGB(0, 70, 140)
End Sub

Private Sub StyleSubHeading(ByVal cell As Range, ByVal text As String)
    cell.Value = text
    cell.Font.Size = 10
    cell.Font.Bold = True
    cell.Font.Color = RGB(90, 90, 90)
End Sub

Private Sub AddSetting(ByVal ws As Worksheet, ByVal r As Long, ByVal label As String, _
                       ByVal value As Variant, ByVal nm As String, ByVal listRef As String, _
                       ByVal hint As String)
    ws.Cells(r, 2).Value = label
    ws.Rows(r).RowHeight = 20
    With ws.Cells(r, 3)
        .Value = value
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(235, 243, 251)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(190, 210, 230)
        .Locked = False
        .Validation.Delete
        If Len(listRef) > 0 Then
            .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=listRef
        End If
    End With
    ws.Cells(r, 2).VerticalAlignment = xlCenter
    With ws.Cells(r, 4)
        .Value = hint
        .Font.Size = 9
        .Font.Color = RGB(130, 130, 130)
        .VerticalAlignment = xlCenter
    End With
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="='" & ws.Name & "'!" & ws.Cells(r, 3).Address
End Sub

Private Function LoadSettings(ByRef opt As ExportOptions) As Boolean
    Dim v As Variant
    On Error GoTo NotSetUp

    v = CfgValue("cfgHeaderRow")
    If Not IsNumeric(v) Then v = 1
    If CLng(v) < 1 Then v = 1
    opt.HeaderRow = CLng(v)
    opt.AllSheets = (CStr(CfgValue("cfgSheets")) = "All sheets")
    opt.RootName = CleanName(CStr(CfgValue("cfgRoot")), "Data")
    opt.RowName = CleanName(CStr(CfgValue("cfgRow")), "Row")
    opt.UseAttributes = (CStr(CfgValue("cfgStyle")) = "Attributes")
    opt.SkipEmptyCells = (CStr(CfgValue("cfgEmpty")) = "Leave out")
    opt.UseDisplayedText = (CStr(CfgValue("cfgValues")) = "As shown in Excel")

    On Error Resume Next
    opt.EudamedMode = (Left$(CStr(CfgValue("cfgFormat")), 7) = "EUDAMED")
    opt.SenderSRN = CleanCode(CStr(CfgValue("cfgSender")))
    opt.NodeID = Trim$(CStr(CfgValue("cfgNode")))
    opt.SchemaVersion = Trim$(CStr(CfgValue("cfgVersion")))
    On Error GoTo 0
    If Len(opt.SchemaVersion) = 0 Then opt.SchemaVersion = "3.0.30"
    LoadSettings = True
    Exit Function

NotSetUp:
    MsgBox "The converter settings were not found." & vbCrLf & _
           "Run the macro ""SetupConverter"" once to build the converter page.", _
           vbExclamation, TOOL_NAME
End Function

Private Function CfgValue(ByVal nm As String) As Variant
    CfgValue = ThisWorkbook.Names(nm).RefersToRange.Value
End Function

Private Sub SetStatus(ByVal text As String)
    Dim cell As Range, wasSaved As Boolean
    On Error Resume Next
    wasSaved = ThisWorkbook.Saved
    Set cell = ThisWorkbook.Names("xmlStatus").RefersToRange
    If cell Is Nothing Then Exit Sub
    cell.Worksheet.Unprotect
    cell.Value = text
    cell.Worksheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
    ThisWorkbook.Saved = wasSaved
End Sub

Private Sub RestoreApp(ByVal scr As Boolean, ByVal ev As Boolean, ByVal al As Boolean, ByVal sec As Long)
    On Error Resume Next
    Application.AutomationSecurity = sec
    Application.DisplayAlerts = al
    Application.EnableEvents = ev
    Application.ScreenUpdating = scr
    Application.Cursor = xlDefault
    Application.StatusBar = False
End Sub

Private Function OpenSource(ByVal srcPath As String, ByRef openedHere As Boolean) As Workbook
    Dim wb As Workbook
    If StrComp(srcPath, ThisWorkbook.FullName, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 1, , "this is the converter itself"
    End If
    Set wb = FindOpenWorkbook(srcPath)
    If wb Is Nothing Then
        Set wb = Workbooks.Open(Filename:=srcPath, UpdateLinks:=0, ReadOnly:=True, _
                                AddToMru:=False, Local:=True)
        openedHere = True
    End If
    Set OpenSource = wb
End Function

Private Function ReadSourceData(ByVal srcPath As String, ByVal headerRow As Long, ByRef data As Variant, _
                                ByRef firstRow As Long, ByRef errMsg As String) As Boolean
    Dim wb As Workbook, ws As Worksheet, rng As Range, openedHere As Boolean

    On Error GoTo Fail
    Set wb = OpenSource(srcPath, openedHere)
    Set ws = FindDeviceSheet(wb, headerRow)
    If Not ws Is Nothing Then Set rng = DataRange(ws, headerRow)
    If rng Is Nothing Then
        errMsg = "no data found. The column names should be in row " & headerRow & ", with the data below them"
    Else
        data = rng.Value
        firstRow = rng.Row
        ReadSourceData = True
    End If
    If openedHere Then wb.Close SaveChanges:=False
    Exit Function

Fail:
    errMsg = Err.Description
    On Error GoTo -1
    On Error Resume Next
    If openedHere Then wb.Close SaveChanges:=False
End Function

' The sheet whose header row holds a "Basic UDI-DI" (IVDR) or "UDI-DI / EUDAMED ID" (IVDD legacy) column,
' otherwise the first visible sheet
Private Function FindDeviceSheet(ByVal wb As Workbook, ByVal headerRow As Long) As Worksheet
    Dim ws As Worksheet, c As Long, lastCol As Long
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
            For c = 1 To lastCol
                Select Case NormHeader(CStr(ws.Cells(headerRow, c).Text))
                Case "basicudidi", "udidieudamedidd"
                    Set FindDeviceSheet = ws
                    Exit Function
                End Select
            Next c
        End If
    Next ws
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            Set FindDeviceSheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function BuildXmlForFile(ByVal srcPath As String, ByRef opt As ExportOptions, _
                                 ByRef rowCount As Long, ByRef errMsg As String) As Long
    Dim wb As Workbook, ws As Worksheet, rng As Range
    Dim openedHere As Boolean, nSheets As Long

    On Error GoTo Fail
    Set wb = OpenSource(srcPath, openedHere)

    BufReset
    BufAdd "<?xml version=""1.0"" encoding=""UTF-8""?>"
    BufAdd "<" & opt.RootName & ">"
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            Set rng = DataRange(ws, opt.HeaderRow)
            If opt.AllSheets Then
                If Not rng Is Nothing Then
                    BufAdd "  <Sheet name=""" & XmlEscape(ws.Name, True) & """>"
                    rowCount = rowCount + WriteRange(rng, opt, "    ")
                    BufAdd "  </Sheet>"
                    nSheets = nSheets + 1
                End If
            Else
                If Not rng Is Nothing Then
                    rowCount = WriteRange(rng, opt, "  ")
                    nSheets = 1
                End If
                Exit For   ' first visible sheet only
            End If
        End If
    Next ws
    BufAdd "</" & opt.RootName & ">"

    If openedHere Then wb.Close SaveChanges:=False
    openedHere = False

    If nSheets = 0 Or rowCount = 0 Then
        errMsg = "no data found. The column names should be in row " & opt.HeaderRow & _
                 ", with the data below them"
        BuildXmlForFile = 2
    End If
    Exit Function

Fail:
    errMsg = Err.Description
    On Error GoTo -1
    On Error Resume Next
    If openedHere Then wb.Close SaveChanges:=False
    BuildXmlForFile = 2
End Function

Private Function FindOpenWorkbook(ByVal fullPath As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, fullPath, vbTextCompare) = 0 Then
            Set FindOpenWorkbook = wb
            Exit Function
        End If
    Next wb
End Function

Private Function DataRange(ByVal ws As Worksheet, ByVal headerRow As Long) As Range
    Dim ur As Range, lastRow As Long, firstCol As Long, lastCol As Long
    Set ur = ws.UsedRange
    lastRow = ur.Row + ur.Rows.Count - 1
    If headerRow >= lastRow Then Exit Function
    firstCol = ur.Column
    lastCol = ur.Column + ur.Columns.Count - 1
    Set DataRange = ws.Range(ws.Cells(headerRow, firstCol), ws.Cells(lastRow, lastCol))
End Function

Private Function ChooseXmlPath(ByVal srcPath As String) As String
    Dim p As Long, target As String

    p = InStrRev(srcPath, Application.PathSeparator)
    target = Left$(srcPath, p) & BaseFileName(Mid$(srcPath, p + 1)) & ".xml"
    If Not FileExists(target) Then
        ChooseXmlPath = target
        Exit Function
    End If

    Select Case MsgBox("An XML file with this name already exists:" & vbCrLf & _
                       FileNameOf(target) & vbCrLf & vbCrLf & _
                       "Yes" & vbTab & "=  replace it" & vbCrLf & _
                       "No" & vbTab & "=  save it under a different name" & vbCrLf & _
                       "Cancel" & vbTab & "=  skip this file", _
                       vbYesNoCancel + vbQuestion, TOOL_NAME)
        Case vbYes: ChooseXmlPath = target
        Case vbNo:  ChooseXmlPath = AskSavePath(target)
        Case Else:  ChooseXmlPath = ""
    End Select
End Function

Private Function AskSavePath(ByVal initial As String) As String
    Dim path As Variant
    Do
        path = Application.GetSaveAsFilename(InitialFileName:=initial, _
                   FileFilter:="XML files (*.xml), *.xml", Title:="Save the XML file as")
        If VarType(path) = vbBoolean Then Exit Function
        If Not FileExists(CStr(path)) Then Exit Do
        If MsgBox("This file already exists:" & vbCrLf & FileNameOf(CStr(path)) & vbCrLf & vbCrLf & _
                  "Replace it?", vbYesNo + vbExclamation, TOOL_NAME) = vbYes Then Exit Do
    Loop
    AskSavePath = CStr(path)
End Function

Private Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir$(path)) > 0)
End Function

Private Function FileNameOf(ByVal path As String) As String
    FileNameOf = Mid$(path, InStrRev(path, Application.PathSeparator) + 1)
End Function

Private Function BaseFileName(ByVal fileName As String) As String
    Dim p As Long
    p = InStrRev(fileName, ".")
    If p > 1 Then BaseFileName = Left$(fileName, p - 1) Else BaseFileName = fileName
End Function

' ---------------------------------------------------------------------------
' EUDAMED: saving and the check list
' ---------------------------------------------------------------------------
Private Function EudSaveFiles(ByVal srcPath As String, ByRef data As Variant, ByVal firstRow As Long, _
                              ByRef opt As ExportOptions, ByRef info As String, ByRef lastPath As String, _
                              ByRef errMsg As String) As Long
    Dim devices As Collection, extras As Collection, paths As Collection
    Dim mfSRN As String, sender As String, basePath As String, p As Long
    Dim n1 As Long, n2 As Long, i As Long, existing As String, pth As Variant

    Set devices = New Collection
    Set extras = New Collection
    If Not EudConvert(data, firstRow, devices, extras, mfSRN, errMsg) Then
        EudSaveFiles = 2
        Exit Function
    End If
    If devices.Count + extras.Count = 0 Then
        errMsg = "nothing could be converted, see the check list"
        EudSaveFiles = 2
        Exit Function
    End If

    sender = opt.SenderSRN
    If Len(sender) = 0 Then sender = mfSRN

    p = InStrRev(srcPath, Application.PathSeparator)
    basePath = Left$(srcPath, p) & BaseFileName(Mid$(srcPath, p + 1))
    n1 = ChunkCount(devices.Count)
    n2 = ChunkCount(extras.Count)

    Set paths = New Collection
    For i = 1 To n1
        If mLegacy Then
            paths.Add basePath & " - Part 1 - Legacy devices" & PartSuffix(i, n1) & ".xml"
        Else
            paths.Add basePath & " - Part 1 - New devices" & PartSuffix(i, n1) & ".xml"
        End If
    Next i
    For i = 1 To n2
        paths.Add basePath & " - Part 2 - Extra UDI-DIs" & PartSuffix(i, n2) & ".xml"
    Next i

    For Each pth In paths
        If FileExists(CStr(pth)) Then existing = existing & vbCrLf & FileNameOf(CStr(pth))
    Next pth
    If Len(existing) > 0 Then
        If MsgBox("These files already exist:" & existing & vbCrLf & vbCrLf & "Replace them?", _
                  vbOKCancel + vbQuestion, TOOL_NAME) <> vbOK Then
            EudSaveFiles = 1
            Exit Function
        End If
    End If

    On Error GoTo Fail
    For i = 1 To n1
        WriteUtf8 paths.Item(i), EudEnvelope(devices, (i - 1) * EUD_MAX_PER_FILE + 1, "DEVICE", sender, opt.NodeID, opt.SchemaVersion)
    Next i
    For i = 1 To n2
        WriteUtf8 paths.Item(n1 + i), EudEnvelope(extras, (i - 1) * EUD_MAX_PER_FILE + 1, "UDI_DI", sender, opt.NodeID, opt.SchemaVersion)
    Next i

    lastPath = paths.Item(paths.Count)
    If mLegacy Then
        info = FileNameOf(srcPath) & ": " & devices.Count & " IVDD legacy device(s) in Part 1"
    Else
        info = FileNameOf(srcPath) & ": " & devices.Count & " new device(s) in Part 1"
    End If
    If extras.Count > 0 Then info = info & ", " & extras.Count & " extra UDI-DI(s) in Part 2"
    Exit Function

Fail:
    errMsg = "the XML file could not be saved (" & Err.Description & ")"
    EudSaveFiles = 2
End Function

Private Function ChunkCount(ByVal n As Long) As Long
    ChunkCount = (n + EUD_MAX_PER_FILE - 1) \ EUD_MAX_PER_FILE
End Function

Private Function PartSuffix(ByVal i As Long, ByVal n As Long) As String
    If n > 1 Then PartSuffix = " (" & i & " of " & n & ")"
End Function

Private Sub WriteCheckSheet()
    Dim cs As Worksheet, r As Long, i As Long, lvl As Variant, wasSaved As Boolean

    On Error Resume Next
    Set cs = ThisWorkbook.Worksheets(CHECK_SHEET)
    On Error GoTo 0
    wasSaved = ThisWorkbook.Saved
    If cs Is Nothing Then
        Set cs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        cs.Name = CHECK_SHEET
        PrepareSheet cs
        BuildCheckSheetLayout cs
        cs.Activate
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.DisplayHeadings = False
    End If

    cs.Unprotect
    cs.Range("B7:G" & Application.Max(7, cs.UsedRange.Row + cs.UsedRange.Rows.Count)).Clear
    cs.Range("B7:G7").Font.Color = RGB(51, 51, 51)
    r = 7
    For Each lvl In Array(LVL_FIX, LVL_CHECK, LVL_AUTO)
        For i = 1 To mIssueCount
            If mIssueLevel(i) = lvl Then
                cs.Cells(r, 2).Value = mIssueFile(i)
                cs.Cells(r, 3).NumberFormat = "@"
                cs.Cells(r, 3).Value = CompressRows(mIssueRows(i))
                cs.Cells(r, 4).NumberFormat = "@"
                cs.Cells(r, 4).Value = mIssueBud(i)
                cs.Cells(r, 5).NumberFormat = "@"
                cs.Cells(r, 5).Value = mIssueUdi(i)
                cs.Cells(r, 6).Value = mIssueLevel(i)
                cs.Cells(r, 7).Value = mIssueMsg(i)
                Select Case lvl
                    Case LVL_FIX: cs.Cells(r, 6).Font.Color = RGB(192, 0, 0)
                    Case LVL_CHECK: cs.Cells(r, 6).Font.Color = RGB(191, 120, 0)
                    Case Else: cs.Cells(r, 6).Font.Color = RGB(0, 128, 0)
                End Select
                cs.Cells(r, 6).Font.Bold = True
                r = r + 1
            End If
        Next i
    Next lvl
    With cs.Range("B7:G" & Application.Max(7, r - 1))
        .VerticalAlignment = xlTop
        .WrapText = True
        .Borders(xlInsideHorizontal).LineStyle = xlContinuous
        .Borders(xlInsideHorizontal).Color = RGB(225, 225, 225)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = RGB(225, 225, 225)
    End With
    cs.Range("B7:B" & Application.Max(7, r - 1)).WrapText = False
    cs.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
    ThisWorkbook.Saved = wasSaved
End Sub

' ---------------------------------------------------------------------------
' EUDAMED: reading the template
' ---------------------------------------------------------------------------
Private Sub EudDefineFields()
    Set mCols = New Collection
    Set mHeads = New Collection
    Set mAlts = New Collection
    DefField "BUD_ENTITY", "Issuing Entity"
    DefField "BUD", "Basic UDI-DI"
    DefField "TRADE_NAME", "Device Trade Name"
    DefField "RISK", "IVDR Risk Class"
    DefField "STERILE", "Sterile (Yes/No)"
    DefField "NEAR_PATIENT", "Near Patient Testing (Yes/No)"
    DefField "SELF_TEST", "Self-Testing (Yes/No)"
    DefField "COMPANION", "Companion Diagnostic (Yes/No)"
    DefField "REAGENT", "Reagent (Yes/No)"
    DefField "INSTRUMENT", "Instrument (Yes/No)"
    DefField "PROFESSIONAL", "Professional testing (Yes/No)"
    DefField "UDI_ENTITY", "UDI DI Issuing Entity"
    DefField "UDI", "UDI-DI"
    DefField "EMDN", "EMDN Code"
    DefField "REF", "Model Catalogue Number"
    DefField "QTY", "Quantity per package"
    DefField "PI_BATCH", "Type of UDI-PI lot Batch"
    DefField "PI_SERIAL", "Type of UDI-PI Serial"
    DefField "PI_MFG", "Type of UDI-PI Mfg date"
    DefField "PI_EXP", "Type of UDI-PI Exp date"
    DefField "STATUS", "Market Status"
    DefField "SINGLE_USE", "Labelled as single use"
    DefField "NEEDS_STERILIZATION", "Need for sterilization before use"
    DefField "LABELLED_STERILE", "Device labelled as sterile"
    DefField "STORAGE_TEXT", "Storage Conditions"
    DefField "CW_TEXT", "Critical warning"
    DefField "HUMAN", "Presence of human tissues or cells"
    DefField "ANIMAL", "Presence of animal tissues or cells"
    DefField "MICROBIAL", "Presence of cells or substances of microbial origin"
    DefField "NEW_DEVICE", "New Device New to the market"
    DefField "FIRST_COUNTRY", "First country in EU it was placed on the market"
    DefField "COUNTRIES", "Marketed countries"
    DefField "MF_SRN", "Manufacturer SRN"
    DefField "AR_SRN", "Authorised Representative SRN non-EU manufacturer"
    DefField "MODEL_APPLICABLE", "Device Model applicable (Yes/No)"
    DefField "MODEL", "Device Model"
    DefField "DEVICE_NAME", "Device Name"
    DefField "KIT", "Kit (Yes/No)"
    DefField "SPECIAL", "Special device type"
    DefField "NB", "Notified Body number"
    DefField "CERT_TYPE", "Certificate type"
    DefField "CERT_NO", "Certificate number"
    DefField "CERT_REV", "Certificate revision number"
    DefField "CPS_REF", "Clinical performance study reference s"
    DefField "LANG", "Trade Name Language"
    DefField "PI_SOFTWARE", "Type of UDI-PI Software ID"
    DefField "SECONDARY", "Secondary UDI-DI other issuing entity optional"
    DefField "UNIT_OF_USE", "Unit of Use DI if applicable"
    DefField "PACKAGES", "Package levels higher-level UDI-DI plus quantity optional"
    DefField "ADD_DESC", "Additional product description plus language"
    DefField "SHC", "Storage handling condition code s plus value SHC"
    DefField "CW", "Critical warning contra-indication code s plus text CW"
    DefField "REUSES", "Maximum number of reuses -1 not applicable 0 single use"
    DefField "PD_SRN", "Product designer SRN if registered actor"
    DefField "PD_NAME", "Product designer organisation name"
    DefField "PD_STREET", "Product designer street plus number"
    DefField "PD_POSTCODE", "Product designer postcode"
    DefField "PD_CITY", "Product designer city"
    DefField "PD_COUNTRY", "Product designer country"
    DefField "PD_EMAIL", "Product designer e-mail"
    DefField "URL", "URL for additional information optional"

    ' IVDD legacy template
    DefField "LEGISLATION", "Applicable legislation"
    DefField "UDI_ASSIGNED", "UDI-DI already assigned (Yes/No)"
    DefField "DESIGNED_OTHER", "Designed/manufactured by another legal person (Yes/No)"
    DefAlt "BUD", "EUDAMED DI (B-)"
    DefAlt "RISK", "Risk Class (IVDD)"
    DefAlt "UDI_ENTITY", "Issuing Entity (UDI-DI / EUDAMED ID)"
    DefAlt "UDI", "UDI-DI / EUDAMED ID (D-)"
    DefAlt "SINGLE_USE", "Labelled as single use (Yes/No)"
    DefAlt "NEEDS_STERILIZATION", "Need for sterilization before use (Yes/No)"
    DefAlt "LABELLED_STERILE", "Device labelled as sterile (Yes/No)"
    DefAlt "HUMAN", "Presence of human tissues or cells (Yes/No)"
    DefAlt "ANIMAL", "Presence of animal tissues or cells (Yes/No)"
    DefAlt "MICROBIAL", "Presence of cells/substances of microbial origin (Yes/No)"
    DefAlt "FIRST_COUNTRY", "First country in EU placed on market"
    DefAlt "COUNTRIES", "Marketed countries (ISO codes, comma separated)"
End Sub

Private Sub DefField(ByVal key As String, ByVal header As String)
    mHeads.Add header, key
End Sub

' Second accepted column name for a field (used by the IVDD legacy template)
Private Sub DefAlt(ByVal key As String, ByVal header As String)
    mAlts.Add header, key
End Sub

Private Function NormHeader(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    s = LCase$(Replace(s, "+", " plus "))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[a-z0-9]" Then out = out & ch
    Next i
    NormHeader = out
End Function

Private Sub EudMapColumns(ByRef data As Variant, ByVal nCols As Long)
    Dim byHeader As New Collection, c As Long, h As String, i As Long, key As String
    Dim keys As Variant

    For c = 1 To nCols
        h = NormHeader(CellTextRaw(data(1, c)))
        If Len(h) > 0 Then
            If Not ColHas(byHeader, h) Then byHeader.Add c, h
        End If
    Next c

    keys = EudFieldKeys()
    For i = LBound(keys) To UBound(keys)
        key = keys(i)
        h = NormHeader(mHeads.Item(key))
        If Not ColHas(byHeader, h) And ColHas(mAlts, key) Then h = NormHeader(mAlts.Item(key))
        If ColHas(byHeader, h) Then
            mCols.Add byHeader.Item(h), key
            ' show the file's own header text in messages
            mHeads.Remove key
            mHeads.Add Trim$(CellTextRaw(data(1, byHeader.Item(h)))), key
        End If
    Next i
End Sub

Private Function EudFieldKeys() As Variant
    EudFieldKeys = Split("BUD_ENTITY BUD TRADE_NAME RISK STERILE NEAR_PATIENT SELF_TEST COMPANION REAGENT " & _
        "INSTRUMENT PROFESSIONAL UDI_ENTITY UDI EMDN REF QTY PI_BATCH PI_SERIAL PI_MFG PI_EXP STATUS " & _
        "SINGLE_USE NEEDS_STERILIZATION LABELLED_STERILE STORAGE_TEXT CW_TEXT HUMAN ANIMAL MICROBIAL " & _
        "NEW_DEVICE FIRST_COUNTRY COUNTRIES MF_SRN AR_SRN MODEL_APPLICABLE MODEL DEVICE_NAME KIT SPECIAL " & _
        "NB CERT_TYPE CERT_NO CERT_REV CPS_REF LANG PI_SOFTWARE SECONDARY UNIT_OF_USE PACKAGES ADD_DESC " & _
        "SHC CW REUSES PD_SRN PD_NAME PD_STREET PD_POSTCODE PD_CITY PD_COUNTRY PD_EMAIL URL " & _
        "LEGISLATION UDI_ASSIGNED DESIGNED_OTHER", " ")
End Function

Private Function EudMissingColumns() As String
    Dim k As Variant, out As String, need As String
    need = "UDI UDI_ENTITY RISK MF_SRN EMDN REF STATUS HUMAN ANIMAL MICROBIAL " & _
           "COMPANION INSTRUMENT KIT NEAR_PATIENT PROFESSIONAL REAGENT SELF_TEST NEEDS_STERILIZATION"
    If Not mLegacy Then need = "BUD BUD_ENTITY " & need & " NEW_DEVICE"
    For Each k In Split(need, " ")
        If Not ColHas(mCols, CStr(k)) Then out = out & ", " & mHeads.Item(CStr(k))
    Next k
    If Len(out) > 0 Then EudMissingColumns = Mid$(out, 3)
End Function

Private Function HeadOf(ByVal key As String) As String
    HeadOf = mHeads.Item(key)
End Function

' Value of a field in one row, trimmed. Empty when the column is missing.
Private Function Fv(ByRef data As Variant, ByVal r As Long, ByVal key As String) As String
    Dim s As String
    If Not ColHas(mCols, key) Then Exit Function
    s = CellTextRaw(data(r, mCols.Item(key)))
    s = Replace(s, ChrW$(160), " ")
    s = Replace(s, vbTab, " ")
    s = Trim$(s)
    If LCase$(s) = "n/a" Or LCase$(s) = "none" Or s = "-" Or LCase$(s) = "not applicable" Then s = ""
    Fv = s
End Function

' First non-empty value of a field within a group of rows
Private Function GV(ByRef data As Variant, ByVal g As Collection, ByVal key As String) As String
    Dim i As Long, s As String
    For i = 1 To g.Count
        s = Fv(data, g.Item(i), key)
        If Len(s) > 0 Then
            GV = s
            Exit Function
        End If
    Next i
End Function

' Describes the different values of a field within a group, or "" when they all agree
Private Function GroupConflict(ByRef data As Variant, ByVal g As Collection, ByVal key As String) As String
    Dim i As Long, s As String, first As String, out As String, seen As String
    For i = 1 To g.Count
        s = Fv(data, g.Item(i), key)
        If key = "MF_SRN" Or key = "AR_SRN" Or key = "NB" Then s = UCase$(CleanCode(s))
        If Len(s) > 0 Then
            If Len(first) = 0 Then
                first = LCase$(s)
                seen = "|" & LCase$(s) & "|"
                out = """" & s & """"
            ElseIf InStr(seen, "|" & LCase$(s) & "|") = 0 Then
                seen = seen & LCase$(s) & "|"
                out = out & " / """ & s & """"
            End If
        End If
    Next i
    If InStr(out, " / ") > 0 Then GroupConflict = out
End Function

' ---------------------------------------------------------------------------
' EUDAMED: building the XML
' ---------------------------------------------------------------------------
Private Function EudConvert(ByRef data As Variant, ByVal firstRow As Long, ByRef devices As Collection, _
                            ByRef extras As Collection, ByRef mfSRN As String, ByRef errMsg As String) As Boolean
    Dim nRows As Long, nCols As Long, r As Long, k As Variant
    Dim groups As New Collection, groupKeys As New Collection, g As Collection
    Dim bud As String, missing As String

    nRows = UBound(data, 1)
    nCols = UBound(data, 2)
    EudDefineFields
    EudMapColumns data, nCols
    mLegacy = ColHas(mCols, "LEGISLATION")
    missing = EudMissingColumns()
    If Len(missing) > 0 Then
        errMsg = "some EUDAMED columns were not found, see the check list"
        AddIssue CStr(firstRow), "", "", LVL_FIX, "These columns were not found in row " & firstRow & ": " & _
                 missing & ". Check the column names in the Excel file, or the Header row number setting."
        Exit Function
    End If

    Dim udiRows As New Collection, udi As String, bad As String, skip() As Boolean
    ReDim skip(1 To nRows)
    ' rows with Excel errors, and UDI-DIs used on more than one row
    For r = 2 To nRows
        If Not RowIsEmpty(data, r, nCols) Then
            bad = ExcelErrorColumn(data, r)
            If Len(bad) > 0 Then
                AddIssue CStr(firstRow + r - 1), "", "", LVL_FIX, "'" & bad & "' shows an Excel error such as #N/A " & _
                         "(usually a broken formula). Enter the real value. The row was left out until this is fixed."
                skip(r) = True
            End If
            udi = UCase$(CleanCode(Fv(data, r, "UDI")))
            If Len(udi) > 0 Then
                If ColHas(udiRows, udi) Then
                    bad = udiRows.Item(udi) & ", " & (firstRow + r - 1)
                    udiRows.Remove udi
                    udiRows.Add bad, udi
                Else
                    udiRows.Add CStr(firstRow + r - 1), udi
                End If
            End If
        End If
    Next r
    For r = 2 To nRows
        udi = UCase$(CleanCode(Fv(data, r, "UDI")))
        If Len(udi) > 0 Then
            If InStr(udiRows.Item(udi), ",") > 0 Then
                If Not skip(r) Then
                    AddIssue CStr(firstRow + r - 1), "", udi, LVL_FIX, "UDI-DI " & udi & " is used on more than one row (rows " & _
                             udiRows.Item(udi) & "). Each UDI-DI can be registered only once. Keep one row and correct or delete the others."
                End If
                skip(r) = True
            End If
        End If
    Next r

    For r = 2 To nRows
        If Not RowIsEmpty(data, r, nCols) And Not skip(r) Then
            If mLegacy Then
                bud = LegacyDeviceKey(data, r, firstRow)
            Else
                bud = CleanCode(Fv(data, r, "BUD"))
            End If
            If Len(bud) = 0 Then
                If Not mLegacy Then
                    AddIssue CStr(firstRow + r - 1), "", CleanCode(Fv(data, r, "UDI")), LVL_FIX, _
                             "'" & HeadOf("BUD") & "' is empty."
                End If
            Else
                If Not ColHas(groups, bud) Then
                    Set g = New Collection
                    groups.Add g, bud
                    groupKeys.Add bud
                End If
                Set g = groups.Item(bud)
                g.Add r
            End If
        End If
    Next r

    For Each k In groupKeys
        Set g = groups.Item(CStr(k))
        EudGroup data, firstRow, g, devices, extras, mfSRN
    Next k
    EudConvert = True
End Function

Private Sub EudGroup(ByRef data As Variant, ByVal firstRow As Long, ByVal g As Collection, _
                     ByRef devices As Collection, ByRef extras As Collection, ByRef mfSRN As String)
    Dim bud As String, budEntity As String, basicXml As String, errs As String, rowsTxt As String
    Dim i As Long, r As Long, udiXml As String, haveDevice As Boolean, conflict As String
    Dim key As Variant, m As Variant, udi As String

    If mLegacy Then
        bud = LegacyDeviceKey(data, g.Item(1), firstRow)
    Else
        bud = CleanCode(Fv(data, g.Item(1), "BUD"))
    End If
    rowsTxt = RowList(g, firstRow)

    For Each key In Split("BUD_ENTITY RISK MODEL_APPLICABLE MODEL DEVICE_NAME MF_SRN AR_SRN HUMAN ANIMAL " & _
                          "MICROBIAL COMPANION INSTRUMENT KIT NEAR_PATIENT PROFESSIONAL REAGENT SELF_TEST " & _
                          "SPECIAL NB CERT_TYPE CERT_NO CERT_REV CPS_REF", " ")
        conflict = GroupConflict(data, g, CStr(key))
        If Len(conflict) > 0 Then
            AddErr errs, "'" & HeadOf(CStr(key)) & "' is not the same on all rows of this Basic UDI-DI (" & _
                   conflict & "). EUDAMED keeps one value per Basic UDI-DI, so use the same value on every row."
        End If
    Next key

    basicXml = EudBasicXml(data, g, rowsTxt, bud, errs, budEntity)
    If Len(errs) > 0 Then
        For Each m In Split(Mid$(errs, 2), "|")
            AddIssue rowsTxt, bud, "", LVL_FIX, CStr(m)
        Next m
        AddIssue rowsTxt, bud, "", LVL_FIX, "All " & g.Count & " UDI-DI(s) of this Basic UDI-DI were left out until this is fixed."
        Exit Sub
    End If
    If Len(mfSRN) = 0 Then mfSRN = CleanCode(GV(data, g, "MF_SRN"))

    For i = 1 To g.Count
        r = g.Item(i)
        errs = ""
        udi = ""
        If haveDevice Then
            udiXml = EudUdiXml(data, r, firstRow, bud, budEntity, 3, errs, udi)
        Else
            udiXml = EudUdiXml(data, r, firstRow, bud, budEntity, 4, errs, udi)
        End If
        If Len(errs) > 0 Then
            For Each m In Split(Mid$(errs, 2), "|")
                AddIssue CStr(firstRow + r - 1), bud, udi, LVL_FIX, CStr(m)
            Next m
        ElseIf Not haveDevice And mLegacy Then
            devices.Add Ind(2) & "<device:Device xsi:type=""device:IVDEUDeviceType"">" & vbCrLf & _
                        Ind(3) & "<device:IVDEUData>" & vbCrLf & udiXml & _
                        Ind(3) & "</device:IVDEUData>" & vbCrLf & basicXml & _
                        Ind(2) & "</device:Device>" & vbCrLf
            haveDevice = True
        ElseIf Not haveDevice Then
            devices.Add Ind(2) & "<device:Device xsi:type=""device:IVDRDeviceType"">" & vbCrLf & basicXml & _
                        Ind(3) & "<device:IVDRUDIDIData>" & vbCrLf & udiXml & _
                        Ind(3) & "</device:IVDRUDIDIData>" & vbCrLf & _
                        Ind(2) & "</device:Device>" & vbCrLf
            haveDevice = True
        ElseIf mLegacy Then
            extras.Add Ind(2) & "<device:UDIDIData xsi:type=""eudididata:IVDEUDataType"">" & vbCrLf & udiXml & _
                       Ind(2) & "</device:UDIDIData>" & vbCrLf
        Else
            extras.Add Ind(2) & "<device:UDIDIData xsi:type=""udidi:IVDRUDIDIDataType"">" & vbCrLf & udiXml & _
                       Ind(2) & "</device:UDIDIData>" & vbCrLf
        End If
    Next i
End Sub

Private Function EudBasicXml(ByRef data As Variant, ByVal g As Collection, ByVal rowsTxt As String, _
                             ByVal bud As String, ByRef errs As String, ByRef budEntity As String) As String
    Dim s As String, lv As Long, v As String, raw As String
    Dim model As String, devName As String, srn As String, item As Variant, nb As String, certType As String

    lv = 3
    If mLegacy Then
        XOpen s, lv, "device:IVDEUDI"
        raw = GV(data, g, "LEGISLATION")
        If Len(raw) > 0 And UCase$(Replace(raw, " ", "")) <> "IVDD" Then
            AddErr errs, BadValue("LEGISLATION", raw, "IVDD (this file is for IVDD legacy devices)")
        End If
    Else
        XOpen s, lv, "device:IVDRBasicUDI"
    End If

    raw = GV(data, g, "RISK")
    If mLegacy Then
        v = ToRiskIvdd(raw)
        If Len(v) = 0 Then AddErr errs, BadValue("RISK", raw, "IVD general, IVD devices for self-testing, IVD Annex II List B or IVD Annex II List A")
    Else
        v = ToRisk(raw)
        If Len(v) = 0 Then AddErr errs, BadValue("RISK", raw, "A, B, C or D")
    End If
    XVal s, lv, "basicudi:riskClass", v

    model = GV(data, g, "MODEL")
    devName = OneSpace(GV(data, g, "DEVICE_NAME"))
    If YesNo(GV(data, g, "MODEL_APPLICABLE")) <> "true" Then model = ""
    If Len(devName) > 0 Then
        XOpen s, lv, "basicudi:modelName"
        If Len(model) > 0 Then XVal s, lv, "commondi:model", model
        XVal s, lv, "commondi:name", Limit(devName, 255, "DEVICE_NAME", errs)
        XClose s, lv, "basicudi:modelName"
    ElseIf Len(model) > 0 Then
        XVal s, lv, "basicudi:model", Limit(model, 255, "MODEL", errs)
    Else
        AddErr errs, "'" & HeadOf("DEVICE_NAME") & "' is empty. EUDAMED needs a device name (or a device model)."
    End If

    If mLegacy Then
        budEntity = "EUDAMED"
    Else
        raw = GV(data, g, "BUD_ENTITY")
        budEntity = ToEntity(raw)
        If Len(budEntity) = 0 Then AddErr errs, BadValue("BUD_ENTITY", raw, "GS1, HIBCC, ICCBBA or IFA")
    End If
    XOpen s, lv, "basicudi:identifier"
    XVal s, lv, "commondi:DICode", Limit(bud, 120, "BUD", errs)
    XVal s, lv, "commondi:issuingEntityCode", budEntity
    XClose s, lv, "basicudi:identifier"

    BoolEl s, lv, "basicudi:animalTissuesCells", GV(data, g, "ANIMAL"), "ANIMAL", errs
    raw = GV(data, g, "AR_SRN")
    If Len(raw) > 0 Then
        srn = CheckSRN(raw, "AR_SRN", rowsTxt, bud, errs)
        XVal s, lv, "basicudi:ARActorCode", srn
    End If
    BoolEl s, lv, "basicudi:humanTissuesCells", GV(data, g, "HUMAN"), "HUMAN", errs
    raw = GV(data, g, "MF_SRN")
    If Len(raw) = 0 Then
        AddErr errs, "'" & HeadOf("MF_SRN") & "' is empty."
    Else
        srn = CheckSRN(raw, "MF_SRN", rowsTxt, bud, errs)
    End If
    XVal s, lv, "basicudi:MFActorCode", srn

    raw = GV(data, g, "CPS_REF")
    If Len(raw) > 0 Then
        XOpen s, lv, "basicudi:clinicalInvestigationLinks"
        For Each item In SplitList(raw)
            XOpen s, lv, "links:clinicalInvestigationLink"
            XVal s, lv, "links:clinicalInvestigationReference", Limit(CStr(item), 255, "CPS_REF", errs)
            XClose s, lv, "links:clinicalInvestigationLink"
        Next item
        XClose s, lv, "basicudi:clinicalInvestigationLinks"
    End If

    raw = GV(data, g, "NB")
    If Len(raw) > 0 Then
        nb = DigitsOnly(raw)
        If Len(nb) <> 4 Then AddErr errs, BadValue("NB", raw, "the 4-digit notified body number, e.g. 0123")
        If mLegacy Then
            certType = ToCertTypeIvdd(GV(data, g, "CERT_TYPE"))
            If Len(certType) = 0 Then AddErr errs, BadValue("CERT_TYPE", GV(data, g, "CERT_TYPE"), _
                "the IVDD annex, e.g. Annex IV, Annex IV section 4, Annex V, Annex VI or Annex VII")
        Else
            certType = ToCertType(GV(data, g, "CERT_TYPE"))
            If Len(certType) = 0 Then AddErr errs, BadValue("CERT_TYPE", GV(data, g, "CERT_TYPE"), _
                "e.g. Technical documentation, Quality management system, Type examination or Production quality assurance")
        End If
        XOpen s, lv, "basicudi:deviceCertificateLinks"
        XOpen s, lv, "links:deviceCertificateLink"
        If Len(GV(data, g, "CERT_NO")) > 0 Then XVal s, lv, "links:certificateNumber", Limit(GV(data, g, "CERT_NO"), 120, "CERT_NO", errs)
        XVal s, lv, "links:NBActorCode", nb
        If Len(GV(data, g, "CERT_REV")) > 0 Then XVal s, lv, "links:certificateRevisionNumber", Limit(GV(data, g, "CERT_REV"), 120, "CERT_REV", errs)
        XVal s, lv, "links:certificateType", certType
        XClose s, lv, "links:deviceCertificateLink"
        XClose s, lv, "basicudi:deviceCertificateLinks"
    End If

    raw = GV(data, g, "SPECIAL")
    v = ToSpecialDevice(raw)
    If v = "?" Then
        AddErr errs, BadValue("SPECIAL", raw, "No, or Software")
    ElseIf Len(v) > 0 Then
        XVal s, lv, "basicudi:specialDevice", v
    End If

    BoolEl s, lv, "commondi:companionDiagnostics", GV(data, g, "COMPANION"), "COMPANION", errs
    BoolEl s, lv, "commondi:instrument", GV(data, g, "INSTRUMENT"), "INSTRUMENT", errs
    BoolEl s, lv, "commondi:kit", GV(data, g, "KIT"), "KIT", errs
    BoolEl s, lv, "commondi:microbialSubstances", GV(data, g, "MICROBIAL"), "MICROBIAL", errs
    BoolEl s, lv, "commondi:nearPatientTesting", GV(data, g, "NEAR_PATIENT"), "NEAR_PATIENT", errs
    BoolEl s, lv, "commondi:professionalTesting", GV(data, g, "PROFESSIONAL"), "PROFESSIONAL", errs
    BoolEl s, lv, "commondi:reagent", GV(data, g, "REAGENT"), "REAGENT", errs
    BoolEl s, lv, "commondi:selfTesting", GV(data, g, "SELF_TEST"), "SELF_TEST", errs

    If mLegacy Then
        XClose s, lv, "device:IVDEUDI"
    Else
        XClose s, lv, "device:IVDRBasicUDI"
    End If
    EudBasicXml = s
End Function

Private Function EudUdiXml(ByRef data As Variant, ByVal r As Long, ByVal firstRow As Long, ByVal bud As String, _
                           ByVal budEntity As String, ByVal baseLevel As Long, ByRef errs As String, _
                           ByRef udi As String) As String
    Dim s As String, lv As Long, raw As String, v As String, entity As String, lang As String
    Dim rowTxt As String, pi As String, item As Variant, first As String, codes As Collection
    Dim txt As String, i As Long, n As Long, code As String

    lv = baseLevel
    rowTxt = CStr(firstRow + r - 1)
    lang = ToLang(Fv(data, r, "LANG"))
    If Len(lang) = 0 Then
        If Len(Fv(data, r, "LANG")) > 0 Then
            AddIssue rowTxt, bud, "", LVL_CHECK, "'" & HeadOf("LANG") & "' value """ & Fv(data, r, "LANG") & _
                     """ was not recognised, so the texts were sent as language ANY."
        End If
        lang = "ANY"
    End If

    ' identifier
    raw = Fv(data, r, "UDI_ENTITY")
    entity = ToEntity(raw)
    If Len(entity) = 0 Then AddErr errs, BadValue("UDI_ENTITY", raw, "GS1, HIBCC, ICCBBA or IFA")
    udi = CleanCode(Fv(data, r, "UDI"))
    If Len(udi) = 0 Then
        AddErr errs, "'" & HeadOf("UDI") & "' is empty."
    ElseIf mLegacy And Left$(UCase$(udi), 2) = "D-" Then
        If entity <> "EUDAMED" Then AddErr errs, "UDI-DI " & udi & " is a EUDAMED ID, so '" & HeadOf("UDI_ENTITY") & "' must be EUDAMED."
    ElseIf entity = "GS1" And Len(udi) = 13 And IsAllDigits(udi) Then
        udi = "0" & udi
        AddIssue rowTxt, bud, udi, LVL_AUTO, "The UDI-DI had 13 digits (Excel drops leading zeros), so a 0 was added in front."
    End If
    XOpen s, lv, "udidi:identifier"
    XVal s, lv, "commondi:DICode", Limit(udi, 120, "UDI", errs)
    XVal s, lv, "commondi:issuingEntityCode", entity
    XClose s, lv, "udidi:identifier"

    raw = Fv(data, r, "STATUS")
    v = ToStatus(raw)
    If Len(v) = 0 Then AddErr errs, BadValue("STATUS", raw, "Active, No longer on the market, or Not intended for the EU market")
    XOpen s, lv, "udidi:status"
    XVal s, lv, "commondi:code", v
    XClose s, lv, "udidi:status"

    raw = Fv(data, r, "ADD_DESC")
    If Len(raw) > 0 Then
        v = lang
        txt = SplitLangText(raw, v)
        If v = "ANY" Then
            v = "EN"
            AddIssue rowTxt, bud, udi, LVL_CHECK, "'" & HeadOf("ADD_DESC") & "' has no language, so it was sent as English (EN)."
        End If
        XOpen s, lv, "udidi:additionalDescription"
        LangText s, lv, v, Limit(txt, 2000, "ADD_DESC", errs)
        XClose s, lv, "udidi:additionalDescription"
    End If

    XOpen s, lv, "udidi:basicUDIIdentifier"
    XVal s, lv, "commondi:DICode", bud
    XVal s, lv, "commondi:issuingEntityCode", budEntity
    XClose s, lv, "udidi:basicUDIIdentifier"

    raw = Fv(data, r, "EMDN")
    v = CleanEmdn(raw)
    If Len(v) = 0 Then AddErr errs, BadValue("EMDN", raw, "an EMDN code such as W0104010101")
    XVal s, lv, "udidi:MDNCodes", v

    If IsApplicable(Fv(data, r, "PI_BATCH")) Then pi = pi & " BATCH_NUMBER"
    If IsApplicable(Fv(data, r, "PI_SERIAL")) Then pi = pi & " SERIALISATION_NUMBER"
    If IsApplicable(Fv(data, r, "PI_MFG")) Then pi = pi & " MANUFACTURING_DATE"
    If IsApplicable(Fv(data, r, "PI_EXP")) Then pi = pi & " EXPIRATION_DATE"
    If IsApplicable(Fv(data, r, "PI_SOFTWARE")) Then pi = pi & " SOFTWARE_IDENTIFICATION"
    If Len(pi) > 0 Then XVal s, lv, "udidi:productionIdentifier", Mid$(pi, 2)

    raw = Fv(data, r, "REF")
    If Len(raw) = 0 Then AddErr errs, "'" & HeadOf("REF") & "' is empty."
    XVal s, lv, "udidi:referenceNumber", Limit(raw, 255, "REF", errs)

    raw = Fv(data, r, "SECONDARY")
    If Len(raw) > 0 Then
        v = ""
        txt = SplitEntityCode(raw, v)
        If Len(v) = 0 Or Len(txt) = 0 Then
            AddErr errs, BadValue("SECONDARY", raw, "the issuing entity and the code, e.g. HIBCC A123456")
        Else
            XOpen s, lv, "udidi:secondaryIdentifier"
            XVal s, lv, "commondi:DICode", Limit(txt, 120, "SECONDARY", errs)
            XVal s, lv, "commondi:issuingEntityCode", v
            XClose s, lv, "udidi:secondaryIdentifier"
        End If
    End If

    raw = Fv(data, r, "LABELLED_STERILE")
    If Len(raw) = 0 Then raw = Fv(data, r, "STERILE")
    If ColHas(mCols, "LABELLED_STERILE") Then
        BoolEl s, lv, "udidi:sterile", raw, "LABELLED_STERILE", errs
    Else
        BoolEl s, lv, "udidi:sterile", raw, "STERILE", errs
    End If
    BoolEl s, lv, "udidi:sterilization", Fv(data, r, "NEEDS_STERILIZATION"), "NEEDS_STERILIZATION", errs

    raw = OneSpace(Fv(data, r, "TRADE_NAME"))
    If Left$(raw, 1) = "*" Then
        AddIssue rowTxt, bud, udi, LVL_CHECK, "'" & HeadOf("TRADE_NAME") & "' starts with ""*"". It is sent as written; " & _
                 "remove the * if it is only an internal mark."
    End If
    If Len(raw) > 0 Then
        XOpen s, lv, "udidi:tradeNames"
        LangText s, lv, lang, Limit(raw, 2000, "TRADE_NAME", errs)
        XClose s, lv, "udidi:tradeNames"
    End If

    raw = Fv(data, r, "URL")
    If Len(raw) > 0 Then XVal s, lv, "udidi:website", Limit(raw, 255, "URL", errs)

    ' storage and handling conditions
    raw = Fv(data, r, "SHC")
    If Len(raw) = 0 Then raw = Fv(data, r, "STORAGE_TEXT")
    If Len(raw) > 0 Then
        Set codes = FindCodes(raw, "SHC", txt)
        If codes.Count = 0 Then
            If InStr(raw, ChrW$(176)) > 0 Or InStr(raw, ChrW$(186)) > 0 Or InStr(raw, ChrW$(8451)) > 0 Or _
               InStr(LCase$(raw), "degree") > 0 Then
                codes.Add "SHC008"
                AddIssue rowTxt, bud, udi, LVL_CHECK, "Storage condition """ & raw & """ has no EUDAMED code. " & _
                         "Code SHC008 (temperature limit) was used with your text as the description."
            Else
                codes.Add "SHC099"
                AddIssue rowTxt, bud, udi, LVL_CHECK, "Storage condition """ & raw & """ has no EUDAMED code. " & _
                         "Code SHC099 (other) was used with your text as the description."
            End If
            txt = raw
        End If
        ' EUDAMED: the description is language ANY, except for SHC099 (Other)
        XOpen s, lv, "udidi:storageHandlingConditions"
        For i = 1 To codes.Count
            code = codes.Item(i)
            If Not InCodeList(code, ShcCodes()) Then AddErr errs, "Storage condition code " & code & " does not exist in EUDAMED."
            XOpen s, lv, "commondi:condition"
            If Len(txt) > 0 And CommentGoesHere(codes, i, "SHC099") Then
                XOpen s, lv, "commondi:comments"
                If code = "SHC099" Then
                    LangText s, lv, lang, Limit(txt, 2000, "SHC", errs)
                Else
                    LangText s, lv, "ANY", Limit(txt, 2000, "SHC", errs)
                End If
                XClose s, lv, "commondi:comments"
            End If
            XVal s, lv, "commondi:storageHandlingConditionValue", code
            XClose s, lv, "commondi:condition"
        Next i
        XClose s, lv, "udidi:storageHandlingConditions"
    End If

    ' critical warnings
    raw = Fv(data, r, "CW")
    If Len(raw) = 0 Then raw = Fv(data, r, "CW_TEXT")
    If Len(raw) > 0 And LCase$(raw) <> "no" Then
        Set codes = FindCodes(raw, "CW", txt)
        If codes.Count = 0 Then
            codes.Add "CW999"
            txt = raw
            AddIssue rowTxt, bud, udi, LVL_CHECK, "Critical warning """ & raw & """ has no EUDAMED code. " & _
                     "Code CW999 (other) was used with your text."
        End If
        XOpen s, lv, "udidi:criticalWarnings"
        For i = 1 To codes.Count
            code = codes.Item(i)
            If Not InCodeList(code, CwCodes()) Then AddErr errs, "Critical warning code " & code & " does not exist in EUDAMED."
            XOpen s, lv, "commondi:warning"
            If Len(txt) > 0 And CommentGoesHere(codes, i, "CW999") Then
                XOpen s, lv, "commondi:comments"
                If code = "CW999" Then
                    LangText s, lv, lang, Limit(txt, 2000, "CW", errs)
                Else
                    LangText s, lv, "ANY", Limit(txt, 2000, "CW", errs)
                End If
                XClose s, lv, "commondi:comments"
            End If
            XVal s, lv, "commondi:warningValue", code
            XClose s, lv, "commondi:warning"
        Next i
        XClose s, lv, "udidi:criticalWarnings"
    End If

    ' number of reuses
    raw = Fv(data, r, "REUSES")
    If Len(raw) > 0 Then
        If IsWholeNumber(raw) And Val(raw) >= -1 And Val(raw) <= 32767 Then
            v = CStr(CLng(Val(raw)))
        Else
            AddErr errs, BadValue("REUSES", raw, "a whole number: -1 = not applicable, 0 = single use")
        End If
    Else
        v = YesNo(Fv(data, r, "SINGLE_USE"))
        If v = "true" Then
            v = "0"
        ElseIf v = "false" Then
            v = "-1"
        Else
            AddErr errs, "'" & HeadOf("REUSES") & "' and '" & HeadOf("SINGLE_USE") & "' are both empty."
        End If
    End If
    XVal s, lv, "udidi:numberOfReuses", v
    If v = "-1" And YesNo(Fv(data, r, "SINGLE_USE")) = "true" Then
        AddIssue rowTxt, bud, udi, LVL_CHECK, "'" & HeadOf("SINGLE_USE") & "' is Yes but '" & HeadOf("REUSES") & _
                 "' is -1 (not applicable). For a single-use device the number of reuses is normally 0."
    End If

    ' market
    raw = Fv(data, r, "FIRST_COUNTRY")
    first = ""
    If Len(raw) > 0 Then
        first = ToEUCountry(raw)
        If Len(first) = 0 Then AddErr errs, BadValue("FIRST_COUNTRY", raw, "an EU/EEA country, e.g. Germany or DE")
    End If
    txt = ""
    raw = Fv(data, r, "COUNTRIES")
    If Len(raw) > 0 Then
        For Each item In SplitList(raw)
            v = ToEUCountry(CStr(item))
            If Len(v) = 0 Then
                AddErr errs, BadValue("COUNTRIES", CStr(item), "EU/EEA countries, e.g. Germany, France or DE, FR")
            ElseIf v <> first And InStr(txt, v) = 0 Then
                txt = txt & " " & v
            End If
        Next item
    End If
    If Len(first) > 0 Or Len(txt) > 0 Then
        XOpen s, lv, "udidi:marketInfos"
        If Len(first) > 0 Then
            XOpen s, lv, "marketinfo:marketInfo"
            XVal s, lv, "marketinfo:country", first
            XVal s, lv, "marketinfo:originalPlacedOnTheMarket", "true"
            XClose s, lv, "marketinfo:marketInfo"
        End If
        For Each item In Split(Trim$(txt), " ")
            If Len(item) > 0 Then
                XOpen s, lv, "marketinfo:marketInfo"
                XVal s, lv, "marketinfo:country", CStr(item)
                XVal s, lv, "marketinfo:originalPlacedOnTheMarket", "false"
                XClose s, lv, "marketinfo:marketInfo"
            End If
        Next item
        XClose s, lv, "udidi:marketInfos"
    End If

    raw = CleanCode(Fv(data, r, "UNIT_OF_USE"))
    If Len(raw) > 0 Then
        XOpen s, lv, "udidi:deviceMarking"
        XOpen s, lv, "udidi:unitOfUseIdentifier"
        XVal s, lv, "commondi:DICode", Limit(raw, 120, "UNIT_OF_USE", errs)
        XVal s, lv, "commondi:issuingEntityCode", entity
        XClose s, lv, "udidi:unitOfUseIdentifier"
        XClose s, lv, "udidi:deviceMarking"
    End If

    raw = Fv(data, r, "QTY")
    n = FirstNumber(raw)
    If n >= 1 Then
        XVal s, lv, "udidi:baseQuantity", CStr(n)
    ElseIf Len(raw) > 0 Then
        AddIssue rowTxt, bud, udi, LVL_CHECK, "'" & HeadOf("QTY") & "' """ & raw & """ has no number, so it was left out."
    End If

    If Len(Fv(data, r, "PACKAGES")) > 0 Then
        AddIssue rowTxt, bud, udi, LVL_CHECK, "'" & HeadOf("PACKAGES") & "' is not sent by this file. " & _
                 "Add the package levels in EUDAMED after the upload."
    End If

    ' product designer
    raw = Fv(data, r, "PD_SRN")
    If Len(raw) > 0 Then
        If UCase$(CleanCode(raw)) <> UCase$(CleanCode(Fv(data, r, "MF_SRN"))) Then
            AddIssue rowTxt, bud, udi, LVL_CHECK, "'" & HeadOf("PD_SRN") & "' differs from the Manufacturer SRN. " & _
                     "Confirm that another registered organisation designed the device; if the manufacturer designed it, leave the column empty."
        End If
        XOpen s, lv, "udidi:productDesignerActor"
        XVal s, lv, "udidi:productDesignerActorCode", CheckSRN(raw, "PD_SRN", rowTxt, bud, errs)
        XClose s, lv, "udidi:productDesignerActor"
    ElseIf Len(Fv(data, r, "PD_NAME")) > 0 Then
        v = ToCountry(Fv(data, r, "PD_COUNTRY"))
        If Len(v) = 0 Then AddErr errs, BadValue("PD_COUNTRY", Fv(data, r, "PD_COUNTRY"), "a country, e.g. India or IN")
        If Len(Fv(data, r, "PD_POSTCODE")) = 0 Then AddErr errs, "'" & HeadOf("PD_POSTCODE") & "' is empty."
        XOpen s, lv, "udidi:productDesignerActor"
        XOpen s, lv, "udidi:productDesignerOrganisation"
        XOpen s, lv, "party:geographicAddress"
        If Len(Fv(data, r, "PD_CITY")) > 0 Then XVal s, lv, "address:city", Limit(Fv(data, r, "PD_CITY"), 500, "PD_CITY", errs)
        XVal s, lv, "address:country", v
        XVal s, lv, "address:postCode", Limit(Fv(data, r, "PD_POSTCODE"), 120, "PD_POSTCODE", errs)
        If Len(Fv(data, r, "PD_STREET")) > 0 Then XVal s, lv, "address:street", Limit(Fv(data, r, "PD_STREET"), 500, "PD_STREET", errs)
        XClose s, lv, "party:geographicAddress"
        If Len(Fv(data, r, "PD_EMAIL")) > 0 Then
            XOpen s, lv, "party:contactsDetails"
            XOpen s, lv, "address:contactDetail"
            XVal s, lv, "address:eMail", Limit(Fv(data, r, "PD_EMAIL"), 120, "PD_EMAIL", errs)
            XVal s, lv, "address:public", "false"
            XClose s, lv, "address:contactDetail"
            XClose s, lv, "party:contactsDetails"
        End If
        XOpen s, lv, "udidi:organizationName"
        XVal s, lv, "lsn:language", "ANY"
        XVal s, lv, "lsn:textValue", Limit(Fv(data, r, "PD_NAME"), 2000, "PD_NAME", errs)
        XClose s, lv, "udidi:organizationName"
        XClose s, lv, "udidi:productDesignerOrganisation"
        XClose s, lv, "udidi:productDesignerActor"
    ElseIf Len(Fv(data, r, "PD_STREET") & Fv(data, r, "PD_CITY") & Fv(data, r, "PD_POSTCODE")) > 0 Then
        AddIssue rowTxt, bud, udi, LVL_CHECK, "The product designer address was left out because '" & HeadOf("PD_SRN") & _
                 "' and '" & HeadOf("PD_NAME") & "' are both empty."
    End If

    If Not mLegacy Then BoolEl s, lv, "udidi:newDevice", Fv(data, r, "NEW_DEVICE"), "NEW_DEVICE", errs
    EudUdiXml = s
End Function

Private Function EudEnvelope(ByVal items As Collection, ByVal startAt As Long, ByVal serviceID As String, _
                             ByVal sender As String, ByVal nodeID As String, ByVal version As String) As String
    Dim s As String, i As Long, lastItem As Long, parts() As String

    lastItem = startAt + EUD_MAX_PER_FILE - 1
    If lastItem > items.Count Then lastItem = items.Count

    s = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf
    s = s & "<m:Push version=""" & XmlEscape(version, True) & """" & _
        " xmlns:m=""https://ec.europa.eu/tools/eudamed/dtx/servicemodel/Message/v1""" & _
        " xmlns:s=""https://ec.europa.eu/tools/eudamed/dtx/servicemodel/Service/v1""" & _
        " xmlns:device=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/Device/v1""" & _
        " xmlns:basicudi=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/Device/BasicUDI/v1""" & _
        " xmlns:udidi=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/UDIDI/v1""" & _
        " xmlns:commondi=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/Device/CommonDevice/v1""" & _
        " xmlns:lsn=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/Common/LanguageSpecific/v1""" & _
        " xmlns:marketinfo=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/MktInfo/MarketInfo/v1""" & _
        " xmlns:links=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/Links/v1""" & _
        " xmlns:party=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Party/v1""" & _
        " xmlns:address=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/Party/Address/v1""" & _
        " xmlns:eudididata=""https://ec.europa.eu/tools/eudamed/dtx/datamodel/Entity/Device/LegacyDevice/EUDIData/v1""" & _
        " xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"">" & vbCrLf
    s = s & Ind(1) & "<m:conversationID>" & NewGuid() & "</m:conversationID>" & vbCrLf
    s = s & Ind(1) & "<m:correlationID>" & NewGuid() & "</m:correlationID>" & vbCrLf
    s = s & Ind(1) & "<m:creationDateTime>" & IsoNow() & "</m:creationDateTime>" & vbCrLf
    s = s & Ind(1) & "<m:messageID>" & NewGuid() & "</m:messageID>" & vbCrLf
    s = s & Ind(1) & "<m:recipient>" & vbCrLf
    s = s & Ind(2) & "<m:node>" & vbCrLf
    s = s & Ind(3) & "<s:nodeActorCode>EUDAMED</s:nodeActorCode>" & vbCrLf
    s = s & Ind(3) & "<s:nodeID>eDelivery:EUDAMED</s:nodeID>" & vbCrLf
    s = s & Ind(2) & "</m:node>" & vbCrLf
    s = s & Ind(2) & "<m:service>" & vbCrLf
    s = s & Ind(3) & "<s:serviceID>" & serviceID & "</s:serviceID>" & vbCrLf
    s = s & Ind(3) & "<s:serviceOperation>POST</s:serviceOperation>" & vbCrLf
    s = s & Ind(2) & "</m:service>" & vbCrLf
    s = s & Ind(1) & "</m:recipient>" & vbCrLf
    s = s & Ind(1) & "<m:payload>" & vbCrLf
    ReDim parts(startAt To lastItem)
    For i = startAt To lastItem
        parts(i) = items.Item(i)
    Next i
    s = s & Join(parts, "")
    s = s & Ind(1) & "</m:payload>" & vbCrLf
    s = s & Ind(1) & "<m:sender>" & vbCrLf
    s = s & Ind(2) & "<m:node>" & vbCrLf
    s = s & Ind(3) & "<s:nodeActorCode>" & XmlEscape(sender, False) & "</s:nodeActorCode>" & vbCrLf
    If Len(nodeID) > 0 Then s = s & Ind(3) & "<s:nodeID>" & XmlEscape(nodeID, False) & "</s:nodeID>" & vbCrLf
    s = s & Ind(2) & "</m:node>" & vbCrLf
    s = s & Ind(2) & "<m:service>" & vbCrLf
    s = s & Ind(3) & "<s:serviceID>" & serviceID & "</s:serviceID>" & vbCrLf
    s = s & Ind(3) & "<s:serviceOperation>POST</s:serviceOperation>" & vbCrLf
    s = s & Ind(2) & "</m:service>" & vbCrLf
    s = s & Ind(1) & "</m:sender>" & vbCrLf
    s = s & "</m:Push>" & vbCrLf
    EudEnvelope = s
End Function

' ---------------------------------------------------------------------------
' EUDAMED: value translation
' ---------------------------------------------------------------------------
Private Sub BoolEl(ByRef s As String, ByVal lv As Long, ByVal tag As String, ByVal raw As String, _
                   ByVal key As String, ByRef errs As String)
    Dim v As String
    v = YesNo(raw)
    If Len(v) = 0 Then
        If Len(raw) = 0 Then
            AddErr errs, "'" & HeadOf(key) & "' is empty. It must be Yes or No."
        Else
            AddErr errs, BadValue(key, raw, "Yes or No")
        End If
    End If
    XVal s, lv, tag, v
End Sub

Private Function BadValue(ByVal key As String, ByVal raw As String, ByVal expected As String) As String
    If Len(raw) = 0 Then
        BadValue = "'" & HeadOf(key) & "' is empty. Expected " & expected & "."
    Else
        BadValue = "'" & HeadOf(key) & "' has """ & raw & """. Expected " & expected & "."
    End If
End Function

Private Function Limit(ByVal v As String, ByVal maxLen As Long, ByVal key As String, ByRef errs As String) As String
    If Len(v) > maxLen Then AddErr errs, "'" & HeadOf(key) & "' is longer than " & maxLen & " characters."
    Limit = v
End Function

Private Function CheckSRN(ByVal raw As String, ByVal key As String, ByVal rowsTxt As String, _
                          ByVal bud As String, ByRef errs As String) As String
    Dim v As String
    v = UCase$(CleanCode(raw))
    If v <> raw Then
        AddIssue rowsTxt, bud, "", LVL_AUTO, "'" & HeadOf(key) & "' """ & raw & """ contained spaces. Sent as " & v & "."
    End If
    If Not IsSRN(v) Then AddErr errs, BadValue(key, raw, "an SRN like NL-AR-000012345")
    CheckSRN = v
End Function

Private Function IsSRN(ByVal v As String) As Boolean
    Dim role As String
    If Len(v) <> 15 Then Exit Function
    If Not (v Like "[A-Z][A-Z]-[A-Z][A-Z]-#########") Then Exit Function
    role = Mid$(v, 4, 2)
    IsSRN = (InStr(" AR MF SP IM PR ", " " & role & " ") > 0)
End Function

Private Function YesNo(ByVal v As String) As String
    Select Case LCase$(Trim$(v))
        Case "yes", "y", "true", "1", "ja", "x": YesNo = "true"
        Case "no", "n", "false", "0", "nee": YesNo = "false"
    End Select
End Function

Private Function IsApplicable(ByVal v As String) As Boolean
    Dim l As String
    l = LCase$(Trim$(v))
    If Len(l) = 0 Then Exit Function
    If InStr(l, "not") > 0 Or l = "no" Or l = "n" Or l = "false" Or l = "0" Or l = "na" Then Exit Function
    IsApplicable = True
End Function

Private Function ToRisk(ByVal v As String) As String
    Dim u As String
    u = UCase$(Replace(Replace(Replace(v, " ", ""), "_", ""), "-", ""))
    If Left$(u, 4) = "IVDR" Then u = Mid$(u, 5)
    If Left$(u, 5) = "CLASS" Then u = Mid$(u, 6)
    If u = "A" Or u = "B" Or u = "C" Or u = "D" Then ToRisk = "CLASS_" & u
End Function

Private Function ToEntity(ByVal v As String) As String
    Dim u As String
    u = UCase$(Replace(Replace(v, " ", ""), "-", ""))
    Select Case u
        Case "GS1", "HIBCC", "ICCBBA", "IFA", "EUDAMED": ToEntity = u
    End Select
End Function

Private Function ToStatus(ByVal v As String) As String
    Dim l As String
    l = LCase$(Trim$(Replace(v, "_", " ")))
    If Len(l) = 0 Then Exit Function
    l = Replace(Replace(l, " eu market", " market"), " the eu ", " the ")
    If InStr(l, "not intended") > 0 Then
        ToStatus = "NOT_INTENDED_FOR_EU_MARKET"
    ElseIf InStr(l, "no longer") > 0 Or InStr(l, "inactive") > 0 Or InStr(l, "withdrawn") > 0 Or _
           InStr(l, "discontinued") > 0 Then
        ToStatus = "NO_LONGER_PLACED_ON_THE_MARKET"
    ElseIf l = "active" Or InStr(l, "on the market") > 0 Or l = "on market" Or l = "marketed" Then
        ToStatus = "ON_THE_MARKET"
    End If
End Function

Private Function ToSpecialDevice(ByVal v As String) As String
    Dim l As String
    l = LCase$(Trim$(v))
    If Len(l) = 0 Or l = "no" Or l = "n" Or l = "false" Or l = "not applicable" Then Exit Function
    If InStr(l, "ivdd") > 0 And InStr(l, "software") > 0 Then
        ToSpecialDevice = "IVDD_SOFTWARE"
    ElseIf InStr(l, "software") > 0 Then
        ToSpecialDevice = "IVDR_SOFTWARE"
    Else
        ToSpecialDevice = "?"
    End If
End Function

Private Function ToRiskIvdd(ByVal v As String) As String
    Dim l As String
    l = LCase$(Replace(Replace(v, "_", " "), "-", " "))
    If InStr(l, "list a") > 0 Then
        ToRiskIvdd = "IVD_ANNEX_II_LIST_A"
    ElseIf InStr(l, "list b") > 0 Then
        ToRiskIvdd = "IVD_ANNEX_II_LIST_B"
    ElseIf InStr(l, "self") > 0 Then
        ToRiskIvdd = "IVD_DEVICES_SELF_TESTING"
    ElseIf InStr(l, "general") > 0 Or InStr(l, "other") > 0 Then
        ToRiskIvdd = "IVD_GENERAL"
    End If
End Function

Private Function ToCertTypeIvdd(ByVal v As String) As String
    Dim u As String
    u = UCase$(Trim$(v))
    If Len(u) = 0 Then Exit Function
    If InStr(" IVDD_III_6 IVDD_IV_EX_4_6 IVDD_IV_4 IVDD_IV_6 IVDD_V IVDD_VI IVDD_VII_EX_5 IVDD_VII_5 ", " " & u & " ") > 0 Then
        ToCertTypeIvdd = u
        Exit Function
    End If
    u = " " & Replace(Replace(Replace(Replace(u, ".", " "), ",", " "), "(", " "), ")", " ") & " "
    If InStr(u, " VII ") > 0 Then
        If InStr(u, "EXCL") > 0 Then ToCertTypeIvdd = "IVDD_VII_EX_5" Else ToCertTypeIvdd = "IVDD_VII_5"
    ElseIf InStr(u, " VI ") > 0 Then
        ToCertTypeIvdd = "IVDD_VI"
    ElseIf InStr(u, " V ") > 0 Then
        ToCertTypeIvdd = "IVDD_V"
    ElseIf InStr(u, " IV ") > 0 Then
        If InStr(u, "EXCL") > 0 Or InStr(u, "EXCEPT") > 0 Then
            ToCertTypeIvdd = "IVDD_IV_EX_4_6"
        ElseIf InStr(u, " 4 ") > 0 Then
            ToCertTypeIvdd = "IVDD_IV_4"
        ElseIf InStr(u, " 6 ") > 0 Then
            ToCertTypeIvdd = "IVDD_IV_6"
        Else
            ToCertTypeIvdd = "IVDD_IV_EX_4_6"
        End If
    ElseIf InStr(u, " III ") > 0 Then
        ToCertTypeIvdd = "IVDD_III_6"
    End If
End Function

' Legacy devices: the EUDAMED DI column when filled, otherwise "B-" + the UDI-DI
Private Function LegacyDeviceKey(ByRef data As Variant, ByVal r As Long, ByVal firstRow As Long) As String
    Dim v As String, udi As String, rowTxt As String
    rowTxt = CStr(firstRow + r - 1)
    udi = CleanCode(Fv(data, r, "UDI"))
    If ToEntity(Fv(data, r, "UDI_ENTITY")) = "GS1" And Len(udi) = 13 And IsAllDigits(udi) Then udi = "0" & udi
    If Len(udi) = 0 Then
        If YesNo(Fv(data, r, "UDI_ASSIGNED")) = "false" Then
            AddIssue rowTxt, "", "", LVL_FIX, "'" & HeadOf("UDI_ASSIGNED") & "' is No. Devices without a UDI-DI get a " & _
                     "EUDAMED ID only when registered one by one in EUDAMED; register this device there, or add its UDI-DI."
        Else
            AddIssue rowTxt, "", "", LVL_FIX, "'" & HeadOf("UDI") & "' is empty. If this row is only a product family " & _
                     "(not a device sold on its own), delete it; otherwise add its UDI-DI."
        End If
        Exit Function
    End If
    v = CleanCode(Fv(data, r, "BUD"))
    If Len(v) = 0 Then
        v = "B-" & udi
    ElseIf UCase$(Left$(v, 2)) <> "B-" Then
        AddIssue rowTxt, "", udi, LVL_AUTO, "'" & HeadOf("BUD") & "' """ & v & """ did not start with B-. Sent as B-" & v & "."
        v = "B-" & v
    Else
        v = "B-" & Mid$(v, 3)
    End If
    LegacyDeviceKey = v
End Function

' Header of the first mapped column that holds an Excel error (#N/A, #REF! ...) in this row
Private Function ExcelErrorColumn(ByRef data As Variant, ByVal r As Long) As String
    Dim k As Variant, c As Long, t As String
    For Each k In EudFieldKeys()
        If ColHas(mCols, CStr(k)) Then
            c = mCols.Item(CStr(k))
            If IsError(data(r, c)) Then
                ExcelErrorColumn = HeadOf(CStr(k))
                Exit Function
            End If
            t = UCase$(Trim$(CellTextRaw(data(r, c))))
            Select Case t
                Case "#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"
                    ExcelErrorColumn = HeadOf(CStr(k))
                    Exit Function
            End Select
        End If
    Next k
End Function

Private Function OneSpace(ByVal v As String) As String
    Do While InStr(v, "  ") > 0
        v = Replace(v, "  ", " ")
    Loop
    OneSpace = v
End Function

Private Function ToCertType(ByVal v As String) As String
    Dim l As String
    l = LCase$(Trim$(v))
    If Len(l) = 0 Then Exit Function
    If InStr(l, "technical") > 0 Then
        ToCertType = "IVDR_TECHNICAL_DOCUMENTATION"
    ElseIf InStr(l, "type") > 0 And InStr(l, "exam") > 0 Then
        ToCertType = "IVDR_TYPE_EXAMINATION"
    ElseIf InStr(l, "production") > 0 Then
        ToCertType = "IVDR_PRODUCTION_QUALITY_ASSURANCE"
    ElseIf InStr(l, "quality management") > 0 Or InStr(l, "qms") > 0 Then
        ToCertType = "IVDR_QUALITY_MANAGEMENT_SYSTEM"
    End If
End Function

Private Function ToLang(ByVal v As String) As String
    Dim l As String
    l = LCase$(Trim$(v))
    Select Case l
        Case "english", "en": ToLang = "EN"
        Case "french", "fr", "francais": ToLang = "FR"
        Case "german", "de", "deutsch": ToLang = "DE"
        Case "dutch", "nl", "nederlands": ToLang = "NL"
        Case "spanish", "es": ToLang = "ES"
        Case "italian", "it": ToLang = "IT"
        Case "portuguese", "pt": ToLang = "PT"
        Case "polish", "pl": ToLang = "PL"
        Case "swedish", "sv": ToLang = "SV"
        Case "danish", "da": ToLang = "DA"
        Case "finnish", "fi": ToLang = "FI"
        Case "greek", "el": ToLang = "EL"
        Case "czech", "cs": ToLang = "CS"
        Case "slovak", "sk": ToLang = "SK"
        Case "slovenian", "slovene", "sl": ToLang = "SL"
        Case "hungarian", "hu": ToLang = "HU"
        Case "romanian", "ro": ToLang = "RO"
        Case "bulgarian", "bg": ToLang = "BG"
        Case "croatian", "hr": ToLang = "HR"
        Case "estonian", "et": ToLang = "ET"
        Case "latvian", "lv": ToLang = "LV"
        Case "lithuanian", "lt": ToLang = "LT"
        Case "maltese", "mt": ToLang = "MT"
        Case "irish", "ga": ToLang = "GA"
        Case "norwegian", "no": ToLang = "NO"
        Case "icelandic", "is": ToLang = "IS"
        Case "turkish", "tr": ToLang = "TR"
        Case "any", "all": ToLang = "ANY"
    End Select
End Function

Private Function ToEUCountry(ByVal v As String) As String
    Dim l As String, c As String
    l = LCase$(Trim$(v))
    Select Case l
        Case "austria": c = "AT"
        Case "belgium": c = "BE"
        Case "bulgaria": c = "BG"
        Case "cyprus": c = "CY"
        Case "czechia", "czech republic": c = "CZ"
        Case "germany", "deutschland": c = "DE"
        Case "denmark": c = "DK"
        Case "estonia": c = "EE"
        Case "greece", "gr": c = "EL"
        Case "spain": c = "ES"
        Case "finland": c = "FI"
        Case "france": c = "FR"
        Case "croatia": c = "HR"
        Case "hungary": c = "HU"
        Case "ireland": c = "IE"
        Case "italy": c = "IT"
        Case "iceland": c = "IS"
        Case "liechtenstein": c = "LI"
        Case "lithuania": c = "LT"
        Case "luxembourg": c = "LU"
        Case "latvia": c = "LV"
        Case "malta": c = "MT"
        Case "netherlands", "the netherlands", "holland": c = "NL"
        Case "norway": c = "NO"
        Case "poland": c = "PL"
        Case "portugal": c = "PT"
        Case "romania": c = "RO"
        Case "sweden": c = "SE"
        Case "slovenia": c = "SI"
        Case "slovakia": c = "SK"
        Case "turkey", "turkiye": c = "TR"
        Case "northern ireland": c = "XI"
        Case Else
            If Len(l) = 2 Then c = UCase$(l)
    End Select
    If InStr(" AT BE BG CY CZ DE DK EE EL ES FI FR HR HU IE IT IS LI LT LU LV MT NL NO PL PT RO SE SI SK TR XI ", _
             " " & c & " ") > 0 And Len(c) = 2 Then ToEUCountry = c
End Function

Private Function ToCountry(ByVal v As String) As String
    Dim l As String, c As String
    l = LCase$(Trim$(v))
    If Len(l) = 0 Then Exit Function
    c = ToEUCountry(v)
    If Len(c) = 0 Then
        Select Case l
            Case "india": c = "IN"
            Case "china", "people's republic of china", "prc": c = "CN"
            Case "united states", "united states of america", "usa", "u.s.a.", "us": c = "US"
            Case "united kingdom", "uk", "great britain", "england", "scotland", "wales", "gb": c = "UK"
            Case "switzerland": c = "CH"
            Case "japan": c = "JP"
            Case "south korea", "korea", "republic of korea": c = "KR"
            Case "canada": c = "CA"
            Case "australia": c = "AU"
            Case "new zealand": c = "NZ"
            Case "israel": c = "IL"
            Case "singapore": c = "SG"
            Case "taiwan": c = "TW"
            Case "hong kong": c = "HK"
            Case "malaysia": c = "MY"
            Case "thailand": c = "TH"
            Case "vietnam", "viet nam": c = "VN"
            Case "indonesia": c = "ID"
            Case "pakistan": c = "PK"
            Case "bangladesh": c = "BD"
            Case "sri lanka": c = "LK"
            Case "united arab emirates", "uae": c = "AE"
            Case "saudi arabia": c = "SA"
            Case "south africa": c = "ZA"
            Case "egypt": c = "EG"
            Case "brazil": c = "BR"
            Case "mexico": c = "MX"
            Case "argentina": c = "AR"
            Case "russia", "russian federation": c = "RU"
            Case "ukraine": c = "UA"
            Case "serbia": c = "RS"
            Case Else
                If Len(l) = 2 Then c = UCase$(l)
        End Select
    End If
    If Len(c) = 2 And InCodeList(c, WorldCodes()) Then ToCountry = c
End Function

Private Function CleanCode(ByVal v As String) As String
    v = Replace(v, " ", "")
    v = Replace(v, ChrW$(160), "")
    v = Replace(v, vbTab, "")
    v = Replace(v, vbCr, "")
    v = Replace(v, vbLf, "")
    CleanCode = v
End Function

Private Function CleanEmdn(ByVal v As String) As String
    Dim item As Variant, out As String, c As String
    For Each item In SplitList(UCase$(v))
        c = CleanCode(CStr(item))
        If Len(c) > 0 Then
            If Not (c Like "[A-Z]#*") Then Exit Function
            out = out & " " & c
        End If
    Next item
    CleanEmdn = Mid$(out, 2)
End Function

Private Function SplitList(ByVal v As String) As Collection
    Dim out As New Collection, item As Variant
    v = Replace(v, vbCrLf, ";")
    v = Replace(v, vbLf, ";")
    v = Replace(v, ",", ";")
    v = Replace(v, "/", ";")
    v = Replace(v, " and ", ";")
    For Each item In Split(v, ";")
        If Len(Trim$(item)) > 0 Then out.Add Trim$(item)
    Next item
    Set SplitList = out
End Function

' Pulls codes such as SHC008 or CW006 out of a text; rest receives the remaining text
Private Function FindCodes(ByVal v As String, ByVal prefix As String, ByRef rest As String) As Collection
    Dim out As New Collection, i As Long, n As Long, tok As String
    n = Len(prefix)
    rest = v
    i = 1
    Do While i <= Len(v) - n - 2
        tok = UCase$(Mid$(v, i, n + 3))
        If tok Like prefix & "###" Then
            If i + n + 3 > Len(v) Or Not (Mid$(v, i + n + 3, 1) Like "#") Then
                out.Add tok
                rest = Replace(rest, Mid$(v, i, n + 3), "", 1, -1, vbTextCompare)
                i = i + n + 3
            Else
                i = i + 1
            End If
        Else
            i = i + 1
        End If
    Loop
    rest = TrimSeparators(rest)
    Set FindCodes = out
End Function

Private Function TrimSeparators(ByVal v As String) As String
    v = Trim$(v)
    Do While Len(v) > 0
        If InStr(",;:-+()/", Left$(v, 1)) > 0 Then
            v = Trim$(Mid$(v, 2))
        ElseIf InStr(",;:-+()/", Right$(v, 1)) > 0 Then
            v = Trim$(Left$(v, Len(v) - 1))
        Else
            Exit Do
        End If
    Loop
    TrimSeparators = v
End Function

' "HIBCC A123" or "A123 (HIBCC)" -> code, with the entity in entity
Private Function SplitEntityCode(ByVal v As String, ByRef entity As String) As String
    Dim item As Variant, rest As String
    For Each item In Array("GS1", "HIBCC", "ICCBBA", "IFA")
        If InStr(1, v, CStr(item), vbTextCompare) > 0 Then
            entity = CStr(item)
            rest = Replace(v, CStr(item), "", 1, -1, vbTextCompare)
            SplitEntityCode = CleanCode(TrimSeparators(rest))
            Exit Function
        End If
    Next item
End Function

' "Text (EN)" or "EN: Text" -> text, with the language in lang
Private Function SplitLangText(ByVal v As String, ByRef lang As String) As String
    Dim code As String
    SplitLangText = v
    If Len(v) > 5 Then
        If Right$(v, 1) = ")" And Mid$(v, Len(v) - 3, 1) = "(" Then
            code = ToLang(Mid$(v, Len(v) - 2, 2))
            If Len(code) > 0 Then
                lang = code
                SplitLangText = Trim$(Left$(v, Len(v) - 4))
            End If
        ElseIf Mid$(v, 3, 1) = ":" Then
            code = ToLang(Left$(v, 2))
            If Len(code) > 0 Then
                lang = code
                SplitLangText = Trim$(Mid$(v, 4))
            End If
        End If
    End If
End Function

Private Sub LangText(ByRef s As String, ByVal lv As Long, ByVal lang As String, ByVal text As String)
    XOpen s, lv, "lsn:name"
    XVal s, lv, "lsn:language", lang
    XVal s, lv, "lsn:textValue", text
    XClose s, lv, "lsn:name"
End Sub

' The free text goes on the "Other" code if there is one, otherwise on the first code
Private Function CommentGoesHere(ByVal codes As Collection, ByVal i As Long, ByVal otherCode As String) As Boolean
    Dim j As Long
    For j = 1 To codes.Count
        If codes.Item(j) = otherCode Then
            CommentGoesHere = (codes.Item(i) = otherCode)
            Exit Function
        End If
    Next j
    CommentGoesHere = (i = 1)
End Function

Private Function FirstNumber(ByVal v As String) As Long
    Dim i As Long, digits As String, ch As String
    For i = 1 To Len(v)
        ch = Mid$(v, i, 1)
        If ch Like "#" Then
            digits = digits & ch
        ElseIf Len(digits) > 0 Then
            Exit For
        End If
    Next i
    If Len(digits) > 0 And Len(digits) < 10 Then FirstNumber = CLng(digits)
End Function

Private Function DigitsOnly(ByVal v As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(v)
        ch = Mid$(v, i, 1)
        If ch Like "#" Then DigitsOnly = DigitsOnly & ch
    Next i
End Function

Private Function IsAllDigits(ByVal v As String) As Boolean
    If Len(v) = 0 Then Exit Function
    IsAllDigits = Not (v Like "*[!0-9]*")
End Function

Private Function IsWholeNumber(ByVal v As String) As Boolean
    If Left$(v, 1) = "-" Then v = Mid$(v, 2)
    IsWholeNumber = IsAllDigits(v) And Len(v) < 6
End Function

Private Function InCodeList(ByVal code As String, ByVal list As String) As Boolean
    InCodeList = (InStr(" " & list & " ", " " & code & " ") > 0)
End Function

' ---------------------------------------------------------------------------
' EUDAMED: check list
' ---------------------------------------------------------------------------
Private Sub IssuesReset()
    mIssueCount = 0
    Set mIssueIndex = New Collection
    ReDim mIssueFile(1 To 1)
    ReDim mIssueRows(1 To 1)
    ReDim mIssueBud(1 To 1)
    ReDim mIssueUdi(1 To 1)
    ReDim mIssueLevel(1 To 1)
    ReDim mIssueMsg(1 To 1)
End Sub

Private Sub AddErr(ByRef errs As String, ByVal msg As String)
    If InStr(errs & "|", "|" & msg & "|") = 0 Then errs = errs & "|" & msg
End Sub

' Identical notes on several rows are shown once, with all the row numbers
Private Sub AddIssue(ByVal rows As String, ByVal bud As String, ByVal udi As String, _
                     ByVal level As String, ByVal msg As String)
    Dim key As String, i As Long
    If mIssueIndex Is Nothing Then IssuesReset
    key = mCurrentFile & "|" & level & "|" & msg
    If level = LVL_FIX And Len(bud & udi) > 0 Then key = key & "|" & rows & "|" & bud & "|" & udi
    If ColHas(mIssueIndex, key) Then
        i = mIssueIndex.Item(key)
        mIssueRows(i) = mIssueRows(i) & ", " & rows
        If mIssueBud(i) <> bud Then mIssueBud(i) = ""
        If mIssueUdi(i) <> udi Then mIssueUdi(i) = ""
        Exit Sub
    End If
    mIssueCount = mIssueCount + 1
    If mIssueCount > UBound(mIssueMsg) Then
        ReDim Preserve mIssueFile(1 To mIssueCount * 2)
        ReDim Preserve mIssueRows(1 To mIssueCount * 2)
        ReDim Preserve mIssueBud(1 To mIssueCount * 2)
        ReDim Preserve mIssueUdi(1 To mIssueCount * 2)
        ReDim Preserve mIssueLevel(1 To mIssueCount * 2)
        ReDim Preserve mIssueMsg(1 To mIssueCount * 2)
    End If
    mIssueFile(mIssueCount) = mCurrentFile
    mIssueRows(mIssueCount) = rows
    mIssueBud(mIssueCount) = bud
    mIssueUdi(mIssueCount) = udi
    mIssueLevel(mIssueCount) = level
    mIssueMsg(mIssueCount) = msg
    mIssueIndex.Add mIssueCount, key
End Sub

Private Function IssueTotal(ByVal level As String) As Long
    Dim i As Long
    For i = 1 To mIssueCount
        If mIssueLevel(i) = level Then IssueTotal = IssueTotal + 1
    Next i
End Function

Private Function RowList(ByVal g As Collection, ByVal firstRow As Long) As String
    Dim i As Long, out As String
    For i = 1 To g.Count
        out = out & ", " & (firstRow + g.Item(i) - 1)
    Next i
    RowList = CompressRows(Mid$(out, 3))
End Function

' "2, 3, 4, 5, 9" -> "2-5, 9"
Private Function CompressRows(ByVal v As String) As String
    Dim parts As Variant, i As Long, out As String, startN As Long, prevN As Long, n As Long, p As String
    parts = Split(ExpandRanges(Replace(v, " ", "")), ",")
    For i = LBound(parts) To UBound(parts)
        p = parts(i)
        If Not IsAllDigits(p) Then
            CompressRows = v
            Exit Function
        End If
    Next i
    SortNumbers parts
    startN = -1
    For i = LBound(parts) To UBound(parts)
        n = CLng(parts(i))
        If startN = -1 Then
            startN = n
        ElseIf n <> prevN + 1 Then
            out = out & ", " & RangeText(startN, prevN)
            startN = n
        End If
        prevN = n
    Next i
    If startN <> -1 Then out = out & ", " & RangeText(startN, prevN)
    CompressRows = Mid$(out, 3)
End Function

' "2-4,7" -> "2,3,4,7"
Private Function ExpandRanges(ByVal v As String) As String
    Dim parts As Variant, i As Long, j As Long, a As String, b As String, out As String, p As Long
    parts = Split(v, ",")
    For i = LBound(parts) To UBound(parts)
        p = InStr(parts(i), "-")
        If p > 1 Then
            a = Left$(parts(i), p - 1)
            b = Mid$(parts(i), p + 1)
            If IsAllDigits(a) And IsAllDigits(b) And Len(a) < 8 And Len(b) < 8 Then
                For j = CLng(a) To CLng(b)
                    out = out & "," & j
                Next j
            Else
                out = out & "," & parts(i)
            End If
        Else
            out = out & "," & parts(i)
        End If
    Next i
    ExpandRanges = Mid$(out, 2)
End Function

Private Sub SortNumbers(ByRef parts As Variant)
    Dim i As Long, j As Long, t As Variant
    For i = LBound(parts) + 1 To UBound(parts)
        t = parts(i)
        j = i - 1
        Do While j >= LBound(parts)
            If CLng(parts(j)) <= CLng(t) Then Exit Do
            parts(j + 1) = parts(j)
            j = j - 1
        Loop
        parts(j + 1) = t
    Next i
End Sub

Private Function RangeText(ByVal a As Long, ByVal b As Long) As String
    If a = b Then RangeText = CStr(a) Else RangeText = a & "-" & b
End Function

' ---------------------------------------------------------------------------
' General helpers
' ---------------------------------------------------------------------------
Private Function ColHas(ByVal col As Collection, ByVal key As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = col.Item(key)
    ColHas = (Err.Number = 0)
    Err.Clear
End Function

Private Function Ind(ByVal lv As Long) As String
    Ind = Space$(lv * 2)
End Function

Private Sub XOpen(ByRef s As String, ByRef lv As Long, ByVal tag As String)
    s = s & Ind(lv) & "<" & tag & ">" & vbCrLf
    lv = lv + 1
End Sub

Private Sub XClose(ByRef s As String, ByRef lv As Long, ByVal tag As String)
    lv = lv - 1
    s = s & Ind(lv) & "</" & tag & ">" & vbCrLf
End Sub

Private Sub XVal(ByRef s As String, ByVal lv As Long, ByVal tag As String, ByVal v As String)
    s = s & Ind(lv) & "<" & tag & ">" & XmlEscape(v, False) & "</" & tag & ">" & vbCrLf
End Sub

Private Function NewGuid() As String
    Static seeded As Boolean
    Dim i As Long, s As String
    If Not seeded Then
        Randomize
        seeded = True
    End If
    For i = 1 To 32
        s = s & LCase$(Hex$(Int(Rnd * 16)))
        If i = 8 Or i = 12 Or i = 16 Or i = 20 Then s = s & "-"
    Next i
    NewGuid = s
End Function

Private Function IsoNow() As String
    Dim d As Date
    d = Now
    IsoNow = Year(d) & "-" & Right$("0" & Month(d), 2) & "-" & Right$("0" & Day(d), 2) & "T" & _
             Right$("0" & Hour(d), 2) & ":" & Right$("0" & Minute(d), 2) & ":" & Right$("0" & Second(d), 2)
End Function

Private Function CellTextRaw(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    Select Case VarType(v)
        Case vbEmpty, vbNull
            CellTextRaw = ""
        Case vbDate
            CellTextRaw = Year(v) & "-" & Right$("0" & Month(v), 2) & "-" & Right$("0" & Day(v), 2)
        Case vbBoolean
            If v Then CellTextRaw = "Yes" Else CellTextRaw = "No"
        Case vbDouble, vbSingle, vbCurrency, vbDecimal, vbInteger, vbLong
            CellTextRaw = NumToText(v)
        Case Else
            CellTextRaw = CStr(v)
    End Select
End Function

Private Function NumToText(ByVal v As Variant) As String
    Static decSep As String
    Dim s As String
    If Len(decSep) = 0 Then decSep = Mid$(Format$(0.5, "0.0"), 2, 1)
    s = Format$(v, "0.###############")
    If decSep <> "." Then s = Replace(s, decSep, ".")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    NumToText = s
End Function

Private Function RowIsEmpty(ByRef data As Variant, ByVal r As Long, ByVal nCols As Long) As Boolean
    Dim c As Long
    For c = 1 To nCols
        If IsError(data(r, c)) Then Exit Function
        If Len(Trim$(CStr(data(r, c)))) > 0 Then Exit Function
    Next c
    RowIsEmpty = True
End Function

Private Function XmlEscape(ByVal s As String, ByVal forAttribute As Boolean) As String
    Dim code As Long
    If Len(s) = 0 Then Exit Function

    For code = 0 To 31
        If code <> 9 And code <> 10 And code <> 13 Then
            If InStr(s, ChrW$(code)) > 0 Then s = Replace(s, ChrW$(code), "")
        End If
    Next code

    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    s = Replace(s, "'", "&apos;")

    If forAttribute Then
        s = Replace(s, vbCr, "&#13;")
        s = Replace(s, vbLf, "&#10;")
        s = Replace(s, vbTab, "&#9;")
    End If
    XmlEscape = s
End Function

Private Function ShcCodes() As String
    Dim s As String
    s = s & "SHC001 SHC002 SHC003 SHC004 SHC005 SHC006 SHC007 SHC008 SHC009 SHC010 SHC012 SHC013 SHC014 SHC015 SHC016 SHC017 SHC018 SHC019 SHC021 SHC022 SHC023 SHC024 SHC025 SHC033 SHC035 SHC036 SHC037 SHC038 SHC042 SHC044 SHC045 SHC046 SHC099 "
    ShcCodes = Trim$(s)
End Function

Private Function CwCodes() As String
    Dim s As String
    s = s & "CW001 CW006 CW007 CW008 CW009 CW010 CW011 CW012 CW013 CW014 CW015 CW016 CW017 CW018 CW020 CW022 CW023 CW024 CW025 CW026 CW027 CW028 CW029 CW030 CW031 CW032 CW035 CW036 CW037 CW038 CW039 CW040 CW041 CW042 CW043 CW044 CW045 CW046 CW047 CW048 CW049 CW050 CW051 CW052 CW053 CW054 CW055 CW056 CW057 CW058 CW059 CW060 CW061 CW062 CW063 CW064 CW065 CW066 CW067 CW068 CW069 CW070 CW071 CW072 CW073 CW074 CW075 CW076 CW077 CW078 CW079 CW080 CW081 CW082 CW083 CW084 CW085 CW086 CW087 CW088 CW089 CW090 CW091 CW092 CW093 CW094 CW095 CW096 CW097 CW098 CW099 CW100 CW101 CW102 CW103 CW104 CW105 CW106 CW107 CW108 CW109 CW110 CW111 CW112 CW113 CW114 CW115 CW116 CW117 CW118 "
    s = s & "CW119 CW120 CW121 CW122 CW123 CW124 CW125 CW126 CW127 CW128 CW129 CW130 CW131 CW132 CW133 CW134 CW135 CW136 CW137 CW138 CW139 CW140 CW141 CW142 CW143 CW144 CW146 CW147 CW148 CW149 CW150 CW151 CW152 CW153 CW154 CW155 CW156 CW157 CW158 CW159 CW160 CW161 CW162 CW163 CW164 CW165 CW166 CW167 CW168 CW169 CW170 CW171 CW172 CW173 CW175 CW176 CW177 CW178 CW179 CW180 CW181 CW182 CW183 CW184 CW185 CW186 CW187 CW188 CW189 CW190 CW191 CW192 CW193 CW194 CW195 CW196 CW197 CW198 CW199 CW201 CW202 CW203 CW206 CW207 CW208 CW209 CW210 CW211 CW212 CW213 CW216 CW217 CW218 CW219 CW220 CW221 CW223 CW224 CW225 CW226 CW254 CW255 CW257 CW258 CW259 CW260 CW261 CW262 CW263 CW264 "
    s = s & "CW265 CW266 CW267 CW268 CW269 CW270 CW271 CW272 CW273 CW274 CW275 CW276 CW277 CW278 CW279 CW280 CW281 CW282 CW283 CW284 CW285 CW286 CW287 CW288 CW289 CW290 CW291 CW292 CW293 CW294 CW295 CW296 CW297 CW298 CW299 CW300 CW301 CW302 CW303 CW304 CW305 CW306 CW307 CW308 CW309 CW310 CW311 CW312 CW313 CW314 CW315 CW316 CW317 CW318 CW319 CW320 CW321 CW322 CW323 CW324 CW325 CW326 CW327 CW328 CW329 CW330 CW331 CW332 CW333 CW334 CW335 CW336 CW337 CW338 CW339 CW340 CW341 CW342 CW343 CW344 CW345 CW346 CW347 CW348 CW349 CW350 CW351 CW352 CW353 CW354 CW355 CW356 CW357 CW358 CW359 CW360 CW361 CW362 CW363 CW364 CW365 CW366 CW367 CW368 CW369 CW370 CW371 CW372 CW373 CW374 "
    s = s & "CW375 CW376 CW377 CW378 CW379 CW380 CW381 CW382 CW383 CW384 CW385 CW386 CW387 CW388 CW389 CW390 CW391 CW392 CW393 CW394 CW395 CW396 CW397 CW398 CW399 CW400 CW401 CW402 CW403 CW404 CW405 CW406 CW407 CW408 CW409 CW410 CW411 CW412 CW413 CW414 CW415 CW416 CW417 CW418 CW419 CW420 CW421 CW422 CW423 CW424 CW425 CW426 CW427 CW428 CW429 CW430 CW431 CW432 CW433 CW434 CW435 CW436 CW437 CW438 CW439 CW440 CW441 CW442 CW443 CW444 CW445 CW446 CW447 CW448 CW449 CW450 CW451 CW452 CW453 CW454 CW455 CW456 CW457 CW458 CW459 CW460 CW461 CW462 CW463 CW464 CW465 CW466 CW999 "
    CwCodes = Trim$(s)
End Function

Private Function WorldCodes() As String
    Dim s As String
    s = s & "AD AE AF AG AI AL AM AO AQ AR AS AT AU AW AX AZ BA BB BD BE BF BG BH BI BJ BL BM BN BO BR BS BT BV BW BY BZ CA CC CD CF CG CH CI CK CL CM CN CO CR CU CV CX CY CZ DE DJ DK CW DM DO DZ EC EE EG EH EL ER ES ET FI FJ FK FM FO FR GA GD GE GF GG GH GI GL GM GN GP GQ GS GT GU GW GY HK HM HN HR HT HU ID IE IL IM IN IO IQ IR IS IT JE JM JO JP KE KG KH KI KM KN KP KR KW KY KZ LA LB LC LI LK LR LS LT LU LV LY MA MC MD ME MF MG MH MK ML MM MN MO MP MQ MR MS MT MU MV MW MX MY MZ NA NC NE NF NG NI NL NO NP NR NU NZ OM PA PE PF PG PH PK PL PM PN PR PS PT PW PY QA RE RO RS RU RW SA SB SC SD SE SG SH SI SJ SK "
    s = s & "SL SM SN SO SR SS ST SV SY SZ TC TD TF TG TH TJ TK TL TM TN TO TR TT TV TW TZ UA UG UK UM US UY UZ VA VC VE VG VI VN VU WF WS XI YE YT ZA ZM ZW "
    WorldCodes = Trim$(s)
End Function

' ---------------------------------------------------------------------------
' Simple XML
' ---------------------------------------------------------------------------
Private Function WriteRange(ByVal rng As Range, ByRef opt As ExportOptions, _
                            ByVal indent As String) As Long
    Dim data As Variant, headers As Variant, keep() As Boolean
    Dim r As Long, c As Long, nRows As Long, nCols As Long
    Dim txt As String, rowXml As String, written As Long

    nRows = rng.Rows.Count
    nCols = rng.Columns.Count
    If nRows < 2 Then Exit Function

    data = rng.Value
    ReDim keep(1 To nCols)
    For c = 1 To nCols
        keep(c) = ColumnHasContent(data, c, nRows)
    Next c
    headers = BuildHeaders(data, nCols)

    For r = 2 To nRows
        If r Mod 2000 = 0 Then
            Application.StatusBar = "Converting " & rng.Worksheet.Name & ": row " & r & " of " & nRows
            DoEvents
        End If

        If Not RowIsEmpty(data, r, nCols) Then
            If opt.UseAttributes Then
                rowXml = indent & "<" & opt.RowName
            Else
                BufAdd indent & "<" & opt.RowName & ">"
            End If

            For c = 1 To nCols
                If keep(c) Then
                    txt = CellText(data(r, c), rng, r, c, opt.UseDisplayedText)
                    If Not (opt.SkipEmptyCells And Len(txt) = 0) Then
                        If opt.UseAttributes Then
                            rowXml = rowXml & " " & headers(c) & "=""" & XmlEscape(txt, True) & """"
                        ElseIf Len(txt) = 0 Then
                            BufAdd indent & "  <" & headers(c) & "/>"
                        Else
                            BufAdd indent & "  <" & headers(c) & ">" & XmlEscape(txt, False) & _
                                   "</" & headers(c) & ">"
                        End If
                    End If
                End If
            Next c

            If opt.UseAttributes Then
                BufAdd rowXml & "/>"
            Else
                BufAdd indent & "</" & opt.RowName & ">"
            End If
            written = written + 1
        End If
    Next r

    WriteRange = written
End Function

Private Function BuildHeaders(ByRef data As Variant, ByVal nCols As Long) As Variant
    Dim h() As String, c As Long, k As Long
    Dim baseName As String, cand As String, seen As Object

    Set seen = CreateObject("Scripting.Dictionary")
    ReDim h(1 To nCols)
    For c = 1 To nCols
        If IsError(data(1, c)) Then baseName = "" Else baseName = CStr(data(1, c))
        baseName = CleanName(baseName, "Column_" & c)
        cand = baseName
        k = 1
        Do While seen.Exists(cand)
            k = k + 1
            cand = baseName & "_" & k
        Loop
        seen.Add cand, True
        h(c) = cand
    Next c
    BuildHeaders = h
End Function

Private Function ColumnHasContent(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long) As Boolean
    Dim r As Long
    For r = 1 To nRows
        If IsError(data(r, c)) Then ColumnHasContent = True: Exit Function
        If Len(CStr(data(r, c))) > 0 Then ColumnHasContent = True: Exit Function
    Next r
End Function

Private Function CellText(ByVal v As Variant, ByVal rng As Range, ByVal r As Long, _
                          ByVal c As Long, ByVal displayed As Boolean) As String
    If displayed Or IsError(v) Then
        CellText = rng.Cells(r, c).Text
        Exit Function
    End If

    Select Case VarType(v)
        Case vbEmpty, vbNull
            CellText = ""
        Case vbDate
            If CDbl(v) < 1 Then
                CellText = Format$(v, "hh\:nn\:ss")
            ElseIf CDbl(v) = Int(CDbl(v)) Then
                CellText = Format$(v, "yyyy\-mm\-dd")
            Else
                CellText = Format$(v, "yyyy\-mm\-dd\Thh\:nn\:ss")
            End If
        Case vbBoolean
            CellText = IIf(v, "true", "false")
        Case vbDouble, vbSingle, vbCurrency, vbDecimal, vbInteger, vbLong
            CellText = NumToText(v)
        Case Else
            CellText = CStr(v)
    End Select
End Function

Private Function CleanName(ByVal s As String, ByVal fallback As String) As String
    Dim i As Long, ch As String, out As String
    s = Trim$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[-A-Za-z0-9_.]" Then
            out = out & ch
        Else
            out = out & "_"
        End If
    Next i
    Do While InStr(out, "__") > 0
        out = Replace(out, "__", "_")
    Loop
    If Len(out) > 1 And Right$(out, 1) = "_" Then out = Left$(out, Len(out) - 1)
    If Len(out) = 0 Or out = "_" Then out = fallback
    If Not (Left$(out, 1) Like "[A-Za-z_]") Then out = "_" & out
    CleanName = out
End Function

Private Sub BufReset()
    ReDim mBuf(0 To 1023)
    mCount = 0
End Sub

Private Sub BufAdd(ByVal s As String)
    If mCount > UBound(mBuf) Then ReDim Preserve mBuf(0 To UBound(mBuf) * 2 + 1)
    mBuf(mCount) = s
    mCount = mCount + 1
End Sub

Private Function BufText() As String
    If mCount = 0 Then Exit Function
    ReDim Preserve mBuf(0 To mCount - 1)
    BufText = Join(mBuf, vbCrLf) & vbCrLf
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim txtStream As Object, binStream As Object

    Set txtStream = CreateObject("ADODB.Stream")
    txtStream.Type = 2
    txtStream.Charset = "utf-8"
    txtStream.Open
    txtStream.WriteText text
    txtStream.Position = 3

    Set binStream = CreateObject("ADODB.Stream")
    binStream.Type = 1
    binStream.Open
    txtStream.CopyTo binStream
    binStream.SaveToFile path, 2

    binStream.Close
    txtStream.Close
End Sub

