Attribute VB_Name = "GFS_Intake_Macro"
Option Explicit

' =============================================================================
' GFS Clinical Intake Kiosk (Route 2: Pure Offline Windows Excel VBA)
' Decodes GFS1:<base64url> QR payloads and writes UTF-8 BOM single-case CSVs
' compatible with Excel Power Query (From Folder -> Master Database).
' =============================================================================

Private Const SHEET_INTAKE As String = "Intake"
Private Const SHEET_CONFIG As String = "Config"
Private Const CELL_QR As String = "C5"
Private Const CELL_INITIALS As String = "C7"
Private Const CELL_CASENO As String = "C9"
Private Const CELL_REMARKS As String = "C11"
Private Const CELL_STATUS As String = "C13"

' -----------------------------------------------------------------------------
' 1. ONE-TIME WORKBOOK SETUP (Run via Alt+F8 -> SetupIntakeSheet)
' -----------------------------------------------------------------------------
Public Sub SetupIntakeSheet()
    Dim wsCfg As Worksheet
    Dim wsIn As Worksheet
    Dim shp As Shape

    Application.ScreenUpdating = False
    On Error GoTo Cleanup

    ' Create or reset Config sheet
    Set wsCfg = GetOrCreateSheet(SHEET_CONFIG)
    wsCfg.Cells.Clear
    wsCfg.Range("A1").Value = "Setting"
    wsCfg.Range("B1").Value = "Value"
    wsCfg.Range("C1").Value = "Notes"
    wsCfg.Range("A1:C1").Font.Bold = True
    wsCfg.Range("A1:C1").Interior.Color = RGB(226, 232, 240)

    wsCfg.Range("A2").Value = "OutputFolder"
    wsCfg.Range("B2").Value = ""
    wsCfg.Range("C2").Value = "Leave blank to use <Workbook Folder>\GFS_Intake_CSVs\, or enter UNC path e.g. \\Server\Share\GFS_Intake_CSVs\"
    wsCfg.Columns("A:C").AutoFit

    ' Create or format Intake Kiosk sheet
    Set wsIn = GetOrCreateSheet(SHEET_INTAKE)
    If wsIn.ProtectContents Then wsIn.Unprotect
    wsIn.Cells.Clear

    For Each shp In wsIn.Shapes
        If shp.Name = "btnSubmitIntake" Or shp.Name = "btnClearIntake" Then
            shp.Delete
        End If
    Next shp

    wsIn.Activate
    ActiveWindow.DisplayGridlines = False

    ' Lock everything by default; only unlock the 4 input cells
    wsIn.Cells.Locked = True

    wsIn.Columns("A").ColumnWidth = 4
    wsIn.Columns("B").ColumnWidth = 26
    wsIn.Columns("C").ColumnWidth = 64
    wsIn.Columns("D").ColumnWidth = 4

    ' Header Banner
    With wsIn.Range("B2:C2")
        .Merge
        .Value = "GFS BASE CLINICAL INTAKE KIOSK (OFFLINE QR -> EXCEL)"
        .Font.Name = "Segoe UI"
        .Font.Size = 14
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(3, 105, 161)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    wsIn.Rows(2).RowHeight = 36

    With wsIn.Range("B3:C3")
        .Merge
        .Value = "Step 1: Click C5 & scan QR  |  Step 2: Enter Initials & Case No.  |  Step 3: Click SUBMIT RECORD"
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Color = RGB(71, 85, 105)
        .Interior.Color = RGB(241, 245, 249)
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    wsIn.Rows(3).RowHeight = 22

    ' Field Labels & Unlocked Input Boxes
    StyleInputRow wsIn, 5, "1. Scan QR Code (GFS1:...)*", True
    StyleInputRow wsIn, 7, "2. Crew Name Initials *", False
    StyleInputRow wsIn, 9, "3. Case Number *", False
    StyleInputRow wsIn, 11, "4. Base Remarks (Optional)", False

    wsIn.Range(CELL_QR).NumberFormat = "@"
    wsIn.Range(CELL_INITIALS).NumberFormat = "@"
    wsIn.Range(CELL_CASENO).NumberFormat = "@"
    wsIn.Range(CELL_REMARKS).NumberFormat = "@"

    ' Status Line
    wsIn.Range("B13").Value = "Status"
    wsIn.Range("B13").Font.Name = "Segoe UI"
    wsIn.Range("B13").Font.Bold = True
    wsIn.Range("B13").Font.Color = RGB(71, 85, 105)
    With wsIn.Range(CELL_STATUS)
        .Value = "Ready. Click C5 and scan QR code with 2D barcode scanner."
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(51, 65, 85)
        .Interior.Color = RGB(248, 250, 252)
        .Borders.Color = RGB(203, 213, 225)
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    wsIn.Rows(13).RowHeight = 28

    ' Buttons on Row 15
    wsIn.Rows(15).RowHeight = 42
    Dim leftSubmit As Double
    Dim topBtn As Double
    leftSubmit = wsIn.Range("C15").Left
    topBtn = wsIn.Range("C15").Top + 3

    Set shp = wsIn.Shapes.AddShape(msoShapeRoundedRectangle, leftSubmit, topBtn, 220, 36)
    With shp
        .Name = "btnSubmitIntake"
        .OnAction = "SubmitIntakeRecord"
        .Fill.ForeColor.RGB = RGB(5, 150, 105)
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = "SUBMIT RECORD"
        .TextFrame2.TextRange.Font.Name = "Segoe UI"
        .TextFrame2.TextRange.Font.Size = 12
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With

    Set shp = wsIn.Shapes.AddShape(msoShapeRoundedRectangle, leftSubmit + 236, topBtn, 120, 36)
    With shp
        .Name = "btnClearIntake"
        .OnAction = "ClearIntakeForm"
        .Fill.ForeColor.RGB = RGB(100, 116, 139)
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = "Clear Form"
        .TextFrame2.TextRange.Font.Name = "Segoe UI"
        .TextFrame2.TextRange.Font.Size = 10.5
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With

    wsIn.Range(CELL_QR).Select

Cleanup:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "SetupIntakeSheet error: " & Err.Description, vbCritical, "GFS Intake"
    Else
        MsgBox "Intake Kiosk setup complete!" & vbCrLf & _
               "Save this workbook as Excel Macro-Enabled Workbook (.xlsm).", vbInformation, "GFS Intake"
    End If
End Sub

Private Sub StyleInputRow(ByVal ws As Worksheet, ByVal r As Long, ByVal labelText As String, ByVal isMono As Boolean)
    ws.Rows(r).RowHeight = 32
    ws.Rows(r + 1).RowHeight = 8
    With ws.Cells(r, 2)
        .Value = labelText
        .Font.Name = "Segoe UI"
        .Font.Size = 10.5
        .Font.Bold = True
        .Font.Color = RGB(30, 41, 59)
        .VerticalAlignment = xlCenter
    End With
    With ws.Cells(r, 3)
        .Locked = False
        .Value = ""
        .Font.Name = IIf(isMono, "Consolas", "Segoe UI")
        .Font.Size = IIf(isMono, 9.5, 11)
        .Interior.Color = RGB(255, 255, 255)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(148, 163, 184)
        .Borders.Weight = xlMedium
        .VerticalAlignment = xlCenter
        .WrapText = False
    End With
End Sub

' -----------------------------------------------------------------------------
' 2. SUBMIT & CLEAR ACTIONS
' -----------------------------------------------------------------------------
Public Sub SubmitIntakeRecord()
    Dim wsIn As Worksheet
    Dim rawQr As String
    Dim initials As String
    Dim caseNo As String
    Dim remarks As String
    Dim payload As Object
    Dim outFolder As String
    Dim fileName As String
    Dim fullPath As String
    Dim csvContent As String

    On Error GoTo ErrHandler
    Set wsIn = GetIntakeSheet(True)
    If wsIn Is Nothing Then
        MsgBox "Unable to locate or create the Intake sheet.", vbCritical, "GFS Intake"
        Exit Sub
    End If

    rawQr = Trim$(CStr(wsIn.Range(CELL_QR).Value))
    initials = UCase$(Trim$(CStr(wsIn.Range(CELL_INITIALS).Value)))
    caseNo = Trim$(CStr(wsIn.Range(CELL_CASENO).Value))
    remarks = Trim$(CStr(wsIn.Range(CELL_REMARKS).Value))

    If Len(rawQr) = 0 Then
        SetStatus wsIn, "Please scan or paste the GFS1 QR payload in C5.", True
        wsIn.Range(CELL_QR).Select
        Exit Sub
    End If
    If Left$(rawQr, 5) <> "GFS1:" Then
        SetStatus wsIn, "Invalid QR payload (must start with GFS1:).", True
        wsIn.Range(CELL_QR).Select
        Exit Sub
    End If
    If Len(initials) = 0 Then
        SetStatus wsIn, "Please enter Crew Name Initials in C7.", True
        wsIn.Range(CELL_INITIALS).Select
        Exit Sub
    End If
    If Len(caseNo) = 0 Then
        SetStatus wsIn, "Please enter Case Number in C9.", True
        wsIn.Range(CELL_CASENO).Select
        Exit Sub
    End If

    Set payload = DecodeGfs1Payload(rawQr)
    If payload Is Nothing Then
        SetStatus wsIn, "Unable to decode GFS1 QR payload.", True
        Exit Sub
    End If
    If CStr(DictVal(payload, "v")) <> "1" Then
        SetStatus wsIn, "Unsupported GFS payload version.", True
        Exit Sub
    End If

    outFolder = ResolveOutputFolder()
    If Not EnsureFolderExists(outFolder) Then
        SetStatus wsIn, "Cannot access or create output folder: " & outFolder, True
        Exit Sub
    End If

    csvContent = BuildSingleCaseCsv(payload, caseNo, initials, remarks)
    fileName = "GFS_" & SafeFilenamePart(caseNo) & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".csv"
    fullPath = outFolder & fileName

    WriteUtf8BomFile fullPath, csvContent

    ' Clear inputs immediately so next user cannot view previous case
    wsIn.Range(CELL_QR).Value = ""
    wsIn.Range(CELL_INITIALS).Value = ""
    wsIn.Range(CELL_CASENO).Value = ""
    wsIn.Range(CELL_REMARKS).Value = ""

    SetStatus wsIn, "Submitted " & caseNo & " (" & initials & ") at " & Format$(Now, "hh:nn:ss") & " -> " & fileName, False
    wsIn.Range(CELL_QR).Select
    Exit Sub

ErrHandler:
    If Not wsIn Is Nothing Then
        SetStatus wsIn, "Submit failed: " & Err.Description, True
    Else
        MsgBox "Submit failed: " & Err.Description, vbCritical, "GFS Intake"
    End If
End Sub

Public Sub ClearIntakeForm()
    Dim wsIn As Worksheet
    Set wsIn = GetIntakeSheet(True)
    If wsIn Is Nothing Then Exit Sub
    wsIn.Range(CELL_QR).Value = ""
    wsIn.Range(CELL_INITIALS).Value = ""
    wsIn.Range(CELL_CASENO).Value = ""
    wsIn.Range(CELL_REMARKS).Value = ""
    SetStatus wsIn, "Form cleared. Ready for next QR scan.", False
    wsIn.Range(CELL_QR).Select
End Sub

Public Sub TestWithSampleQR()
    Dim wsIn As Worksheet
    Set wsIn = GetIntakeSheet(True)
    If wsIn Is Nothing Then Exit Sub
    wsIn.Range(CELL_QR).Value = _
        "GFS1:eyJ2IjoxLCJkdCI6IjIwMjYtMTItMDUiLCJtdCI6IkNBU0VWQUMiLCJjYXQiOiJBKyIsImxvYyI6IkhLMDEiLCJ0MCI6IjE0OjA1" & _
        "IiwidDEiOiIxNDoyMCIsInQyIjoiMTQ6MzIiLCJ0MyI6IjE0OjQ4Iiwic3giOiJNIiwiYWciOjU0LCJhbCI6Ik5LREEiLCJjYyI6IkNo" & _
        "ZXN0IHBhaW4iLCJzbSI6IkhUTiwgRE07IG9uc2V0IDFociBhZ28iLCJ2YyI6MiwidjEiOnsidCI6IjE0OjIyIiwiYXZwdSI6IkEiLCJn" & _
        "Y3MiOiIxNSIsImFpciI6IlBhdGVudCIsImJwIjoiMTQyLzg4IiwiaHIiOiI5NiIsInNwbzIiOiI5NyUiLCJvMiI6Ik5SQiAxNSBML21p" & _
        "biIsInJyIjoiMjAifSwidm4iOnsidCI6IjE0OjQ1IiwiYXZwdSI6IkEiLCJnY3MiOiIxNSIsImFpciI6IlBhdGVudCIsImJwIjoiMTM0" & _
        "LzgyIiwiaHIiOiI4OCIsInNwbzIiOiI5OSUiLCJvMiI6Ik5SQiAxNSBML21pbiIsInJyIjoiMTgifSwiYXMiOlsiMTQ6MjQgSCdzdGl4" & _
        "IDYuNDsgVGVtcCAzNi44QyBUeW1wYW5pYyJdLCJpbiI6WyJDaGVzdDogQ29udHVzaW9uIl0sInRyIjpbIjE0OjI1IEMtQ29sbGFyIEAg" & _
        "TmVjayJdLCJkciI6WyIxNDoyNiBBc3BpcmluIDMwMG1nIE9yYWwiXSwiaG8iOiJRTUggQSZFIiwiYmxzIjp7ImNwciI6IjE0OjIxIiwi" & _
        "cGFkcyI6IjE0OjIyIiwic2giOjEsImFkciI6MSwicm9zYyI6IjE0OjI2IiwiZHVyIjoiMDU6MDAifX0"
    wsIn.Range(CELL_INITIALS).Value = "TEST"
    wsIn.Range(CELL_CASENO).Value = "GFS-TEST-001"
    wsIn.Range(CELL_REMARKS).Value = "Sample test entry"
    SetStatus wsIn, "Sample QR loaded. Click SUBMIT RECORD to test CSV generation.", False
End Sub

Private Sub SetStatus(ByVal wsIn As Worksheet, ByVal msg As String, ByVal isErr As Boolean)
    With wsIn.Range(CELL_STATUS)
        .Value = msg
        If isErr Then
            .Font.Color = RGB(153, 27, 27)
            .Interior.Color = RGB(254, 226, 226)
        Else
            .Font.Color = RGB(22, 101, 52)
            .Interior.Color = RGB(220, 252, 231)
        End If
    End With
End Sub

' -----------------------------------------------------------------------------
' 3. CSV BUILDING (Matches gfs-clinical-intake.html 26-column schema)
' -----------------------------------------------------------------------------
Private Function BuildSingleCaseCsv(ByVal d As Object, ByVal caseNo As String, ByVal initials As String, ByVal remarks As String) As String
    Dim headers(0 To 25) As String
    Dim vals(0 To 25) As String
    Dim i As Long
    Dim hLine As String
    Dim vLine As String

    headers(0) = "IngestedAt": headers(1) = "CaseNumber": headers(2) = "CrewInitials"
    headers(3) = "MissionDate": headers(4) = "MissionType": headers(5) = "CategoryOrNature"
    headers(6) = "CalloutLocation": headers(7) = "CalloutTime": headers(8) = "ContactTime"
    headers(9) = "OnboardTime": headers(10) = "HandoverTime": headers(11) = "Sex"
    headers(12) = "Age": headers(13) = "Allergy": headers(14) = "ChiefComplaint"
    headers(15) = "ClinicalSummary": headers(16) = "VitalsCount": headers(17) = "FirstVitals"
    headers(18) = "LastVitals": headers(19) = "Assessments": headers(20) = "Injuries"
    headers(21) = "TraumaEquipment": headers(22) = "Medications": headers(23) = "BlsSummary"
    headers(24) = "HandoverTo": headers(25) = "BaseRemarks"

    vals(0) = Format$(Now, "yyyy-mm-dd\Thh:nn:ss")
    vals(1) = caseNo
    vals(2) = initials
    vals(3) = CStr(DictVal(d, "dt"))
    vals(4) = CStr(DictVal(d, "mt"))
    vals(5) = CStr(DictVal(d, "cat"))
    vals(6) = CStr(DictVal(d, "loc"))
    vals(7) = CStr(DictVal(d, "t0"))
    vals(8) = CStr(DictVal(d, "t1"))
    vals(9) = CStr(DictVal(d, "t2"))
    vals(10) = CStr(DictVal(d, "t3"))
    vals(11) = CStr(DictVal(d, "sx"))
    vals(12) = CStr(DictVal(d, "ag"))
    vals(13) = CStr(DictVal(d, "al"))
    vals(14) = CStr(DictVal(d, "cc"))
    vals(15) = CStr(DictVal(d, "sm"))
    vals(16) = IIf(Len(CStr(DictVal(d, "vc"))) > 0, CStr(DictVal(d, "vc")), "0")
    vals(17) = FormatVitalBrief(DictObj(d, "v1"))
    vals(18) = FormatVitalBrief(DictObj(d, "vn"))
    vals(19) = JoinCollection(DictCol(d, "as"), " | ")
    vals(20) = JoinCollection(DictCol(d, "in"), " | ")
    vals(21) = JoinCollection(DictCol(d, "tr"), " | ")
    vals(22) = JoinCollection(DictCol(d, "dr"), " | ")
    vals(23) = FormatBlsBrief(DictObj(d, "bls"))
    vals(24) = CStr(DictVal(d, "ho"))
    vals(25) = remarks

    For i = 0 To 25
        If i > 0 Then
            hLine = hLine & ","
            vLine = vLine & ","
        End If
        hLine = hLine & CsvCell(headers(i))
        vLine = vLine & CsvCell(vals(i))
    Next i

    BuildSingleCaseCsv = hLine & vbCrLf & vLine
End Function

Private Function FormatVitalBrief(ByVal v As Object) As String
    Dim parts As Collection
    Dim s As String
    If v Is Nothing Then Exit Function
    Set parts = New Collection

    s = CStr(DictVal(v, "t")): If Len(s) > 0 Then parts.Add "[" & s & "]"
    s = CStr(DictVal(v, "avpu")): If Len(s) > 0 Then parts.Add "AVPU " & s
    s = CStr(DictVal(v, "gcs")): If Len(s) > 0 Then parts.Add "GCS " & s
    s = CStr(DictVal(v, "air")): If Len(s) > 0 Then parts.Add "Airway " & s
    s = CStr(DictVal(v, "bp")): If Len(s) > 0 Then parts.Add "BP " & s
    s = CStr(DictVal(v, "hr")): If Len(s) > 0 Then parts.Add "HR " & s
    s = CStr(DictVal(v, "spo2"))
    If Len(s) > 0 Then
        Dim o2 As String
        o2 = CStr(DictVal(v, "o2"))
        parts.Add "SpO2 " & s & IIf(Len(o2) > 0, " (" & o2 & ")", "")
    End If
    s = CStr(DictVal(v, "rr")): If Len(s) > 0 Then parts.Add "RR " & s

    FormatVitalBrief = JoinCollection(parts, " | ")
End Function

Private Function FormatBlsBrief(ByVal bls As Object) As String
    Dim parts As Collection
    Dim s As String
    If bls Is Nothing Then Exit Function
    Set parts = New Collection

    s = CStr(DictVal(bls, "cpr")): If Len(s) > 0 Then parts.Add "CPR " & s
    s = CStr(DictVal(bls, "pads")): If Len(s) > 0 Then parts.Add "Pads " & s
    s = CStr(DictVal(bls, "sh")): If Len(s) > 0 Then parts.Add "Shocks " & s
    s = CStr(DictVal(bls, "adr")): If Len(s) > 0 Then parts.Add "Adr " & s
    s = CStr(DictVal(bls, "rosc")): If Len(s) > 0 Then parts.Add "ROSC " & s
    s = CStr(DictVal(bls, "dur")): If Len(s) > 0 Then parts.Add "Dur " & s

    FormatBlsBrief = JoinCollection(parts, ", ")
End Function

Private Function CsvCell(ByVal s As String) As String
    If InStr(1, s, ",") > 0 Or InStr(1, s, """") > 0 Or InStr(1, s, vbCr) > 0 Or InStr(1, s, vbLf) > 0 Then
        CsvCell = """" & Replace$(s, """", """""") & """"
    Else
        CsvCell = s
    End If
End Function

' -----------------------------------------------------------------------------
' 4. FOLDER & UTF-8 BOM FILE I/O
' -----------------------------------------------------------------------------
Private Function ResolveOutputFolder() As String
    Dim wb As Workbook
    Dim wsCfg As Worksheet
    Dim raw As String
    Dim sep As String
    sep = Application.PathSeparator
    Set wb = GetTargetWorkbook()
    On Error Resume Next
    Set wsCfg = wb.Worksheets(SHEET_CONFIG)
    On Error GoTo 0
    If Not wsCfg Is Nothing Then
        raw = Trim$(CStr(wsCfg.Range("B2").Value))
    End If
    If Len(raw) = 0 Then
        If Len(wb.Path) = 0 Then
            Err.Raise vbObjectError + 100, "ResolveOutputFolder", _
                "Please save this workbook first (as .xlsm), or set OutputFolder in Config!B2."
        End If
        raw = wb.Path & sep & "GFS_Intake_CSVs" & sep
    End If
    If Right$(raw, 1) <> sep And Right$(raw, 1) <> "\" And Right$(raw, 1) <> "/" Then
        raw = raw & sep
    End If
    ResolveOutputFolder = raw
End Function

Private Function EnsureFolderExists(ByVal folderPath As String) As Boolean
    Dim clean As String
    Dim parts() As String
    Dim cur As String
    Dim i As Long
    Dim startIdx As Long
    Dim sep As String

    sep = Application.PathSeparator
    clean = folderPath
    If Right$(clean, 1) = "\" Or Right$(clean, 1) = "/" Then clean = Left$(clean, Len(clean) - 1)
    If Len(clean) = 0 Then Exit Function

    On Error Resume Next
    If Len(Dir$(clean, vbDirectory)) > 0 Then
        EnsureFolderExists = True
        Exit Function
    End If

    If Left$(clean, 2) = "\\" Then
        parts = Split(Mid$(clean, 3), "\")
        If UBound(parts) < 1 Then Exit Function
        cur = "\\" & parts(0) & "\" & parts(1)
        startIdx = 2
        sep = "\"
    Else
        parts = Split(clean, sep)
        If Left$(clean, 1) = sep Then
            cur = ""
            startIdx = 1
        Else
            cur = parts(0)
            startIdx = 1
        End If
    End If

    For i = startIdx To UBound(parts)
        If Len(parts(i)) > 0 Then
            cur = cur & sep & parts(i)
            If Len(Dir$(cur, vbDirectory)) = 0 Then
                MkDir cur
            End If
        End If
    Next i

    EnsureFolderExists = (Len(Dir$(clean, vbDirectory)) > 0)
    On Error GoTo 0
End Function

Private Function SafeFilenamePart(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim res As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z0-9_-]" Then
            res = res & ch
        Else
            res = res & "_"
        End If
    Next i
    Do While InStr(res, "__") > 0
        res = Replace$(res, "__", "_")
    Loop
    If Left$(res, 1) = "_" Then res = Mid$(res, 2)
    If Right$(res, 1) = "_" Then res = Left$(res, Len(res) - 1)
    If Len(res) = 0 Then res = "CASE"
    SafeFilenamePart = res
End Function

Private Sub WriteUtf8BomFile(ByVal filePath As String, ByVal text As String)
    Dim bytes() As Byte
    Dim ff As Integer
    bytes = Utf16ToUtf8WithBom(text)
    ff = FreeFile
    Open filePath For Binary Access Write As #ff
    Put #ff, , bytes
    Close #ff
End Sub

Private Function Utf16ToUtf8WithBom(ByVal s As String) As Byte()
    Dim buf() As Byte
    Dim maxLen As Long
    Dim i As Long
    Dim p As Long
    Dim c As Long
    Dim c2 As Long
    Dim cp As Long

    maxLen = 3 + Len(s) * 4 + 1
    ReDim buf(0 To maxLen - 1)
    buf(0) = &HEF
    buf(1) = &HBB
    buf(2) = &HBF
    p = 3

    i = 1
    Do While i <= Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c >= &HD800& And c <= &HDBFF& And i < Len(s) Then
            c2 = AscW(Mid$(s, i + 1, 1)) And &HFFFF&
            If c2 >= &HDC00& And c2 <= &HDFFF& Then
                cp = &H10000 + ((c - &HD800&) * &H400&) + (c2 - &HDC00&)
                i = i + 1
            Else
                cp = c
            End If
        Else
            cp = c
        End If

        If cp < &H80& Then
            buf(p) = cp: p = p + 1
        ElseIf cp < &H800& Then
            buf(p) = &HC0& Or (cp \ &H40&)
            buf(p + 1) = &H80& Or (cp And &H3F&)
            p = p + 2
        ElseIf cp < &H10000 Then
            buf(p) = &HE0& Or (cp \ &H1000&)
            buf(p + 1) = &H80& Or ((cp \ &H40&) And &H3F&)
            buf(p + 2) = &H80& Or (cp And &H3F&)
            p = p + 3
        Else
            buf(p) = &HF0& Or (cp \ &H40000)
            buf(p + 1) = &H80& Or ((cp \ &H1000&) And &H3F&)
            buf(p + 2) = &H80& Or ((cp \ &H40&) And &H3F&)
            buf(p + 3) = &H80& Or (cp And &H3F&)
            p = p + 4
        End If
        i = i + 1
    Loop

    ReDim Preserve buf(0 To p - 1)
    Utf16ToUtf8WithBom = buf
End Function

' -----------------------------------------------------------------------------
' 5. PURE-VBA GFS1 DECODER (Base64url -> UTF-8 -> JSON)
' -----------------------------------------------------------------------------
Private Function DecodeGfs1Payload(ByVal raw As String) As Object
    Dim b64 As String
    Dim rawBytes() As Byte
    Dim jsonText As String
    Dim idx As Long

    b64 = Trim$(Mid$(raw, 6))
    rawBytes = Base64UrlToBytes(b64)
    jsonText = Utf8BytesToString(rawBytes)
    idx = 1
    Set DecodeGfs1Payload = ParseJsonValue(jsonText, idx)
End Function

Private Function Base64UrlToBytes(ByVal b64u As String) As Byte()
    Dim clean As String
    Dim i As Long
    Dim ch As String
    Dim lut(0 To 255) As Long
    Dim out() As Byte
    Dim p As Long
    Dim v0 As Long, v1 As Long, v2 As Long, v3 As Long
    Dim triple As Long
    Dim padCount As Long

    For i = 0 To 255: lut(i) = -1: Next i
    For i = 0 To 25: lut(Asc("A") + i) = i: Next i
    For i = 0 To 25: lut(Asc("a") + i) = 26 + i: Next i
    For i = 0 To 9: lut(Asc("0") + i) = 52 + i: Next i
    lut(Asc("+")) = 62: lut(Asc("-")) = 62
    lut(Asc("/")) = 63: lut(Asc("_")) = 63

    For i = 1 To Len(b64u)
        ch = Mid$(b64u, i, 1)
        If ch <> " " And ch <> vbCr And ch <> vbLf And ch <> vbTab Then
            clean = clean & ch
        End If
    Next i

    Do While (Len(clean) Mod 4) <> 0
        clean = clean & "="
    Loop

    If Len(clean) = 0 Then Err.Raise vbObjectError + 101, "Base64UrlToBytes", "Empty Base64 data"
    ReDim out(0 To (Len(clean) \ 4) * 3 - 1)
    p = 0

    For i = 1 To Len(clean) Step 4
        v0 = B64Val(lut, Mid$(clean, i, 1))
        v1 = B64Val(lut, Mid$(clean, i + 1, 1))
        padCount = 0
        If Mid$(clean, i + 2, 1) = "=" Then
            v2 = 0: padCount = padCount + 1
        Else
            v2 = B64Val(lut, Mid$(clean, i + 2, 1))
        End If
        If Mid$(clean, i + 3, 1) = "=" Then
            v3 = 0: padCount = padCount + 1
        Else
            v3 = B64Val(lut, Mid$(clean, i + 3, 1))
        End If

        If v0 < 0 Or v1 < 0 Or v2 < 0 Or v3 < 0 Then
            Err.Raise vbObjectError + 102, "Base64UrlToBytes", "Invalid Base64url character"
        End If

        triple = (v0 * 262144) + (v1 * 4096) + (v2 * 64) + v3
        out(p) = (triple \ 65536) And &HFF&: p = p + 1
        If padCount < 2 Then out(p) = (triple \ 256) And &HFF&: p = p + 1
        If padCount < 1 Then out(p) = triple And &HFF&: p = p + 1
    Next i

    ReDim Preserve out(0 To p - 1)
    Base64UrlToBytes = out
End Function

Private Function Utf8BytesToString(ByRef bytes() As Byte) As String
    Dim i As Long
    Dim n As Long
    Dim b0 As Long, b1 As Long, b2 As Long, b3 As Long
    Dim cp As Long
    Dim res As String

    n = UBound(bytes)
    i = LBound(bytes)
    Do While i <= n
        b0 = bytes(i)
        If b0 < &H80& Then
            res = res & ChrW$(b0)
            i = i + 1
        ElseIf (b0 And &HE0&) = &HC0& And i + 1 <= n Then
            b1 = bytes(i + 1)
            cp = ((b0 And &H1F&) * &H40&) Or (b1 And &H3F&)
            res = res & ChrW$(cp)
            i = i + 2
        ElseIf (b0 And &HF0&) = &HE0& And i + 2 <= n Then
            b1 = bytes(i + 1): b2 = bytes(i + 2)
            cp = ((b0 And &HF&) * &H1000&) Or ((b1 And &H3F&) * &H40&) Or (b2 And &H3F&)
            res = res & ChrW$(cp)
            i = i + 3
        ElseIf (b0 And &HF8&) = &HF0& And i + 3 <= n Then
            b1 = bytes(i + 1): b2 = bytes(i + 2): b3 = bytes(i + 3)
            cp = ((b0 And &H7&) * &H40000) Or ((b1 And &H3F&) * &H1000&) Or ((b2 And &H3F&) * &H40&) Or (b3 And &H3F&)
            cp = cp - &H10000
            res = res & ChrW$(&HD800& + (cp \ &H400&)) & ChrW$(&HDC00& + (cp And &H3FF&))
            i = i + 4
        Else
            res = res & "?"
            i = i + 1
        End If
    Loop
    Utf8BytesToString = res
End Function

' -----------------------------------------------------------------------------
' 6. PURE-VBA RECURSIVE-DESCENT JSON PARSER
' -----------------------------------------------------------------------------
Private Sub SkipWs(ByRef s As String, ByRef idx As Long)
    Dim ch As String
    Do While idx <= Len(s)
        ch = Mid$(s, idx, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
            idx = idx + 1
        Else
            Exit Do
        End If
    Loop
End Sub

Private Function ParseJsonValue(ByRef s As String, ByRef idx As Long) As Variant
    Dim ch As String
    SkipWs s, idx
    If idx > Len(s) Then Err.Raise vbObjectError + 103, "ParseJsonValue", "Unexpected end of JSON"
    ch = Mid$(s, idx, 1)
    Select Case ch
        Case "{"
            Set ParseJsonValue = ParseJsonObject(s, idx)
        Case "["
            Set ParseJsonValue = ParseJsonArray(s, idx)
        Case """"
            ParseJsonValue = ParseJsonString(s, idx)
        Case "t"
            If Mid$(s, idx, 4) = "true" Then idx = idx + 4: ParseJsonValue = True Else Err.Raise vbObjectError + 104
        Case "f"
            If Mid$(s, idx, 5) = "false" Then idx = idx + 5: ParseJsonValue = False Else Err.Raise vbObjectError + 105
        Case "n"
            If Mid$(s, idx, 4) = "null" Then idx = idx + 4: ParseJsonValue = "" Else Err.Raise vbObjectError + 106
        Case Else
            ParseJsonValue = ParseJsonNumber(s, idx)
    End Select
End Function

Private Function MakePair(ByVal k As String, ByRef v As Variant) As Variant
    Dim p(0 To 1) As Variant
    p(0) = k
    AssignVariant p(1), v
    MakePair = p
End Function

Private Function ParseJsonObject(ByRef s As String, ByRef idx As Long) As Collection
    Dim obj As New Collection
    Dim k As String
    Dim v As Variant
    obj.Add "__OBJ__"
    idx = idx + 1 ' skip '{'
    SkipWs s, idx
    If Mid$(s, idx, 1) = "}" Then
        idx = idx + 1
        Set ParseJsonObject = obj
        Exit Function
    End If
    Do
        SkipWs s, idx
        k = ParseJsonString(s, idx)
        SkipWs s, idx
        If Mid$(s, idx, 1) <> ":" Then Err.Raise vbObjectError + 107, "ParseJsonObject", "Expected ':'"
        idx = idx + 1
        AssignVariant v, ParseJsonValue(s, idx)
        obj.Add MakePair(k, v)
        SkipWs s, idx
        If Mid$(s, idx, 1) = "," Then
            idx = idx + 1
        ElseIf Mid$(s, idx, 1) = "}" Then
            idx = idx + 1
            Exit Do
        Else
            Err.Raise vbObjectError + 108, "ParseJsonObject", "Expected ',' or '}'"
        End If
    Loop
    Set ParseJsonObject = obj
End Function

Private Function ParseJsonArray(ByRef s As String, ByRef idx As Long) As Collection
    Dim col As New Collection
    Dim v As Variant
    idx = idx + 1 ' skip '['
    SkipWs s, idx
    If Mid$(s, idx, 1) = "]" Then
        idx = idx + 1
        Set ParseJsonArray = col
        Exit Function
    End If
    Do
        AssignVariant v, ParseJsonValue(s, idx)
        col.Add v
        SkipWs s, idx
        If Mid$(s, idx, 1) = "," Then
            idx = idx + 1
        ElseIf Mid$(s, idx, 1) = "]" Then
            idx = idx + 1
            Exit Do
        Else
            Err.Raise vbObjectError + 109, "ParseJsonArray", "Expected ',' or ']'"
        End If
    Loop
    Set ParseJsonArray = col
End Function

Private Function ParseJsonString(ByRef s As String, ByRef idx As Long) As String
    Dim ch As String
    Dim esc As String
    Dim hex4 As String
    Dim res As String
    If Mid$(s, idx, 1) <> """" Then Err.Raise vbObjectError + 110, "ParseJsonString", "Expected quote"
    idx = idx + 1
    Do While idx <= Len(s)
        ch = Mid$(s, idx, 1)
        If ch = """" Then
            idx = idx + 1
            ParseJsonString = res
            Exit Function
        ElseIf ch = "\" Then
            idx = idx + 1
            esc = Mid$(s, idx, 1)
            Select Case esc
                Case """", "\", "/": res = res & esc
                Case "b": res = res & Chr$(8)
                Case "f": res = res & Chr$(12)
                Case "n": res = res & vbLf
                Case "r": res = res & vbCr
                Case "t": res = res & vbTab
                Case "u"
                    hex4 = Mid$(s, idx + 1, 4)
                    res = res & ChrW$(CLng("&H" & hex4))
                    idx = idx + 4
                Case Else
                    res = res & esc
            End Select
            idx = idx + 1
        Else
            res = res & ch
            idx = idx + 1
        End If
    Loop
    Err.Raise vbObjectError + 111, "ParseJsonString", "Unterminated string"
End Function

Private Function ParseJsonNumber(ByRef s As String, ByRef idx As Long) As String
    Dim startIdx As Long
    Dim ch As String
    startIdx = idx
    Do While idx <= Len(s)
        ch = Mid$(s, idx, 1)
        If InStr("0123456789+-.eE", ch) > 0 Then
            idx = idx + 1
        Else
            Exit Do
        End If
    Loop
    ParseJsonNumber = Mid$(s, startIdx, idx - startIdx)
End Function

Private Sub AssignVariant(ByRef dst As Variant, ByVal src As Variant)
    If IsObject(src) Then
        Set dst = src
    Else
        dst = src
    End If
End Sub

' -----------------------------------------------------------------------------
' 7. HELPERS
' -----------------------------------------------------------------------------
Private Function GetTargetWorkbook() As Workbook
    If UCase$(ThisWorkbook.Name) <> "PERSONAL.XLSB" And ThisWorkbook.Worksheets.Count > 0 Then
        Set GetTargetWorkbook = ThisWorkbook
    ElseIf Not ActiveWorkbook Is Nothing Then
        Set GetTargetWorkbook = ActiveWorkbook
    Else
        Set GetTargetWorkbook = Workbooks.Add
    End If
End Function

Private Function GetOrCreateSheet(ByVal sheetName As String) As Worksheet
    Dim wb As Workbook
    Dim ws As Worksheet
    Set wb = GetTargetWorkbook()
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function

Private Function GetIntakeSheet(ByVal autoSetup As Boolean) As Worksheet
    Dim wb As Workbook
    Dim ws As Worksheet
    Set wb = GetTargetWorkbook()
    On Error Resume Next
    Set ws = wb.Worksheets(SHEET_INTAKE)
    On Error GoTo 0
    If ws Is Nothing And autoSetup Then
        SetupIntakeSheet
        Set wb = GetTargetWorkbook()
        On Error Resume Next
        Set ws = wb.Worksheets(SHEET_INTAKE)
        On Error GoTo 0
    End If
    Set GetIntakeSheet = ws
End Function

Private Function B64Val(ByRef lut() As Long, ByVal ch As String) As Long
    Dim c As Long
    If Len(ch) = 0 Then
        B64Val = -1
        Exit Function
    End If
    c = AscW(ch)
    If c < 0 Or c > 255 Then
        B64Val = -1
    Else
        B64Val = lut(c)
    End If
End Function

Private Function IsJsonObj(ByVal o As Object) As Boolean
    Dim col As Collection
    If o Is Nothing Then Exit Function
    If TypeName(o) <> "Collection" Then Exit Function
    Set col = o
    If col.Count >= 1 Then
        If Not IsObject(col(1)) And Not IsArray(col(1)) Then
            IsJsonObj = (CStr(col(1)) = "__OBJ__")
        End If
    End If
End Function

Private Function ObjLookup(ByVal d As Object, ByVal key As String, ByRef outVal As Variant) As Boolean
    Dim col As Collection
    Dim i As Long
    Dim pair As Variant
    If Not IsJsonObj(d) Then Exit Function
    Set col = d
    For i = 2 To col.Count
        pair = col(i)
        If CStr(pair(0)) = key Then
            AssignVariant outVal, pair(1)
            ObjLookup = True
            Exit Function
        End If
    Next i
End Function

Private Function DictVal(ByVal d As Object, ByVal key As String) As Variant
    Dim v As Variant
    If ObjLookup(d, key, v) Then
        If Not IsObject(v) Then DictVal = v
    End If
End Function

Private Function DictObj(ByVal d As Object, ByVal key As String) As Object
    Dim v As Variant
    If ObjLookup(d, key, v) Then
        If IsObject(v) Then
            If IsJsonObj(v) Then Set DictObj = v
        End If
    End If
End Function

Private Function DictCol(ByVal d As Object, ByVal key As String) As Collection
    Dim v As Variant
    If ObjLookup(d, key, v) Then
        If IsObject(v) Then
            If TypeName(v) = "Collection" And Not IsJsonObj(v) Then Set DictCol = v
        End If
    End If
End Function

Private Function JoinCollection(ByVal col As Collection, ByVal sep As String) As String
    Dim i As Long
    Dim out As String
    If col Is Nothing Then Exit Function
    For i = 1 To col.Count
        If i > 1 Then out = out & sep
        out = out & CStr(col(i))
    Next i
    JoinCollection = out
End Function
