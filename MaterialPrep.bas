Attribute VB_Name = "MaterialPrep"
'=====================================================================
' Material Management - Module 1: Data Preparation (demo)
'
' Reads 3-8 input files that come in different layouts (Excel or CSV),
' maps every file to one standard layout using the Profiles sheet,
' applies the filters on the Control sheet, checks data quality and
' writes ONE master data file (Master, Quality, Errors, Stats sheets).
'
' Public macros (buttons on the Control sheet):
'   Setup, LoadSampleFiles, AddFiles, ClearFiles, RunPreparation,
'   OpenLastMaster
'=====================================================================
Option Explicit

' ---- Control sheet layout -------------------------------------------
Private Const CTRL_SHEET As String = "Control"
Private Const FIRST_FILE_ROW As Long = 9
Private Const MAX_FILES As Long = 10
Private Const COL_INCLUDE As Long = 2
Private Const COL_PROFILE As Long = 3
Private Const COL_PATH As Long = 4
Private Const COL_ROWS As Long = 5
Private Const COL_RESULT As Long = 6
Private Const CELL_DATE_FROM As String = "D22"
Private Const CELL_DATE_TO As String = "D23"
Private Const CELL_LOCATIONS As String = "D24"
Private Const CELL_CODE_PREFIX As String = "D25"
Private Const CELL_EXCLUDE_ZERO As String = "D26"
Private Const CELL_INCLUDE_INCOMPLETE As String = "D27"
Private Const CELL_DUP_KEY As String = "D28"
Private Const CELL_OUTPUT_FOLDER As String = "D29"
Private Const CELL_LAST_TIME As String = "D32"
Private Const CELL_LAST_MASTER As String = "D33"
Private Const CELL_LAST_SUMMARY As String = "D34"

Private Const HEADER_SCAN_ROWS As Long = 30

' ---- Standard fields ------------------------------------------------
Private Const F_CODE As Long = 1
Private Const F_DESC As Long = 2
Private Const F_UNIT As Long = 3
Private Const F_QTY As Long = 4
Private Const F_PRICE As Long = 5
Private Const F_LOC As Long = 6
Private Const F_DATE As Long = 7
Private Const F_DOC As Long = 8
Private Const N_FIELDS As Long = 8

' ---- Per-file statistics --------------------------------------------
Private Const S_READ As Long = 1
Private Const S_SKIPPED As Long = 2
Private Const S_COMPLETE As Long = 3
Private Const S_INCOMPLETE As Long = 4
Private Const S_FILTERED As Long = 5
Private Const S_DUP As Long = 6
Private Const S_WARN As Long = 7
Private Const S_WRITTEN As Long = 8
Private Const N_STATS As Long = 8

Private Const N_MASTER_COLS As Long = 14
Private Const N_ERROR_COLS As Long = 7

' When True, no message boxes are shown (used for automated tests).
Public QuietMode As Boolean
Public LastMessage As String

' ---- Configuration (loaded from Profiles / Units sheets) -----------
Private fRequired(1 To N_FIELDS) As Boolean
Private nProfiles As Long
Private pName() As String
Private pSheet() As String
Private pDelim() As String
Private pDateOrder() As String
Private pDecSep() As String
Private pSkip() As String
Private pMap() As String
Private unitMap As Collection

' ---- Filters --------------------------------------------------------
Private fltHasFrom As Boolean
Private fltHasTo As Boolean
Private fltFrom As Date
Private fltTo As Date
Private fltLocations As Variant
Private fltPrefixes As Variant
Private fltExcludeZero As Boolean
Private fltIncludeIncomplete As Boolean
Private dupFields() As Long
Private nDupFields As Long

' ---- Run state ------------------------------------------------------
Private masterRows As Collection
Private errorRows As Collection
Private dupKeys As Collection
Private catIndex As Collection
Private catName() As String
Private catSev() As String
Private catCount() As Long
Private nCat As Long
Private nRunFiles As Long
Private runFile(1 To MAX_FILES) As String
Private runProfile(1 To MAX_FILES) As String
Private runMsg(1 To MAX_FILES) As String
Private runCtrlRow(1 To MAX_FILES) As Long
Private runStats(1 To MAX_FILES, 1 To N_STATS) As Long


'=====================================================================
'  PUBLIC MACROS
'=====================================================================

Public Sub Setup()
    Dim ws As Worksheet, x As Double, y As Double
    Set ws = ThisWorkbook.Worksheets(CTRL_SHEET)
    On Error Resume Next
    ws.Buttons.Delete
    On Error GoTo 0
    x = ws.Range("A4").Left + 2
    y = ws.Range("A4").Top + 2
    x = x + AddButton(ws, x, y, 120, "Load sample files", "LoadSampleFiles")
    x = x + AddButton(ws, x, y, 100, "Add files...", "AddFiles")
    x = x + AddButton(ws, x, y, 80, "Clear list", "ClearFiles")
    x = x + AddButton(ws, x, y, 150, "Run data preparation", "RunPreparation")
    x = x + AddButton(ws, x, y, 140, "Open last master file", "OpenLastMaster")
    ws.Range("A6").Value = ""
    Notify "Buttons created." & vbLf & vbLf & _
           "Save this workbook as 'Excel Macro-Enabled Workbook (*.xlsm)'.", vbInformation
End Sub

Public Sub LoadSampleFiles()
    Dim folder As String, f As String, files As Collection
    folder = WorkbookFolder() & Sep() & "sample_inputs" & Sep()
    If WorkbookFolder() = "" Or Dir(folder & "*.*") = "" Then
        Notify "Folder 'sample_inputs' was not found next to this workbook.", vbExclamation
        Exit Sub
    End If
    Set files = New Collection
    f = Dir(folder & "*.*")
    Do While f <> ""
        If IsSupportedFile(f) Then files.Add folder & f
        f = Dir()
    Loop
    SortCollection files
    ClearFiles
    AddPaths files
End Sub

Public Sub AddFiles()
    Dim sel As Variant, i As Long, files As Collection
    sel = Application.GetOpenFilename( _
        "Excel and CSV files (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", , _
        "Select the input files", , True)
    If Not IsArray(sel) Then Exit Sub
    Set files = New Collection
    For i = LBound(sel) To UBound(sel)
        files.Add CStr(sel(i))
    Next i
    AddPaths files
End Sub

Public Sub ClearFiles()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(CTRL_SHEET)
    ws.Range(ws.Cells(FIRST_FILE_ROW, COL_INCLUDE), _
             ws.Cells(FIRST_FILE_ROW + MAX_FILES - 1, COL_RESULT)).ClearContents
End Sub

Public Sub OpenLastMaster()
    Dim p As String
    p = SafeText(ThisWorkbook.Worksheets(CTRL_SHEET).Range(CELL_LAST_MASTER).Value)
    If p = "" Or Dir(p) = "" Then
        Notify "No master file yet. Run the data preparation first.", vbInformation
        Exit Sub
    End If
    Workbooks.Open p
End Sub

Public Sub RunPreparation()
    Dim ws As Worksheet, i As Long, r As Long, p As Long
    Dim filePath As String, prof As String, t0 As Double
    Dim outPath As String, summary As String, secs As Double

    Set ws = ThisWorkbook.Worksheets(CTRL_SHEET)
    If ThisWorkbook.Path = "" And SafeText(ws.Range(CELL_OUTPUT_FOLDER).Value) = "" Then
        Notify "Save this workbook first (as .xlsm), or type an output folder.", vbExclamation
        Exit Sub
    End If
    If Not LoadConfig() Then Exit Sub
    If Not ReadFilters(ws) Then Exit Sub
    InitRun

    For i = 1 To MAX_FILES
        r = FIRST_FILE_ROW + i - 1
        filePath = SafeText(ws.Cells(r, COL_PATH).Value)
        If filePath <> "" And LCase$(SafeText(ws.Cells(r, COL_INCLUDE).Value)) <> "no" Then
            nRunFiles = nRunFiles + 1
            runFile(nRunFiles) = filePath
            runCtrlRow(nRunFiles) = r
        End If
    Next i
    If nRunFiles = 0 Then
        Notify "Add at least one input file first (Load sample files or Add files...).", vbExclamation
        Exit Sub
    End If

    SpeedUp True
    On Error GoTo Failed
    t0 = Timer

    For i = 1 To nRunFiles
        filePath = runFile(i)
        r = runCtrlRow(i)
        SetStatus "Reading file " & i & " of " & nRunFiles & ": " & FileNameOf(filePath)
        If Dir(filePath) = "" Then
            runMsg(i) = "File not found"
        Else
            prof = SafeText(ws.Cells(r, COL_PROFILE).Value)
            p = ProfileIndex(prof)
            If p = 0 Then
                p = DetectProfile(filePath)
                If p > 0 Then ws.Cells(r, COL_PROFILE).Value = pName(p)
            End If
            If p = 0 Then
                runMsg(i) = "No matching profile - choose one or add a column to the Profiles sheet"
            Else
                runProfile(i) = pName(p)
                ProcessFile i, filePath, p
            End If
        End If
    Next i

    SetStatus "Writing master file..."
    outPath = WriteMasterFile()
    WriteQuality ThisWorkbook.Worksheets("Quality")
    WriteErrors ThisWorkbook.Worksheets("Errors")

    ' results on the Control sheet
    For i = 1 To nRunFiles
        r = runCtrlRow(i)
        If runMsg(i) = "" Then
            ws.Cells(r, COL_ROWS).Value = runStats(i, S_READ)
            ws.Cells(r, COL_RESULT).Value = runStats(i, S_WRITTEN) & " to master, " & _
                runStats(i, S_INCOMPLETE) & " incomplete, " & runStats(i, S_DUP) & " duplicate, " & _
                runStats(i, S_FILTERED) & " filtered out"
        Else
            ws.Cells(r, COL_ROWS).Value = ""
            ws.Cells(r, COL_RESULT).Value = runMsg(i)
        End If
    Next i
    secs = Timer - t0
    If secs < 0 Then secs = secs + 86400
    summary = TotalStat(S_READ) & " rows read from " & nRunFiles & " files: " & _
              TotalStat(S_WRITTEN) & " to master, " & TotalStat(S_INCOMPLETE) & " incomplete, " & _
              TotalStat(S_DUP) & " duplicate, " & TotalStat(S_FILTERED) & " filtered out (" & _
              Format(secs, "0.0") & " s)"
    ws.Range(CELL_LAST_TIME).Value = Now
    ws.Range(CELL_LAST_TIME).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    ws.Range(CELL_LAST_MASTER).Value = outPath
    ws.Range(CELL_LAST_SUMMARY).Value = summary

    SpeedUp False
    SetStatus ""
    ThisWorkbook.Worksheets("Quality").Activate
    Notify "Data preparation finished." & vbLf & vbLf & summary & vbLf & vbLf & _
           "Master file:" & vbLf & outPath, vbInformation
    Exit Sub

Failed:
    SpeedUp False
    SetStatus ""
    Notify "The run stopped with an error:" & vbLf & Err.Description, vbCritical
End Sub


'=====================================================================
'  FILE LIST
'=====================================================================

Private Sub AddPaths(files As Collection)
    Dim ws As Worksheet, entry As Variant, r As Long, p As Long, freeRow As Long
    Dim added As Long, skipped As Long
    Set ws = ThisWorkbook.Worksheets(CTRL_SHEET)
    If Not LoadConfig() Then Exit Sub
    SpeedUp True
    For Each entry In files
        If FileRowOf(ws, CStr(entry)) > 0 Then
            skipped = skipped + 1
        Else
            freeRow = 0
            For r = FIRST_FILE_ROW To FIRST_FILE_ROW + MAX_FILES - 1
                If SafeText(ws.Cells(r, COL_PATH).Value) = "" Then freeRow = r: Exit For
            Next r
            If freeRow = 0 Then
                SpeedUp False
                Notify "The list is full (" & MAX_FILES & " files).", vbExclamation
                Exit Sub
            End If
            SetStatus "Detecting profile: " & FileNameOf(CStr(entry))
            p = DetectProfile(CStr(entry))
            ws.Cells(freeRow, COL_INCLUDE).Value = "Yes"
            ws.Cells(freeRow, COL_PATH).Value = CStr(entry)
            ws.Cells(freeRow, COL_ROWS).Value = ""
            If p > 0 Then
                ws.Cells(freeRow, COL_PROFILE).Value = pName(p)
                ws.Cells(freeRow, COL_RESULT).Value = "Profile detected from the headers"
            Else
                ws.Cells(freeRow, COL_PROFILE).Value = ""
                ws.Cells(freeRow, COL_RESULT).Value = "Profile not detected - choose one"
            End If
            added = added + 1
        End If
    Next entry
    SpeedUp False
    SetStatus ""
    If skipped > 0 Then Notify skipped & " file(s) were already in the list.", vbInformation
End Sub

Private Function FileRowOf(ws As Worksheet, ByVal filePath As String) As Long
    Dim r As Long
    For r = FIRST_FILE_ROW To FIRST_FILE_ROW + MAX_FILES - 1
        If LCase$(SafeText(ws.Cells(r, COL_PATH).Value)) = LCase$(filePath) Then FileRowOf = r: Exit Function
    Next r
End Function

Private Function IsSupportedFile(ByVal f As String) As Boolean
    Dim ext As String
    If Left$(f, 2) = "~$" Then Exit Function
    ext = LCase$(Mid$(f, InStrRev(f, ".") + 1))
    IsSupportedFile = (ext = "xlsx" Or ext = "xlsm" Or ext = "xls" Or ext = "csv")
End Function

Private Function IsCsvFile(ByVal f As String) As Boolean
    Dim ext As String
    ext = LCase$(Mid$(f, InStrRev(f, ".") + 1))
    IsCsvFile = (ext = "csv" Or ext = "txt")
End Function


'=====================================================================
'  CONFIGURATION
'=====================================================================

Private Function LoadConfig() As Boolean
    Dim ws As Worksheet, hdrRow As Long, lastRow As Long, r As Long, c As Long
    Dim p As Long, f As Long, label As String, v As String
    Dim found(1 To N_FIELDS) As Boolean, missing As String

    Set ws = ThisWorkbook.Worksheets("Profiles")
    lastRow = LastUsedRow(ws)
    For r = 1 To lastRow
        If LCase$(SafeText(ws.Cells(r, 1).Value)) = "setting" Then hdrRow = r: Exit For
    Next r
    If hdrRow = 0 Then
        Notify "Profiles sheet: the header row starting with 'Setting' was not found.", vbExclamation
        Exit Function
    End If

    nProfiles = 0
    c = 4
    Do While SafeText(ws.Cells(hdrRow, c).Value) <> ""
        nProfiles = nProfiles + 1
        c = c + 1
    Loop
    If nProfiles = 0 Then
        Notify "Profiles sheet: no profile columns found (from column D).", vbExclamation
        Exit Function
    End If

    ReDim pName(1 To nProfiles)
    ReDim pSheet(1 To nProfiles)
    ReDim pDelim(1 To nProfiles)
    ReDim pDateOrder(1 To nProfiles)
    ReDim pDecSep(1 To nProfiles)
    ReDim pSkip(1 To nProfiles)
    ReDim pMap(1 To nProfiles, 1 To N_FIELDS)
    For p = 1 To nProfiles
        pName(p) = SafeText(ws.Cells(hdrRow, 3 + p).Value)
        pSheet(p) = ""
        pDelim(p) = ","
        pDateOrder(p) = "DMY"
        pDecSep(p) = "."
        pSkip(p) = ""
    Next p

    For r = hdrRow + 1 To lastRow
        label = LCase$(SafeText(ws.Cells(r, 1).Value))
        f = FieldIndex(label)
        If f > 0 Then
            found(f) = True
            fRequired(f) = (LCase$(SafeText(ws.Cells(r, 2).Value)) = "yes")
        End If
        For p = 1 To nProfiles
            v = SafeText(ws.Cells(r, 3 + p).Value)
            Select Case label
                Case "sheet name"
                    pSheet(p) = v
                Case "csv delimiter"
                    If LCase$(v) = "tab" Then
                        pDelim(p) = vbTab
                    ElseIf v <> "" Then
                        pDelim(p) = Left$(v, 1)
                    End If
                Case "date order"
                    If v <> "" Then pDateOrder(p) = UCase$(v)
                Case "decimal separator"
                    If v <> "" Then pDecSep(p) = Left$(v, 1)
                Case "skip rows containing"
                    pSkip(p) = v
                Case Else
                    If f > 0 Then pMap(p, f) = v
            End Select
        Next p
    Next r

    For f = 1 To N_FIELDS
        If Not found(f) Then missing = missing & " " & FieldName(f)
    Next f
    If missing <> "" Then
        Notify "Profiles sheet: these standard fields are missing:" & missing, vbExclamation
        Exit Function
    End If

    LoadUnits
    LoadConfig = True
End Function

Private Sub LoadUnits()
    Dim ws As Worksheet, r As Long, lastRow As Long, src As String, std As String
    Set unitMap = New Collection
    Set ws = ThisWorkbook.Worksheets("Units")
    lastRow = LastUsedRow(ws)
    For r = 1 To lastRow
        src = LCase$(SafeText(ws.Cells(r, 1).Value))
        std = SafeText(ws.Cells(r, 2).Value)
        If src <> "" And std <> "" And src <> "source unit" Then
            AddKey unitMap, "u:" & src, std
            AddKey unitMap, "u:" & LCase$(std), std
        End If
    Next r
End Sub

Private Function ReadFilters(ws As Worksheet) As Boolean
    Dim ok As Boolean, v As Variant, s As String, parts As Variant, i As Long, f As Long

    v = ws.Range(CELL_DATE_FROM).Value
    fltHasFrom = (SafeText(v) <> "")
    If fltHasFrom Then
        fltFrom = ParseDate(v, "DMY", ok)
        If Not ok Then Notify "'Date from' is not a valid date.", vbExclamation: Exit Function
    End If
    v = ws.Range(CELL_DATE_TO).Value
    fltHasTo = (SafeText(v) <> "")
    If fltHasTo Then
        fltTo = ParseDate(v, "DMY", ok)
        If Not ok Then Notify "'Date to' is not a valid date.", vbExclamation: Exit Function
    End If

    fltLocations = SplitList(SafeText(ws.Range(CELL_LOCATIONS).Value))
    fltPrefixes = SplitList(SafeText(ws.Range(CELL_CODE_PREFIX).Value))
    fltExcludeZero = (LCase$(SafeText(ws.Range(CELL_EXCLUDE_ZERO).Value)) = "yes")
    fltIncludeIncomplete = (LCase$(SafeText(ws.Range(CELL_INCLUDE_INCOMPLETE).Value)) = "yes")

    s = SafeText(ws.Range(CELL_DUP_KEY).Value)
    If s = "" Then s = "MaterialCode,DocumentNo,MovementDate,Quantity"
    parts = Split(s, ",")
    nDupFields = 0
    ReDim dupFields(1 To UBound(parts) - LBound(parts) + 1)
    For i = LBound(parts) To UBound(parts)
        f = FieldIndex(Trim$(CStr(parts(i))))
        If f = 0 Then
            Notify "Duplicate key fields: '" & Trim$(CStr(parts(i))) & "' is not a standard field.", vbExclamation
            Exit Function
        End If
        nDupFields = nDupFields + 1
        dupFields(nDupFields) = f
    Next i
    ReadFilters = True
End Function

Private Function FilterText() As String
    Dim s As String
    If fltHasFrom Then s = s & "from " & IsoDate(fltFrom) & " "
    If fltHasTo Then s = s & "to " & IsoDate(fltTo) & " "
    If IsArray(fltLocations) Then s = s & "| locations: " & Join(fltLocations, ", ") & " "
    If IsArray(fltPrefixes) Then s = s & "| code starts with: " & Join(fltPrefixes, ", ") & " "
    If fltExcludeZero Then s = s & "| zero quantities excluded "
    If fltIncludeIncomplete Then s = s & "| incomplete records included "
    If s = "" Then s = "none"
    FilterText = Trim$(s)
End Function


'=====================================================================
'  READING SOURCE FILES
'=====================================================================

' Returns the profile whose required headers are all found and that
' matches the most mapped headers. 0 = no profile fits.
Private Function DetectProfile(ByVal filePath As String) As Long
    Dim p As Long, data As Variant, hdr As Long, matched As Long, missing As String
    Dim best As Long, bestScore As Long, wb As Workbook, ws As Worksheet, csv As Boolean

    csv = IsCsvFile(filePath)
    If Not csv Then
        On Error Resume Next
        Set wb = Workbooks.Open(Filename:=filePath, UpdateLinks:=0, ReadOnly:=True)
        On Error GoTo 0
        If wb Is Nothing Then Exit Function
    End If
    For p = 1 To nProfiles
        data = Empty
        If csv Then
            data = ReadCsv(filePath, pDelim(p))
        Else
            Set ws = Nothing
            If pSheet(p) = "" Then
                Set ws = wb.Worksheets(1)
            Else
                On Error Resume Next
                Set ws = wb.Worksheets(pSheet(p))
                On Error GoTo 0
            End If
            If Not ws Is Nothing Then data = SheetToArray(ws)
        End If
        If IsArray(data) Then
            hdr = FindHeader(data, p, matched, missing)
            If hdr > 0 And matched > bestScore Then
                best = p
                bestScore = matched
            End If
        End If
    Next p
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    DetectProfile = best
End Function

Private Function ReadSource(ByVal filePath As String, ByVal p As Long, ByRef data As Variant, _
                            ByRef errMsg As String) As Boolean
    Dim wb As Workbook, ws As Worksheet
    If IsCsvFile(filePath) Then
        data = ReadCsv(filePath, pDelim(p))
        If IsArray(data) Then ReadSource = True Else errMsg = "File is empty or could not be read"
        Exit Function
    End If
    On Error Resume Next
    Set wb = Workbooks.Open(Filename:=filePath, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo 0
    If wb Is Nothing Then
        errMsg = "File could not be opened"
        Exit Function
    End If
    If pSheet(p) = "" Then
        Set ws = wb.Worksheets(1)
    Else
        On Error Resume Next
        Set ws = wb.Worksheets(pSheet(p))
        On Error GoTo 0
    End If
    If ws Is Nothing Then
        errMsg = "Sheet '" & pSheet(p) & "' not found"
    Else
        data = SheetToArray(ws)
        ReadSource = IsArray(data)
        If Not ReadSource Then errMsg = "Sheet is empty"
    End If
    wb.Close SaveChanges:=False
End Function

' Values of the used range, always starting at A1, as a 1-based 2D array.
Private Function SheetToArray(ws As Worksheet) As Variant
    Dim ur As Range, lastR As Long, lastC As Long, v As Variant
    Dim one(1 To 1, 1 To 1) As Variant
    Set ur = ws.UsedRange
    lastR = ur.Row + ur.Rows.Count - 1
    lastC = ur.Column + ur.Columns.Count - 1
    v = ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)).Value
    If Not IsArray(v) Then
        one(1, 1) = v
        v = one
    End If
    SheetToArray = v
End Function

Private Function ReadCsv(ByVal filePath As String, ByVal delim As String) As Variant
    Dim txt As String, lines() As String, i As Long, n As Long, r As Long, c As Long
    Dim lineList As Collection, fields As Variant, maxC As Long, out() As Variant, entry As Variant

    txt = ReadTextFile(filePath)
    If Len(txt) = 0 Then Exit Function
    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    lines = Split(txt, vbLf)
    n = UBound(lines)
    Do While n >= 0
        If Len(Trim$(lines(n))) > 0 Then Exit Do
        n = n - 1
    Loop
    If n < 0 Then Exit Function

    Set lineList = New Collection
    For i = 0 To n
        fields = SplitCsvLine(lines(i), delim)
        lineList.Add fields
        If UBound(fields) + 1 > maxC Then maxC = UBound(fields) + 1
    Next i
    ReDim out(1 To n + 1, 1 To maxC)
    r = 0
    For Each entry In lineList
        r = r + 1
        For c = 0 To UBound(entry)
            out(r, c + 1) = entry(c)
        Next c
    Next entry
    ReadCsv = out
End Function

' Reads a text file as UTF-8 (with or without BOM). Bytes that are not
' valid UTF-8 are kept as single characters, so ANSI files still load.
' No external libraries, so it also works in Excel for Mac.
Private Function ReadTextFile(ByVal filePath As String) As String
    Dim f As Integer, n As Long, bytes() As Byte
    f = FreeFile
    Open filePath For Binary Access Read As #f
    n = LOF(f)
    If n > 0 Then
        ReDim bytes(0 To n - 1)
        Get #f, , bytes
    End If
    Close #f
    If n > 0 Then ReadTextFile = Utf8ToString(bytes, n)
End Function

Private Function Utf8ToString(b() As Byte, ByVal n As Long) As String
    Dim i As Long, pos As Long, c As Long, cp As Long, buf As String, ok As Boolean
    buf = String$(n, " ")
    If n >= 3 Then
        If b(0) = 239 And b(1) = 187 And b(2) = 191 Then i = 3
    End If
    Do While i < n
        c = b(i)
        ok = False
        If c < 128 Then
            cp = c
            i = i + 1
            ok = True
        ElseIf c >= 192 And c < 224 And i + 1 < n Then
            If (b(i + 1) And 192) = 128 Then
                cp = (c And 31) * 64 + (b(i + 1) And 63)
                i = i + 2
                ok = True
            End If
        ElseIf c >= 224 And c < 240 And i + 2 < n Then
            If (b(i + 1) And 192) = 128 And (b(i + 2) And 192) = 128 Then
                cp = (c And 15) * 4096 + (b(i + 1) And 63) * 64 + (b(i + 2) And 63)
                i = i + 3
                ok = True
            End If
        ElseIf c >= 240 And c < 248 And i + 3 < n Then
            cp = 65533
            i = i + 4
            ok = True
        End If
        If Not ok Then
            cp = c
            i = i + 1
        End If
        pos = pos + 1
        Mid$(buf, pos, 1) = ChrW(cp)
    Loop
    Utf8ToString = Left$(buf, pos)
End Function

Private Function SplitCsvLine(ByVal s As String, ByVal delim As String) As Variant
    Dim res() As String, n As Long, i As Long, ch As String, cur As String, inQ As Boolean
    If InStr(s, """") = 0 Then
        SplitCsvLine = Split(s, delim)
        Exit Function
    End If
    ReDim res(0 To 0)
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(s, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        ElseIf ch = """" Then
            inQ = True
        ElseIf ch = delim Then
            res(n) = cur
            cur = ""
            n = n + 1
            ReDim Preserve res(0 To n)
        Else
            cur = cur & ch
        End If
        i = i + 1
    Loop
    res(n) = cur
    SplitCsvLine = res
End Function

' Finds the header row: all required mapped headers present, most mapped
' headers matched. Returns 0 if none; 'missing' lists what was not found.
Private Function FindHeader(data As Variant, ByVal p As Long, ByRef matched As Long, _
                            ByRef missing As String) As Long
    Dim r As Long, f As Long, lastScan As Long, cnt As Long, reqOk As Boolean
    Dim best As Long, bestCnt As Long, miss As String, closeCnt As Long

    matched = 0
    missing = ""
    For f = 1 To N_FIELDS
        If fRequired(f) And pMap(p, f) = "" Then
            missing = "no column set for required field " & FieldName(f)
            Exit Function
        End If
    Next f
    lastScan = UBound(data, 1)
    If lastScan > HEADER_SCAN_ROWS Then lastScan = HEADER_SCAN_ROWS
    closeCnt = -1
    For r = 1 To lastScan
        cnt = 0
        reqOk = True
        miss = ""
        For f = 1 To N_FIELDS
            If pMap(p, f) <> "" Then
                If FindCol(data, r, pMap(p, f)) > 0 Then
                    cnt = cnt + 1
                ElseIf fRequired(f) Then
                    reqOk = False
                    miss = miss & "'" & pMap(p, f) & "' "
                End If
            End If
        Next f
        If reqOk And cnt > bestCnt Then
            best = r
            bestCnt = cnt
        End If
        If cnt > closeCnt Then
            closeCnt = cnt
            missing = Trim$(miss)
        End If
    Next r
    If best > 0 Then missing = ""
    matched = bestCnt
    FindHeader = best
End Function

Private Function FindCol(data As Variant, ByVal r As Long, ByVal header As String) As Long
    Dim c As Long, h As String
    h = NormHeader(header)
    For c = 1 To UBound(data, 2)
        If NormHeader(SafeText(data(r, c))) = h Then FindCol = c: Exit Function
    Next c
End Function

Private Function NormHeader(ByVal s As String) As String
    s = LCase$(Trim$(s))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormHeader = s
End Function


'=====================================================================
'  PROCESSING
'=====================================================================

Private Sub InitRun()
    Dim i As Long, s As Long
    Set masterRows = New Collection
    Set errorRows = New Collection
    Set dupKeys = New Collection
    Set catIndex = New Collection
    nCat = 0
    ReDim catName(1 To 1)
    ReDim catSev(1 To 1)
    ReDim catCount(1 To 1)
    nRunFiles = 0
    For i = 1 To MAX_FILES
        runFile(i) = ""
        runProfile(i) = ""
        runMsg(i) = ""
        runCtrlRow(i) = 0
        For s = 1 To N_STATS
            runStats(i, s) = 0
        Next s
    Next i
End Sub

Private Sub ProcessFile(ByVal fi As Long, ByVal filePath As String, ByVal p As Long)
    Dim data As Variant, errMsg As String, hdr As Long, matched As Long, missing As String
    Dim col(1 To N_FIELDS) As Long, vals(1 To N_FIELDS) As Variant
    Dim pf() As String, pv() As String, pt() As String, ps() As String, np As Long
    Dim r As Long, c As Long, f As Long, raw As Variant, txt As String, ok As Boolean
    Dim num As Double, dt As Date, hasErr As Boolean, nWarn As Long, isBlank As Boolean
    Dim fname As String, skipList As Variant, k As Long, key As String, firstHit As Variant
    Dim notes As String, status As String

    ReDim pf(1 To N_FIELDS * 2)
    ReDim pv(1 To N_FIELDS * 2)
    ReDim pt(1 To N_FIELDS * 2)
    ReDim ps(1 To N_FIELDS * 2)

    fname = FileNameOf(filePath)
    If Not ReadSource(filePath, p, data, errMsg) Then
        runMsg(fi) = errMsg
        Exit Sub
    End If
    hdr = FindHeader(data, p, matched, missing)
    If hdr = 0 Then
        runMsg(fi) = "Header row not found (profile " & pName(p) & "). Missing: " & missing
        Exit Sub
    End If
    For f = 1 To N_FIELDS
        col(f) = 0
        If pMap(p, f) <> "" Then col(f) = FindCol(data, hdr, pMap(p, f))
    Next f
    skipList = SplitList(pSkip(p))

    For r = hdr + 1 To UBound(data, 1)
        ' --- blank row? (all mapped cells empty)
        isBlank = True
        For f = 1 To N_FIELDS
            If col(f) > 0 Then
                If SafeText(data(r, col(f))) <> "" Then isBlank = False: Exit For
            End If
        Next f
        If isBlank Then
            ' a row that only has text in unmapped columns can still be a TOTAL row
            If IsArray(skipList) Then
                If RowContainsAny(data, r, skipList) Then runStats(fi, S_SKIPPED) = runStats(fi, S_SKIPPED) + 1
            End If
            GoTo NextRow
        End If
        If IsArray(skipList) Then
            If RowContainsAny(data, r, skipList) Then
                runStats(fi, S_SKIPPED) = runStats(fi, S_SKIPPED) + 1
                GoTo NextRow
            End If
        End If
        runStats(fi, S_READ) = runStats(fi, S_READ) + 1

        ' --- parse and validate every mapped field
        np = 0
        hasErr = False
        nWarn = 0
        For f = 1 To N_FIELDS
            vals(f) = Empty
            If col(f) > 0 Then
                raw = data(r, col(f))
                txt = SafeText(raw)
                If txt = "" Then
                    If fRequired(f) Then AddProblem pf, pv, pt, ps, np, f, "", "Missing value", "Error"
                Else
                    Select Case f
                        Case F_QTY, F_PRICE
                            num = ParseNumber(raw, pDecSep(p), ok)
                            If ok Then
                                vals(f) = num
                                If f = F_QTY And num < 0 Then _
                                    AddProblem pf, pv, pt, ps, np, f, txt, "Negative quantity", "Warning"
                            ElseIf fRequired(f) Then
                                vals(f) = txt
                                AddProblem pf, pv, pt, ps, np, f, txt, "Not a number", "Error"
                            Else
                                AddProblem pf, pv, pt, ps, np, f, txt, "Not a number (left empty)", "Warning"
                            End If
                        Case F_DATE
                            dt = ParseDate(raw, pDateOrder(p), ok)
                            If ok Then
                                vals(f) = dt
                            ElseIf fRequired(f) Then
                                vals(f) = txt
                                AddProblem pf, pv, pt, ps, np, f, txt, "Invalid date", "Error"
                            Else
                                AddProblem pf, pv, pt, ps, np, f, txt, "Invalid date (left empty)", "Warning"
                            End If
                        Case F_UNIT
                            If TryGet(unitMap, "u:" & LCase$(txt), firstHit) Then
                                vals(f) = CStr(firstHit)
                            Else
                                vals(f) = txt
                                AddProblem pf, pv, pt, ps, np, f, txt, "Unknown unit", "Warning"
                            End If
                        Case Else
                            vals(f) = txt
                    End Select
                End If
            End If
        Next f
        For k = 1 To np
            If ps(k) = "Error" Then hasErr = True Else nWarn = nWarn + 1
        Next k

        ' --- incomplete records
        If hasErr Then
            runStats(fi, S_INCOMPLETE) = runStats(fi, S_INCOMPLETE) + 1
            LogProblems fname, r, vals, pf, pv, pt, ps, np
            If fltIncludeIncomplete Then
                AddMasterRow vals, "Incomplete", ProblemText(pf, pt, ps, np, ""), fname, r, pName(p)
                runStats(fi, S_WRITTEN) = runStats(fi, S_WRITTEN) + 1
            End If
            GoTo NextRow
        End If
        runStats(fi, S_COMPLETE) = runStats(fi, S_COMPLETE) + 1

        ' --- filters
        If Not PassesFilters(vals) Then
            runStats(fi, S_FILTERED) = runStats(fi, S_FILTERED) + 1
            GoTo NextRow
        End If

        ' --- duplicates (first occurrence wins)
        key = DupKey(vals)
        If TryGet(dupKeys, "k:" & key, firstHit) Then
            runStats(fi, S_DUP) = runStats(fi, S_DUP) + 1
            errorRows.Add Array(fname, r, "Duplicate", "(record)", "", "Duplicate of " & CStr(firstHit), _
                                SafeText(vals(F_CODE)))
            CountCategory "Duplicate record", "Duplicate"
            GoTo NextRow
        End If
        dupKeys.Add fname & " row " & r, "k:" & key

        ' --- write
        If nWarn > 0 Then
            runStats(fi, S_WARN) = runStats(fi, S_WARN) + 1
            LogProblems fname, r, vals, pf, pv, pt, ps, np
            status = "Warning"
            notes = ProblemText(pf, pt, ps, np, "Warning")
        Else
            status = "OK"
            notes = ""
        End If
        AddMasterRow vals, status, notes, fname, r, pName(p)
        runStats(fi, S_WRITTEN) = runStats(fi, S_WRITTEN) + 1
NextRow:
    Next r
End Sub

Private Sub AddProblem(pf() As String, pv() As String, pt() As String, ps() As String, _
                       ByRef np As Long, ByVal f As Long, ByVal itemValue As String, _
                       ByVal problem As String, ByVal severity As String)
    np = np + 1
    If np > UBound(pf) Then
        ReDim Preserve pf(1 To np)
        ReDim Preserve pv(1 To np)
        ReDim Preserve pt(1 To np)
        ReDim Preserve ps(1 To np)
    End If
    pf(np) = FieldName(f)
    pv(np) = itemValue
    pt(np) = problem
    ps(np) = severity
End Sub

Private Sub LogProblems(ByVal fname As String, ByVal r As Long, vals() As Variant, pf() As String, _
                        pv() As String, pt() As String, ps() As String, ByVal np As Long)
    Dim k As Long
    For k = 1 To np
        errorRows.Add Array(fname, r, ps(k), pf(k), pv(k), pt(k), SafeText(vals(F_CODE)))
        CountCategory pf(k) & ": " & pt(k), ps(k)
    Next k
End Sub

Private Function ProblemText(pf() As String, pt() As String, ps() As String, ByVal np As Long, _
                             ByVal onlySeverity As String) As String
    Dim k As Long, s As String
    For k = 1 To np
        If onlySeverity = "" Or ps(k) = onlySeverity Then
            If s <> "" Then s = s & "; "
            s = s & pf(k) & ": " & pt(k)
        End If
    Next k
    ProblemText = s
End Function

Private Function PassesFilters(vals() As Variant) As Boolean
    Dim i As Long, code As String, loc As String, hit As Boolean
    If fltHasFrom Or fltHasTo Then
        If VarType(vals(F_DATE)) <> vbDate Then Exit Function
        If fltHasFrom Then
            If vals(F_DATE) < fltFrom Then Exit Function
        End If
        If fltHasTo Then
            If vals(F_DATE) > fltTo Then Exit Function
        End If
    End If
    If fltExcludeZero Then
        If IsNumber(vals(F_QTY)) Then
            If vals(F_QTY) = 0 Then Exit Function
        End If
    End If
    If IsArray(fltLocations) Then
        loc = LCase$(SafeText(vals(F_LOC)))
        hit = False
        For i = LBound(fltLocations) To UBound(fltLocations)
            If loc = LCase$(fltLocations(i)) Then hit = True: Exit For
        Next i
        If Not hit Then Exit Function
    End If
    If IsArray(fltPrefixes) Then
        code = LCase$(SafeText(vals(F_CODE)))
        hit = False
        For i = LBound(fltPrefixes) To UBound(fltPrefixes)
            If Left$(code, Len(fltPrefixes(i))) = LCase$(fltPrefixes(i)) Then hit = True: Exit For
        Next i
        If Not hit Then Exit Function
    End If
    PassesFilters = True
End Function

Private Function DupKey(vals() As Variant) As String
    Dim i As Long, s As String, v As Variant
    For i = 1 To nDupFields
        v = vals(dupFields(i))
        If VarType(v) = vbDate Then
            s = s & IsoDate(v)
        ElseIf IsNumber(v) Then
            s = s & Format(v, "0.######")
        Else
            s = s & UCase$(SafeText(v))
        End If
        s = s & "|"
    Next i
    DupKey = s
End Function

Private Sub AddMasterRow(vals() As Variant, ByVal status As String, ByVal notes As String, _
                         ByVal fname As String, ByVal r As Long, ByVal profile As String)
    Dim m(1 To N_MASTER_COLS) As Variant
    m(1) = vals(F_CODE)
    m(2) = vals(F_DESC)
    m(3) = vals(F_UNIT)
    m(4) = vals(F_QTY)
    m(5) = vals(F_PRICE)
    If IsNumber(vals(F_QTY)) And IsNumber(vals(F_PRICE)) Then m(6) = Round(vals(F_QTY) * vals(F_PRICE), 2)
    m(7) = vals(F_LOC)
    m(8) = vals(F_DATE)
    m(9) = vals(F_DOC)
    m(10) = status
    m(11) = notes
    m(12) = fname
    m(13) = r
    m(14) = profile
    masterRows.Add m
End Sub

Private Sub CountCategory(ByVal cat As String, ByVal sev As String)
    Dim idx As Variant
    If TryGet(catIndex, "c:" & sev & "|" & cat, idx) Then
        catCount(CLng(idx)) = catCount(CLng(idx)) + 1
    Else
        nCat = nCat + 1
        ReDim Preserve catName(1 To nCat)
        ReDim Preserve catSev(1 To nCat)
        ReDim Preserve catCount(1 To nCat)
        catName(nCat) = cat
        catSev(nCat) = sev
        catCount(nCat) = 1
        catIndex.Add nCat, "c:" & sev & "|" & cat
    End If
End Sub

Private Function TotalStat(ByVal s As Long) As Long
    Dim i As Long, t As Long
    For i = 1 To nRunFiles
        t = t + runStats(i, s)
    Next i
    TotalStat = t
End Function


'=====================================================================
'  OUTPUT
'=====================================================================

Private Function WriteMasterFile() As String
    Dim wb As Workbook, wsM As Worksheet, wsQ As Worksheet, wsE As Worksheet, wsS As Worksheet
    Dim folder As String, outPath As String

    folder = SafeText(ThisWorkbook.Worksheets(CTRL_SHEET).Range(CELL_OUTPUT_FOLDER).Value)
    If folder = "" Then folder = WorkbookFolder() & Sep() & "output"
    If Right$(folder, 1) = Sep() Then folder = Left$(folder, Len(folder) - 1)
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    If Dir(folder, vbDirectory) = "" Then Err.Raise vbObjectError + 1, , _
        "Output folder not found: " & folder & ". Type a local folder in 'Output folder'."
    outPath = folder & Sep() & "Master_Data_" & Stamp(Now, True) & ".xlsx"

    Set wb = Workbooks.Add
    Application.DisplayAlerts = False
    Do While wb.Worksheets.Count > 1
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    Application.DisplayAlerts = True
    Set wsM = wb.Worksheets(1)
    wsM.Name = "Master"
    WriteMaster wsM
    Set wsQ = wb.Worksheets.Add(After:=wsM)
    wsQ.Name = "Quality"
    WriteQuality wsQ
    Set wsE = wb.Worksheets.Add(After:=wsQ)
    wsE.Name = "Errors"
    WriteErrors wsE
    Set wsS = wb.Worksheets.Add(After:=wsE)
    wsS.Name = "Stats"
    WriteStatsLong wsS
    wsM.Activate

    Application.DisplayAlerts = False
    wb.SaveAs Filename:=outPath, FileFormat:=51
    Application.DisplayAlerts = True
    wb.Close SaveChanges:=False
    WriteMasterFile = outPath
End Function

Private Sub WriteMaster(ws As Worksheet)
    Dim n As Long, out() As Variant, r As Long, c As Long, entry As Variant, hdr As Variant
    hdr = Array("MaterialCode", "Description", "Unit", "Quantity", "UnitPrice", "Value", "Location", _
                "MovementDate", "DocumentNo", "Status", "Notes", "SourceFile", "SourceRow", "Profile")
    n = masterRows.Count
    ReDim out(1 To n + 1, 1 To N_MASTER_COLS)
    For c = 1 To N_MASTER_COLS
        out(1, c) = hdr(c - 1)
    Next c
    r = 1
    For Each entry In masterRows
        r = r + 1
        For c = 1 To N_MASTER_COLS
            out(r, c) = entry(c)
        Next c
    Next entry
    ' codes and document numbers stay text (keeps leading zeros)
    ws.Columns(1).NumberFormat = "@"
    ws.Columns(9).NumberFormat = "@"
    ws.Range("A1").Resize(n + 1, N_MASTER_COLS).Value = out
    If n > 0 Then
        ws.Range("D2").Resize(n, 1).NumberFormat = "#,##0.###"
        ws.Range("E2").Resize(n, 2).NumberFormat = "#,##0.00"
        ws.Range("H2").Resize(n, 1).NumberFormat = "yyyy-mm-dd"
    End If
    StyleTable ws, ws.Range("A1").Resize(n + 1, N_MASTER_COLS)
End Sub

Private Sub WriteQuality(ws As Worksheet)
    Dim i As Long, r As Long, s As Long, t As Long, rr As Long
    Dim hdr As Variant, out() As Variant, idx() As Long, j As Long, tmp As Long

    ws.Cells.Clear
    ws.Range("A1").Value = "Data quality report"
    ws.Range("A2").Value = "Run " & Stamp(Now, False) & "  |  Filters: " & FilterText()
    hdr = Array("File", "Profile", "Rows read", "Skipped rows", "Complete", "Incomplete", "Complete %", _
                "Filtered out", "Duplicates", "With warnings", "Written to master")
    ReDim out(1 To nRunFiles + 2, 1 To 11)
    For i = 0 To 10
        out(1, i + 1) = hdr(i)
    Next i
    For i = 1 To nRunFiles
        r = i + 1
        out(r, 1) = FileNameOf(runFile(i))
        If runMsg(i) <> "" Then
            out(r, 2) = runMsg(i)
        Else
            out(r, 2) = runProfile(i)
            out(r, 3) = runStats(i, S_READ)
            out(r, 4) = runStats(i, S_SKIPPED)
            out(r, 5) = runStats(i, S_COMPLETE)
            out(r, 6) = runStats(i, S_INCOMPLETE)
            out(r, 7) = Ratio(runStats(i, S_COMPLETE), runStats(i, S_READ))
            out(r, 8) = runStats(i, S_FILTERED)
            out(r, 9) = runStats(i, S_DUP)
            out(r, 10) = runStats(i, S_WARN)
            out(r, 11) = runStats(i, S_WRITTEN)
        End If
    Next i
    r = nRunFiles + 2
    out(r, 1) = "TOTAL"
    out(r, 3) = TotalStat(S_READ)
    out(r, 4) = TotalStat(S_SKIPPED)
    out(r, 5) = TotalStat(S_COMPLETE)
    out(r, 6) = TotalStat(S_INCOMPLETE)
    out(r, 7) = Ratio(TotalStat(S_COMPLETE), TotalStat(S_READ))
    out(r, 8) = TotalStat(S_FILTERED)
    out(r, 9) = TotalStat(S_DUP)
    out(r, 10) = TotalStat(S_WARN)
    out(r, 11) = TotalStat(S_WRITTEN)
    ws.Range("A4").Resize(nRunFiles + 2, 11).Value = out
    ws.Range("G5").Resize(nRunFiles + 1, 1).NumberFormat = "0.0%"
    StyleTable ws, ws.Range("A4").Resize(nRunFiles + 2, 11)
    ws.Range("A4").Offset(nRunFiles + 1, 0).Resize(1, 11).Font.Bold = True

    ' error analysis, largest count first
    rr = nRunFiles + 8
    ws.Cells(rr - 1, 1).Value = "Error analysis"
    If nCat = 0 Then
        ws.Cells(rr, 1).Value = "No problems found."
    Else
        ReDim idx(1 To nCat)
        For i = 1 To nCat
            idx(i) = i
        Next i
        For i = 1 To nCat - 1
            For j = i + 1 To nCat
                If catCount(idx(j)) > catCount(idx(i)) Then tmp = idx(i): idx(i) = idx(j): idx(j) = tmp
            Next j
        Next i
        ReDim out(1 To nCat + 1, 1 To 4)
        out(1, 1) = "Problem"
        out(1, 2) = "Severity"
        out(1, 3) = "Count"
        out(1, 4) = "Share of rows read"
        t = TotalStat(S_READ)
        For i = 1 To nCat
            out(i + 1, 1) = catName(idx(i))
            out(i + 1, 2) = catSev(idx(i))
            out(i + 1, 3) = catCount(idx(i))
            out(i + 1, 4) = Ratio(catCount(idx(i)), t)
        Next i
        ws.Cells(rr, 1).Resize(nCat + 1, 4).Value = out
        ws.Cells(rr + 1, 4).Resize(nCat, 1).NumberFormat = "0.0%"
        StyleTable ws, ws.Cells(rr, 1).Resize(nCat + 1, 4)
    End If
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Cells(rr - 1, 1).Font.Bold = True
    ws.Cells(rr - 1, 1).Font.Size = 12
    ws.Range("A2").Font.Italic = True
    On Error Resume Next
    ws.Columns("A:K").AutoFit
    If ws.Columns(1).ColumnWidth > 45 Then ws.Columns(1).ColumnWidth = 45
End Sub

Private Sub WriteErrors(ws As Worksheet)
    Dim n As Long, out() As Variant, r As Long, c As Long, entry As Variant, hdr As Variant
    ws.Cells.Clear
    hdr = Array("SourceFile", "SourceRow", "Severity", "Field", "Value", "Problem", "MaterialCode")
    n = errorRows.Count
    ReDim out(1 To n + 1, 1 To N_ERROR_COLS)
    For c = 1 To N_ERROR_COLS
        out(1, c) = hdr(c - 1)
    Next c
    r = 1
    For Each entry In errorRows
        r = r + 1
        For c = 1 To N_ERROR_COLS
            out(r, c) = entry(c - 1)
        Next c
    Next entry
    ws.Columns(5).NumberFormat = "@"
    ws.Columns(7).NumberFormat = "@"
    ws.Range("A1").Resize(n + 1, N_ERROR_COLS).Value = out
    StyleTable ws, ws.Range("A1").Resize(n + 1, N_ERROR_COLS)
End Sub

' Long format (one value per row) so Power BI can read it without reshaping.
Private Sub WriteStatsLong(ws As Worksheet)
    Dim out() As Variant, i As Long, s As Long, r As Long, runTime As Date, metricNames As Variant
    metricNames = Array("RowsRead", "SkippedRows", "Complete", "Incomplete", "FilteredOut", "Duplicates", _
                  "WithWarnings", "WrittenToMaster")
    runTime = Now
    ReDim out(1 To (nRunFiles + 1) * N_STATS + 1, 1 To 4)
    out(1, 1) = "RunTime"
    out(1, 2) = "File"
    out(1, 3) = "Metric"
    out(1, 4) = "Value"
    r = 1
    For i = 1 To nRunFiles + 1
        For s = 1 To N_STATS
            r = r + 1
            out(r, 1) = runTime
            out(r, 3) = metricNames(s - 1)
            If i <= nRunFiles Then
                out(r, 2) = FileNameOf(runFile(i))
                out(r, 4) = runStats(i, s)
            Else
                out(r, 2) = "ALL FILES"
                out(r, 4) = TotalStat(s)
            End If
        Next s
    Next i
    ws.Range("A1").Resize(r, 4).Value = out
    ws.Range("A2").Resize(r - 1, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    StyleTable ws, ws.Range("A1").Resize(r, 4)
End Sub

Private Sub StyleTable(ws As Worksheet, rng As Range)
    On Error Resume Next
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    With rng.Rows(1)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 56, 100)
    End With
    rng.Font.Name = "Arial"
    rng.Font.Size = 10
    If rng.Rows.Count > 1 Then rng.AutoFilter
    rng.Columns.AutoFit
    ws.Activate
    ws.Range("A2").Select
    If ws.Range("A1").Address = rng.Cells(1, 1).Address Then
        ActiveWindow.FreezePanes = False
        ActiveWindow.SplitRow = 1
        ActiveWindow.SplitColumn = 0
        ActiveWindow.FreezePanes = True
    End If
End Sub


'=====================================================================
'  PARSING HELPERS
'=====================================================================

Private Function ParseNumber(ByVal v As Variant, ByVal decSep As String, ByRef ok As Boolean) As Double
    Dim s As String, i As Long, ch As String, dots As Long, digits As Long
    ok = False
    Select Case VarType(v)
        Case 2, 3, 4, 5, 6, 14, 17, 20          ' integer, long, single, double, currency, decimal, byte, longlong
            ParseNumber = CDbl(v)
            ok = True
            Exit Function
        Case vbString
        Case Else
            Exit Function
    End Select
    s = Replace(CStr(v), ChrW(160), "")
    s = Replace(s, " ", "")
    s = Replace(s, ChrW(8364), "")              ' euro sign
    If decSep = "," Then
        s = Replace(s, ".", "")
        s = Replace(s, ",", ".")
    Else
        s = Replace(s, ",", "")
    End If
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits + 1
        ElseIf ch = "." Then
            dots = dots + 1
        ElseIf (ch = "-" Or ch = "+") And i = 1 Then
            ' sign
        Else
            Exit Function
        End If
    Next i
    If digits = 0 Or dots > 1 Then Exit Function
    ParseNumber = Val(s)
    ok = True
End Function

Private Function ParseDate(ByVal v As Variant, ByVal dateOrder As String, ByRef ok As Boolean) As Date
    Dim s As String, parts() As String, a As Long, b As Long, c As Long
    Dim d As Long, m As Long, y As Long, sp As Long, res As Date
    ok = False
    Select Case VarType(v)
        Case vbDate
            ParseDate = v
            ok = True
            Exit Function
        Case 2, 3, 4, 5, 6, 14
            If v >= 20000 And v <= 80000 Then
                ParseDate = CDate(Int(v))
                ok = True
            End If
            Exit Function
        Case vbString
        Case Else
            Exit Function
    End Select
    s = Trim$(CStr(v))
    sp = InStr(s, " ")
    If sp > 0 Then s = Left$(s, sp - 1)
    s = Replace(Replace(s, "/", "."), "-", ".")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    parts = Split(s, ".")
    If UBound(parts) <> 2 Then Exit Function
    If Not (AllDigits(parts(0)) And AllDigits(parts(1)) And AllDigits(parts(2))) Then Exit Function
    a = CLng(parts(0))
    b = CLng(parts(1))
    c = CLng(parts(2))
    If Len(parts(0)) = 4 Then
        y = a: m = b: d = c
    Else
        Select Case dateOrder
            Case "MDY": m = a: d = b: y = c
            Case "YMD": y = a: m = b: d = c
            Case Else: d = a: m = b: y = c
        End Select
    End If
    If y < 100 Then y = y + 2000
    If y < 1900 Or y > 2100 Or m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function
    res = DateSerial(y, m, d)
    If Day(res) <> d Or Month(res) <> m Then Exit Function
    ParseDate = res
    ok = True
End Function

Private Function AllDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    AllDigits = True
End Function

Private Function SafeText(ByVal v As Variant) As String
    If IsError(v) Then
        SafeText = "#ERROR"
    ElseIf IsEmpty(v) Or IsNull(v) Then
        SafeText = ""
    Else
        SafeText = Trim$(Replace(CStr(v), ChrW(160), " "))
    End If
End Function

Private Function IsNumber(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case 2, 3, 4, 5, 6, 14, 17, 20
            IsNumber = True
    End Select
End Function

Private Function RowContainsAny(data As Variant, ByVal r As Long, list As Variant) As Boolean
    Dim c As Long, i As Long, t As String
    For c = 1 To UBound(data, 2)
        t = LCase$(SafeText(data(r, c)))
        If t <> "" Then
            For i = LBound(list) To UBound(list)
                If InStr(t, LCase$(list(i))) > 0 Then RowContainsAny = True: Exit Function
            Next i
        End If
    Next c
End Function

' "a, b ,c" -> Array("a","b","c"); blank -> Empty
Private Function SplitList(ByVal s As String) As Variant
    Dim parts As Variant, out() As String, i As Long, n As Long
    If Trim$(s) = "" Then Exit Function
    parts = Split(s, ",")
    ReDim out(0 To UBound(parts))
    For i = LBound(parts) To UBound(parts)
        If Trim$(CStr(parts(i))) <> "" Then
            out(n) = Trim$(CStr(parts(i)))
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    ReDim Preserve out(0 To n - 1)
    SplitList = out
End Function


'=====================================================================
'  GENERAL HELPERS
'=====================================================================

Private Function IsoDate(ByVal d As Date) As String
    IsoDate = Year(d) & "-" & Right$("0" & Month(d), 2) & "-" & Right$("0" & Day(d), 2)
End Function

' forFile = True: 20261201_174502   False: 2026-12-01 17:45
Private Function Stamp(ByVal t As Date, ByVal forFile As Boolean) As String
    If forFile Then
        Stamp = Replace(IsoDate(t), "-", "") & "_" & Right$("0" & Hour(t), 2) & _
                Right$("0" & Minute(t), 2) & Right$("0" & Second(t), 2)
    Else
        Stamp = IsoDate(t) & " " & Right$("0" & Hour(t), 2) & ":" & Right$("0" & Minute(t), 2)
    End If
End Function

Private Function LastUsedRow(ws As Worksheet) As Long
    With ws.UsedRange
        LastUsedRow = .Row + .Rows.Count - 1
    End With
End Function

Private Function FieldName(ByVal f As Long) As String
    Select Case f
        Case F_CODE: FieldName = "MaterialCode"
        Case F_DESC: FieldName = "Description"
        Case F_UNIT: FieldName = "Unit"
        Case F_QTY: FieldName = "Quantity"
        Case F_PRICE: FieldName = "UnitPrice"
        Case F_LOC: FieldName = "Location"
        Case F_DATE: FieldName = "MovementDate"
        Case F_DOC: FieldName = "DocumentNo"
    End Select
End Function

Private Function FieldIndex(ByVal s As String) As Long
    Dim f As Long
    s = LCase$(Trim$(s))
    For f = 1 To N_FIELDS
        If LCase$(FieldName(f)) = s Then FieldIndex = f: Exit Function
    Next f
End Function

Private Function ProfileIndex(ByVal s As String) As Long
    Dim p As Long
    For p = 1 To nProfiles
        If LCase$(pName(p)) = LCase$(Trim$(s)) And s <> "" Then ProfileIndex = p: Exit Function
    Next p
End Function

Private Function TryGet(col As Collection, ByVal key As String, ByRef result As Variant) As Boolean
    On Error GoTo NotFound
    result = col.Item(key)
    TryGet = True
    Exit Function
NotFound:
    TryGet = False
End Function

Private Sub AddKey(col As Collection, ByVal key As String, ByVal itemValue As Variant)
    On Error Resume Next
    col.Add itemValue, key
End Sub

Private Function Ratio(ByVal a As Double, ByVal b As Double) As Variant
    If b = 0 Then Ratio = Empty Else Ratio = a / b
End Function

Private Function FileNameOf(ByVal filePath As String) As String
    Dim i As Long
    i = InStrRev(filePath, "\")
    If InStrRev(filePath, "/") > i Then i = InStrRev(filePath, "/")
    FileNameOf = Mid$(filePath, i + 1)
End Function

' Folder of this workbook. When the file is in a synced OneDrive folder,
' ThisWorkbook.Path is a web address; this turns it back into the local path.
Private Function WorkbookFolder() As String
    Dim p As String, i As Long, n As Long, root As String, rest As String
    p = ThisWorkbook.Path
    If LCase$(Left$(p, 4)) <> "http" Then
        WorkbookFolder = p
        Exit Function
    End If
    If InStr(LCase$(p), "d.docs.live.net") > 0 Then
        root = Environ$("OneDriveConsumer")
        If root = "" Then root = Environ$("OneDrive")
        For i = 1 To Len(p)
            If Mid$(p, i, 1) = "/" Then
                n = n + 1
                If n = 4 Then Exit For
            End If
        Next i
        rest = Mid$(p, i + 1)
    Else
        root = Environ$("OneDriveCommercial")
        If root = "" Then root = Environ$("OneDrive")
        i = InStr(LCase$(p), "/documents/")
        If i > 0 Then rest = Mid$(p, i + Len("/documents/"))
    End If
    rest = Replace(Replace(rest, "%20", " "), "/", "\")
    If rest <> "" Then WorkbookFolder = root & "\" & rest Else WorkbookFolder = root
End Function

Private Function Sep() As String
    On Error Resume Next
    Sep = Application.PathSeparator
    If Sep = "" Then Sep = "\"
End Function

Private Sub SortCollection(col As Collection)
    Dim arr() As String, i As Long, j As Long, n As Long, t As String
    n = col.Count
    If n < 2 Then Exit Sub
    ReDim arr(1 To n)
    For i = 1 To n
        arr(i) = col(i)
    Next i
    For i = 1 To n - 1
        For j = i + 1 To n
            If LCase$(arr(j)) < LCase$(arr(i)) Then t = arr(i): arr(i) = arr(j): arr(j) = t
        Next j
    Next i
    For i = n To 1 Step -1
        col.Remove i
    Next i
    For i = 1 To n
        col.Add arr(i)
    Next i
End Sub

Private Function AddButton(ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal w As Double, _
                           ByVal btnCaption As String, ByVal macroName As String) As Double
    Dim b As Object
    Set b = ws.Buttons.Add(x, y, w, 26)
    b.Caption = btnCaption
    b.OnAction = macroName
    AddButton = w + 6
End Function

Private Sub SpeedUp(ByVal turnOn As Boolean)
    On Error Resume Next
    Application.ScreenUpdating = Not turnOn
    Application.EnableEvents = Not turnOn
    If turnOn Then
        Application.Calculation = xlCalculationManual
    Else
        Application.Calculation = xlCalculationAutomatic
    End If
End Sub

Private Sub SetStatus(ByVal msg As String)
    On Error Resume Next
    If msg = "" Then Application.StatusBar = False Else Application.StatusBar = msg
End Sub

Private Sub Notify(ByVal msg As String, ByVal boxStyle As VbMsgBoxStyle)
    LastMessage = msg
    If Not QuietMode Then MsgBox msg, boxStyle, "Material data preparation"
End Sub
