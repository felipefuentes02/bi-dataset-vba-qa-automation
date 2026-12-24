Attribute VB_Name = "M�dulo1"
Option Explicit

' =============================================================================
' Module:        mod_bi_data_cleaning
' Purpose:       Deterministic, auditable cleaning pipeline for Walsoft BI data.
' Source Sheet:  raw_data (never modified)
' Output Sheet:  clean_data (rebuilt on each run)
' Audit Sheet:   audit_log (appends run telemetry and QA flags)
' =============================================================================

Public Sub CleanWalsoftBIDataset()
    Const RAW_SHEET_NAME As String = "raw_data"
    Const CLEAN_SHEET_NAME As String = "clean_data"
    Const AUDIT_SHEET_NAME As String = "audit_log"

    Dim wb As Workbook
    Dim wsRaw As Worksheet
    Dim wsClean As Worksheet
    Dim wsAudit As Worksheet

    Dim lastRow As Long
    Dim lastCol As Long
    Dim colMap As Object
    Dim r As Long

    Dim pythonSum As Double
    Dim pythonCount As Long
    Dim pythonMean As Double
    Dim imputedPythonCount As Long
    Dim outOfRangeCount As Long
    Dim duplicateCount As Long
    Dim encodingArtifactCount As Long
    Dim seenKeys As Object

    Dim startTime As Double
    startTime = Timer

    Set wb = ThisWorkbook

    If Not SheetExists(wb, RAW_SHEET_NAME) Then
        Err.Raise vbObjectError + 1001, "CleanWalsoftBIDataset", _
                  "Missing required source sheet: " & RAW_SHEET_NAME
    End If

    Set wsRaw = wb.Worksheets(RAW_SHEET_NAME)
    lastRow = GetLastUsedRow(wsRaw)
    lastCol = GetLastUsedCol(wsRaw)

    If lastRow < 2 Or lastCol < 1 Then
        MsgBox "No data rows found in '" & RAW_SHEET_NAME & "'.", vbExclamation, "BI Cleaning"
        Exit Sub
    End If

    Set colMap = BuildHeaderMap(wsRaw, lastCol)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False

    On Error GoTo ErrHandler

    ' 1. Recreate clean_data from raw_data snapshot
    If SheetExists(wb, CLEAN_SHEET_NAME) Then wb.Worksheets(CLEAN_SHEET_NAME).Delete
    Set wsClean = wb.Worksheets.Add(After:=wsRaw)
    wsClean.Name = CLEAN_SHEET_NAME

    wsRaw.Range(wsRaw.Cells(1, 1), wsRaw.Cells(lastRow, lastCol)).Copy _
        Destination:=wsClean.Range("A1")

    ' Add QA columns at the end of clean_data
    Dim qaFlagCol As Long
    Dim qaNotesCol As Long
    qaFlagCol = lastCol + 1
    qaNotesCol = lastCol + 2
    wsClean.Cells(1, qaFlagCol).Value = "qa_status"
    wsClean.Cells(1, qaNotesCol).Value = "qa_notes"

    ' 2. Compute valid mean for Python (for auditable imputation)
    Dim colPython As Long
    colPython = GetColIndex(colMap, "python")
    If colPython > 0 Then
        For r = 2 To lastRow
            Dim rawPy As String
            rawPy = NormalizeWhitespace(CStr(wsClean.Cells(r, colPython).Value))
            If IsNumeric(rawPy) And rawPy <> "" Then
                Dim valPy As Double
                valPy = CDbl(rawPy)
                If valPy >= 0 And valPy <= 100 Then
                    pythonSum = pythonSum + valPy
                    pythonCount = pythonCount + 1
                End If
            End If
        Next r
        If pythonCount > 0 Then pythonMean = Round(pythonSum / pythonCount, 2)
    End If

    ' 3. Clean rows, standardize dimensions, validate ranges, detect duplicates
    Set seenKeys = CreateObject("Scripting.Dictionary")
    seenKeys.CompareMode = vbTextCompare

    Dim colFname As Long, colLname As Long, colAge As Long
    Dim colGender As Long, colCountry As Long, colResidence As Long
    Dim colEntry As Long, colEdu As Long, colHours As Long, colDB As Long

    colFname = GetColIndex(colMap, "fname")
    colLname = GetColIndex(colMap, "lname")
    colAge = GetColIndex(colMap, "age")
    colGender = GetColIndex(colMap, "gender")
    colCountry = GetColIndex(colMap, "country")
    colResidence = GetColIndex(colMap, "residence")
    colEntry = GetColIndex(colMap, "entryexam")
    colEdu = GetColIndex(colMap, "preveducation")
    colHours = GetColIndex(colMap, "studyhours")
    colDB = GetColIndex(colMap, "db")

    encodingArtifactCount = 0

    For r = 2 To lastRow
        Dim notes As String
        notes = ""

        Dim fnameVal As String
        Dim lnameVal As String

        If colFname > 0 Then
            fnameVal = NormalizeWhitespace(CStr(wsClean.Cells(r, colFname).Value))
            If HasEncodingArtifact(fnameVal) Then
                encodingArtifactCount = encodingArtifactCount + 1
                notes = AppendNote(notes, "ENCODING_ARTIFACT_FNAME")
            End If
            fnameVal = FormatNameCase(fnameVal)
            wsClean.Cells(r, colFname).Value = fnameVal
        End If

        If colLname > 0 Then
            lnameVal = NormalizeWhitespace(CStr(wsClean.Cells(r, colLname).Value))
            If HasEncodingArtifact(lnameVal) Then
                encodingArtifactCount = encodingArtifactCount + 1
                notes = AppendNote(notes, "ENCODING_ARTIFACT_LNAME")
            End If
            lnameVal = FormatNameCase(lnameVal)
            wsClean.Cells(r, colLname).Value = lnameVal
        End If

        If colAge > 0 Then
            notes = notes & ValidateAndCastNumeric(wsClean, r, colAge, 15, 100, True, "AGE")
        End If

        If colGender > 0 Then
            wsClean.Cells(r, colGender).Value = StandardizeGender(CStr(wsClean.Cells(r, colGender).Value))
        End If

        If colCountry > 0 Then
            wsClean.Cells(r, colCountry).Value = StandardizeCountry(CStr(wsClean.Cells(r, colCountry).Value))
        End If

        If colResidence > 0 Then
            wsClean.Cells(r, colResidence).Value = StandardizeResidence(CStr(wsClean.Cells(r, colResidence).Value))
        End If

        If colEntry > 0 Then
            notes = notes & ValidateAndCastNumeric(wsClean, r, colEntry, 0, 100, False, "ENTRY_EXAM")
        End If

        If colEdu > 0 Then
            wsClean.Cells(r, colEdu).Value = StandardizeEducation(CStr(wsClean.Cells(r, colEdu).Value))
        End If

        If colHours > 0 Then
            notes = notes & ValidateAndCastNumeric(wsClean, r, colHours, 0, 2000, False, "STUDY_HOURS")
        End If

        If colPython > 0 Then
            Dim pyText As String
            pyText = NormalizeWhitespace(CStr(wsClean.Cells(r, colPython).Value))
            If pyText = "" Or Not IsNumeric(pyText) Then
                If pythonCount > 0 Then
                    wsClean.Cells(r, colPython).Value = pythonMean
                    imputedPythonCount = imputedPythonCount + 1
                    notes = AppendNote(notes, "PYTHON_MEAN_IMPUTED")
                Else
                    notes = AppendNote(notes, "PYTHON_MISSING_NO_MEAN")
                End If
            Else
                notes = notes & ValidateAndCastNumeric(wsClean, r, colPython, 0, 100, False, "PYTHON")
            End If
        End If

        If colDB > 0 Then
            Dim dbText As String
            dbText = NormalizeWhitespace(CStr(wsClean.Cells(r, colDB).Value))
            If dbText <> "" Then
                notes = notes & ValidateAndCastNumeric(wsClean, r, colDB, 0, 100, False, "DB")
            End If
        End If

        ' Duplicate check using composite business key
        Dim rowKey As String
        rowKey = LCase$(GetCellText(wsClean, r, colFname)) & "|" & _
                 LCase$(GetCellText(wsClean, r, colLname)) & "|" & _
                 GetCellText(wsClean, r, colAge) & "|" & _
                 GetCellText(wsClean, r, colEntry)

        If seenKeys.Exists(rowKey) Then
            duplicateCount = duplicateCount + 1
            notes = AppendNote(notes, "POSSIBLE_DUPLICATE")
        Else
            seenKeys.Add rowKey, r
        End If

        If notes = "" Then
            wsClean.Cells(r, qaFlagCol).Value = "OK"
            wsClean.Cells(r, qaNotesCol).Value = ""
        Else
            wsClean.Cells(r, qaFlagCol).Value = "REVIEW"
            wsClean.Cells(r, qaNotesCol).Value = CleanNotesDelimiter(notes)
            If InStr(1, notes, "OUT_OF_RANGE", vbTextCompare) > 0 Then outOfRangeCount = outOfRangeCount + 1
        End If
    Next r

    wsClean.Columns.AutoFit

    ' 4. Append audit log entry
    Set wsAudit = EnsureAuditSheet(wb, AUDIT_SHEET_NAME)
    Dim nextAuditRow As Long
    nextAuditRow = GetLastUsedRow(wsAudit) + 1
    If nextAuditRow = 2 And wsAudit.Cells(1, 1).Value = "" Then nextAuditRow = 1

    If nextAuditRow = 1 Then
        wsAudit.Range("A1:J1").Value = Array( _
            "run_timestamp", "source_rows", "python_mean_used", "python_imputed_rows", _
            "out_of_range_flags", "duplicate_flags", "encoding_artifact_flags", _
            "duration_sec", "workbook_user", "status")
        nextAuditRow = 2
    End If

    wsAudit.Cells(nextAuditRow, 1).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    wsAudit.Cells(nextAuditRow, 2).Value = lastRow - 1
    wsAudit.Cells(nextAuditRow, 3).Value = pythonMean
    wsAudit.Cells(nextAuditRow, 4).Value = imputedPythonCount
    wsAudit.Cells(nextAuditRow, 5).Value = outOfRangeCount
    wsAudit.Cells(nextAuditRow, 6).Value = duplicateCount
    wsAudit.Cells(nextAuditRow, 7).Value = encodingArtifactCount
    wsAudit.Cells(nextAuditRow, 8).Value = Round(Timer - startTime, 2)
    wsAudit.Cells(nextAuditRow, 9).Value = Environ$("USERNAME")
    wsAudit.Cells(nextAuditRow, 10).Value = "SUCCESS"
    wsAudit.Columns.AutoFit

    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "Cleaning finished." & vbCrLf & _
           "Rows processed: " & (lastRow - 1) & vbCrLf & _
           "Python imputed: " & imputedPythonCount & " (mean: " & pythonMean & ")" & vbCrLf & _
           "Encoding flags: " & encodingArtifactCount & vbCrLf & _
           "Duplicate flags: " & duplicateCount & " | Out-of-range: " & outOfRangeCount, _
           vbInformation, "BI Data Cleaning"
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "BI Data Cleaning Failed"
End Sub

' ---------------- Helpers ----------------

Private Function HasEncodingArtifact(ByVal txt As String) As Boolean
    Dim s As String
    s = LCase$(txt)

    If InStr(1, s, ChrW(&HFFFD), vbBinaryCompare) > 0 Then
        HasEncodingArtifact = True
        Exit Function
    End If

    If InStr(1, s, LCase$(ChrW(&HEF) & ChrW(&HBF) & ChrW(&HBD)), vbBinaryCompare) > 0 Then
        HasEncodingArtifact = True
        Exit Function
    End If

    If InStr(1, s, ChrW(&HEF) & "?", vbBinaryCompare) > 0 _
       Or InStr(1, s, "�", vbBinaryCompare) > 0 _
       Or InStr(1, s, "ñ", vbBinaryCompare) > 0 _
       Or InStr(1, s, "é", vbBinaryCompare) > 0 _
       Or InStr(1, s, "á", vbBinaryCompare) > 0 _
       Or InStr(1, s, "ó", vbBinaryCompare) > 0 _
       Or InStr(1, s, "ú", vbBinaryCompare) > 0 _
       Or InStr(1, s, "�", vbBinaryCompare) > 0 Then
        HasEncodingArtifact = True
        Exit Function
    End If

    HasEncodingArtifact = False
End Function

Private Function CleanNotesDelimiter(ByVal notes As String) As String
    Dim s As String
    s = Trim$(notes)
    Do While Left$(s, 2) = "; "
        s = Mid$(s, 3)
    Loop
    Do While Right$(s, 2) = "; "
        s = Left$(s, Len(s) - 2)
    Loop
    CleanNotesDelimiter = Replace(s, "; ; ", "; ")
End Function

Private Function StandardizeGender(ByVal rawVal As String) As String
    Select Case LCase$(NormalizeWhitespace(rawVal))
        Case "m", "male", "man", "hombre": StandardizeGender = "Male"
        Case "f", "female", "woman", "mujer": StandardizeGender = "Female"
        Case "": StandardizeGender = "Unknown"
        Case Else: StandardizeGender = StrConv(NormalizeWhitespace(rawVal), vbProperCase)
    End Select
End Function

Private Function StandardizeCountry(ByVal rawVal As String) As String
    Dim cleaned As String
    cleaned = LCase$(NormalizeWhitespace(rawVal))
    Select Case cleaned
        Case "norge", "norway": StandardizeCountry = "Norway"
        Case "rsa", "south africa": StandardizeCountry = "South Africa"
        Case "uk", "u.k.", "united kingdom", "great britain": StandardizeCountry = "United Kingdom"
        Case "usa", "u.s.a.", "united states": StandardizeCountry = "United States"
        Case "": StandardizeCountry = "Unknown"
        Case Else: StandardizeCountry = StrConv(cleaned, vbProperCase)
    End Select
End Function

Private Function StandardizeResidence(ByVal rawVal As String) As String
    Dim key As String
    key = Replace(Replace(Replace(LCase$(NormalizeWhitespace(rawVal)), "-", ""), "_", ""), " ", "")
    Select Case key
        Case "biresidence": StandardizeResidence = "BI Residence"
        Case "private": StandardizeResidence = "Private"
        Case "sognsvann": StandardizeResidence = "Sognsvann"
        Case "": StandardizeResidence = "Unknown"
        Case Else: StandardizeResidence = StrConv(NormalizeWhitespace(rawVal), vbProperCase)
    End Select
End Function

Private Function StandardizeEducation(ByVal rawVal As String) As String
    Dim key As String
    key = Replace(Replace(LCase$(NormalizeWhitespace(rawVal)), " ", ""), ".", "")
    Select Case key
        Case "highschool", "secondary", "high": StandardizeEducation = "High School"
        Case "diploma", "diplomaaa": StandardizeEducation = "Diploma"
        Case "bachelor", "bachelors", "barrrchelors", "bsc": StandardizeEducation = "Bachelor"
        Case "master", "masters", "msc": StandardizeEducation = "Master"
        Case "": StandardizeEducation = "Unknown"
        Case Else: StandardizeEducation = StrConv(NormalizeWhitespace(rawVal), vbProperCase)
    End Select
End Function

Private Function ValidateAndCastNumeric(ByVal ws As Worksheet, ByVal rowIdx As Long, _
                                        ByVal colIdx As Long, ByVal minVal As Double, _
                                        ByVal maxVal As Double, ByVal asInteger As Boolean, _
                                        ByVal fieldTag As String) As String
    Dim txt As String
    txt = NormalizeWhitespace(CStr(ws.Cells(rowIdx, colIdx).Value))
    If txt = "" Then Exit Function

    If Not IsNumeric(txt) Then
        ValidateAndCastNumeric = AppendNote("", fieldTag & "_NON_NUMERIC")
        Exit Function
    End If

    Dim numVal As Double
    numVal = CDbl(txt)
    If asInteger Then
        ws.Cells(rowIdx, colIdx).Value = CLng(Round(numVal, 0))
    Else
        ws.Cells(rowIdx, colIdx).Value = numVal
    End If

    If numVal < minVal Or numVal > maxVal Then
        ValidateAndCastNumeric = AppendNote("", fieldTag & "_OUT_OF_RANGE")
    End If
End Function

Private Function NormalizeWhitespace(ByVal textVal As String) As String
    Dim s As String
    s = Replace(textVal, ChrW(&HA0), " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Application.WorksheetFunction.Trim(s)
    NormalizeWhitespace = s
End Function

Private Function AppendNote(ByVal existing As String, ByVal newTag As String) As String
    If existing = "" Then
        AppendNote = "; " & newTag
    Else
        AppendNote = existing & "; " & newTag
    End If
End Function

Private Function BuildHeaderMap(ByVal ws As Worksheet, ByVal lastCol As Long) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim c As Long, h As String
    For c = 1 To lastCol
        h = LCase$(NormalizeWhitespace(CStr(ws.Cells(1, c).Value)))
        If h <> "" And Not dict.Exists(h) Then dict.Add h, c
    Next c
    Set BuildHeaderMap = dict
End Function

Private Function GetColIndex(ByVal dict As Object, ByVal headerKey As String) As Long
    If dict.Exists(headerKey) Then
        GetColIndex = CLng(dict(headerKey))
    Else
        GetColIndex = 0
    End If
End Function

Private Function GetCellText(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    If c <= 0 Then
        GetCellText = ""
    Else
        GetCellText = NormalizeWhitespace(CStr(ws.Cells(r, c).Value))
    End If
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    SheetExists = Not (ws Is Nothing)
End Function

Private Function EnsureAuditSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    If SheetExists(wb, sheetName) Then
        Set EnsureAuditSheet = wb.Worksheets(sheetName)
    Else
        Set EnsureAuditSheet = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        EnsureAuditSheet.Name = sheetName
    End If
End Function

Private Function GetLastUsedRow(ByVal ws As Worksheet) As Long
    Dim cell As Range
    Set cell = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                             SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If cell Is Nothing Then GetLastUsedRow = 1 Else GetLastUsedRow = cell.Row
End Function

Private Function GetLastUsedCol(ByVal ws As Worksheet) As Long
    Dim cell As Range
    Set cell = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                             SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If cell Is Nothing Then GetLastUsedCol = 1 Else GetLastUsedCol = cell.Column
End Function

Private Function FormatNameCase(ByVal rawName As String) As String
    Dim s As String
    s = NormalizeWhitespace(rawName)
    If s = "" Then
        FormatNameCase = ""
        Exit Function
    End If

    ' Capitalize first letter of each word while keeping existing internal casing where possible
    Dim parts() As String
    Dim i As Long
    Dim word As String
    Dim firstChar As String
    Dim restChars As String

    parts = Split(s, " ")
    For i = LBound(parts) To UBound(parts)
        word = parts(i)
        If Len(word) > 0 Then
            firstChar = UCase$(Left$(word, 1))
            If Len(word) > 1 Then
                restChars = Mid$(word, 2)
                ' If the whole word is ALL CAPS or all lowercase, normalize rest to lowercase
                If word = UCase$(word) Or word = LCase$(word) Then
                    restChars = LCase$(restChars)
                End If
                word = firstChar & restChars
            Else
                word = firstChar
            End If
            parts(i) = word
        End If
    Next i

    FormatNameCase = Join(parts, " ")
End Function

